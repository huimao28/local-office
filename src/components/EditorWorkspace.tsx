import { useEffect, useRef, useState } from 'react';
import { Play, Printer, Save } from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { EditableDocType, OpenDocumentTab } from '@/types/office';
import {
  injectMaterial3SkinIntoIframe,
  loadOnlyOfficeApiScript,
  mapToOnlyOfficeDocType,
} from '@/engine/onlyofficeRuntime';
import { LocalDocumentServer } from '@/engine/localDocumentServer';
import { createFetchProxy, createXHRProxy } from '@/engine/networkProxy';
import { createBlankOfficeBuffer } from '@/engine/blankOoxml';

interface Props {
  tab: OpenDocumentTab;
}

export function EditorWorkspace({ tab }: Props) {
  const { runtimeStatus, themeMode, openBackstage, saveActiveDocument, markTabDirty, showToast } =
    useWorkspaceStore();

  const canMountRealOnlyOffice = runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady;

  if (canMountRealOnlyOffice) {
    return <OnlyOfficeRealHost tab={tab} themeMode={themeMode} />;
  }

  return (
    <InteractivePreviewEditor
      tab={tab}
      onOpenBackstage={() => openBackstage('info')}
      onSave={() => void saveActiveDocument(false)}
      onDirty={() => void markTabDirty(tab.id, true)}
      onToast={showToast}
    />
  );
}

type OnlyOfficeIframeWindow = Window & {
  XMLHttpRequest: typeof XMLHttpRequest;
  io?: unknown;
  Asc?: {
    editor?: { asc_DownloadAs?: (options: unknown) => void };
    asc_CDownloadOptions?: new (fileType: number) => unknown;
    c_oAscFileType?: Record<string, number>;
  };
};

/**
 * Real ONLYOFFICE 9.3 Web SDK + LocalDocumentServer + x2t-wasm runtime host.
 * Zero DocumentServer required: intercepts Socket.IO, XHR, and Fetch inside the editor iframe.
 */
function OnlyOfficeRealHost({
  tab,
  themeMode,
}: {
  tab: OpenDocumentTab;
  themeMode: 'light' | 'dark';
}) {
  const hostRef = useRef<HTMLDivElement>(null);
  const forceSaveAsRef = useRef(false);
  const tabRef = useRef(tab);
  tabRef.current = tab;

  const [status, setStatus] = useState<'converting' | 'ready' | 'error'>('converting');
  const [stageText, setStageText] = useState<string>('正在准备文档...');
  const [errorMsg, setErrorMsg] = useState<string>('');
  const [retryCount, setRetryCount] = useState(0);
  const {
    showToast,
    markTabDirty,
    persistConvertedBytes,
    registerLiveSaveTrigger,
    registerLiveExportPdfTrigger,
  } = useWorkspaceStore();

  useEffect(() => {
    let disposed = false;
    let editorInstance: { destroyEditor?: () => void } | null = null;
    let server: LocalDocumentServer | null = null;
    const currentTab = tabRef.current;
    const docKey = `${currentTab.id.replace(/[^a-zA-Z0-9_-]/g, '')}-${Date.now()}`;
    const containerId = `oo-editor-${currentTab.id.replace(/[^a-zA-Z0-9_-]/g, '')}`;

    async function boot() {
      try {
        setStatus('converting');
        setErrorMsg('');
        setStageText('正在初始化编辑器...');
        await loadOnlyOfficeApiScript();
        if (disposed) return;

        const initialBuffer =
          currentTab.buffer && currentTab.buffer.byteLength > 0
            ? currentTab.buffer
            : createBlankOfficeBuffer(currentTab.type as EditableDocType);

        if (!initialBuffer) {
          throw new Error('缺少初始文档数据，请打开本地文件或新建文档');
        }

        setStageText(`正在打开 ${currentTab.title}...`);

        server = new LocalDocumentServer({
          docKey,
          title: currentTab.title,
          fileType: currentTab.extension || 'docx',
          initialBuffer,
          callbacks: {
            onDirtyChange: (dirty) => {
              void markTabDirty(currentTab.id, dirty);
            },
            onSaveConverted: async (bytes, ext, isPrint) => {
              if (isPrint) return;
              const saveAs = forceSaveAsRef.current;
              forceSaveAsRef.current = false;
              await persistConvertedBytes(currentTab.id, bytes, ext, saveAs);
            },
            onError: (msg) => {
              if (!disposed) {
                setStatus('error');
                setErrorMsg(msg);
                showToast(msg);
              }
            },
          },
        });

        if (disposed || !hostRef.current || !window.DocsAPI) return;
        hostRef.current.innerHTML = `<div id="${containerId}" style="width:100%;height:100%;"></div>`;

        const docType = mapToOnlyOfficeDocType(currentTab.type as EditableDocType);
        setStageText('正在载入工作区...');

        editorInstance = new window.DocsAPI.DocEditor(containerId, {
          documentType: docType,
          type: 'desktop',
          width: '100%',
          height: '100%',
          document: {
            title: currentTab.title,
            fileType: currentTab.extension || 'docx',
            key: docKey,
            url: `${window.location.origin}/local/${docKey}/${encodeURIComponent(currentTab.title)}`,
            permissions: {
              edit: true,
              download: true,
              print: true,
              comment: true,
              review: true,
            },
          },
          editorConfig: {
            mode: 'edit',
            lang: 'zh-CN',
            coEditing: { mode: 'fast', change: false },
            user: { id: 'local-user', name: '本地用户' },
            customization: {
              uiTheme: themeMode === 'dark' ? 'theme-dark' : 'theme-light',
              autosave: true,
              compactHeader: true,
              toolbarNoTabs: false,
              about: false,
              help: false,
              feedback: false,
              logo: {
                visible: false,
              },
            },
          },
          events: {
            onAppReady: () => {
              if (disposed || !server) return;
              const iframe =
                hostRef.current?.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]') ??
                document.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]');
              const win = iframe?.contentWindow as OnlyOfficeIframeWindow | null;
              if (iframe && win) {
                const activeServer = server;
                const xhrProxy = createXHRProxy(win.XMLHttpRequest, () => win.document.baseURI);
                const fetchProxy = createFetchProxy(win);
                xhrProxy.use((req) => activeServer.handleRequest(req));
                fetchProxy.use((req) => activeServer.handleRequest(req));

                Object.assign(win, {
                  io: activeServer.getIoFactory(),
                  XMLHttpRequest: xhrProxy,
                  fetch: fetchProxy,
                });

                injectMaterial3SkinIntoIframe(iframe, themeMode, currentTab.type as EditableDocType);
                setStatus('ready');

                // Wire Ctrl+S / TitleBar Save directly into local conversion -> Disk & Library
                registerLiveSaveTrigger((forceSaveAs: boolean) => {
                  const asc = win.Asc;
                  const fmtKey = { word: 'DOCX', cell: 'XLSX', slide: 'PPTX', pdf: 'PDF' }[docType];
                  const fileTypeCode = asc?.c_oAscFileType?.[fmtKey];
                  if (
                    !asc?.editor?.asc_DownloadAs ||
                    !asc.asc_CDownloadOptions ||
                    fileTypeCode === undefined
                  ) {
                    return false;
                  }
                  forceSaveAsRef.current = forceSaveAs;
                  asc.editor.asc_DownloadAs(new asc.asc_CDownloadOptions(fileTypeCode));
                  return true;
                });

                // Wire one-click PDF export trigger
                registerLiveExportPdfTrigger(() => {
                  const asc = win.Asc;
                  const pdfCode = asc?.c_oAscFileType?.PDF ?? 513;
                  if (!asc?.editor?.asc_DownloadAs || !asc.asc_CDownloadOptions) {
                    return false;
                  }
                  forceSaveAsRef.current = true;
                  asc.editor.asc_DownloadAs(new asc.asc_CDownloadOptions(pdfCode));
                  return true;
                });
              }
            },
            onDocumentReady: () => {
              if (!disposed) setStatus('ready');
            },
            onDocumentStateChange: (e: { data?: boolean }) => {
              if (e?.data) void markTabDirty(currentTab.id, true);
            },
            onError: (e: { data?: { errorDescription?: string; errorCode?: number } }) => {
              if (!disposed) {
                const desc =
                  e?.data?.errorDescription ||
                  (e?.data?.errorCode ? `编辑器错误码 ${e.data.errorCode}` : '编辑器初始化异常');
                setStatus('error');
                setErrorMsg(desc);
              }
            },
          },
        });
      } catch (err) {
        if (!disposed) {
          setStatus('error');
          setErrorMsg(err instanceof Error ? err.message : String(err));
          showToast('编辑器启动遇到问题');
        }
      }
    }

    void boot();
    return () => {
      disposed = true;
      registerLiveSaveTrigger(null);
      registerLiveExportPdfTrigger(null);
      editorInstance?.destroyEditor?.();
      server?.destroy();
    };
  }, [
    tab.id,
    themeMode,
    retryCount,
    showToast,
    markTabDirty,
    persistConvertedBytes,
    registerLiveSaveTrigger,
    registerLiveExportPdfTrigger,
  ]);

  return (
    <div
      className="relative flex w-full flex-col overflow-hidden"
      style={{ height: 'calc(100dvh - 48px)' }}
    >
      {status === 'converting' && (
        <div
          className="absolute inset-0 z-10 flex flex-col items-center justify-center gap-3 px-6 text-center"
          style={{ backgroundColor: 'var(--md-surface)' }}
        >
          <div
            className="h-9 w-9 animate-spin rounded-full border-[3.5px] border-t-transparent"
            style={{
              borderColor: 'var(--md-primary-container)',
              borderTopColor: 'var(--md-primary)',
            }}
          />
          <p className="text-sm font-semibold">{stageText}</p>
        </div>
      )}
      {status === 'error' && (
        <div
          className="absolute inset-0 z-20 flex flex-col items-center justify-center gap-3 p-8 text-center"
          style={{ backgroundColor: 'var(--md-surface)' }}
        >
          <p className="text-base font-bold text-red-600">文档打开失败</p>
          <p className="max-w-md text-sm opacity-80">{errorMsg}</p>
          <button
            onClick={() => setRetryCount((n) => n + 1)}
            className="m3-spring cursor-pointer rounded-full px-5 py-2 text-xs font-bold"
            style={{
              backgroundColor: 'var(--md-primary)',
              color: 'var(--md-on-primary)',
            }}
          >
            重新加载
          </button>
        </div>
      )}
      <div ref={hostRef} className="h-full w-full flex-1" />
    </div>
  );
}

/**
 * Interactive M3 Expressive × Microsoft Office Ribbon workspace used in lightweight dev mode
 * before ONLYOFFICE/x2t-wasm runtime assets are built into /vendor/.
 */
function InteractivePreviewEditor({
  tab,
  onOpenBackstage,
  onSave,
  onDirty,
  onToast,
}: {
  tab: OpenDocumentTab;
  onOpenBackstage: () => void;
  onSave: () => void;
  onDirty: () => void;
  onToast: (msg: string) => void;
}) {
  const [ribbonTab, setRibbonTab] = useState('home');
  const [wordChars, setWordChars] = useState(196);
  const [sheet, setSheet] = useState<string[][]>([
    ['预算项目', 'Q1 (¥)', 'Q2 (¥)', 'Q3 (¥)', 'Q4 (¥)', '年度合计'],
    ['自建静态服务器与域名', '120', '120', '120', '120', '=SUM(B2:E2)'],
    ['Brotli / CDN 带宽', '80', '150', '210', '260', '=SUM(B3:E3)'],
    ['Googlebook 测试设备', '4200', '0', '3600', '0', '=SUM(B4:E4)'],
    ['总计', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)', '=SUM(E2:E4)', '=SUM(F2:F4)'],
  ]);
  const [selectedCell, setSelectedCell] = useState<{ r: number; c: number }>({ r: 1, c: 1 });
  const [formulaInput, setFormulaInput] = useState('120');
  const [slideIdx, setSlideIdx] = useState(0);
  const [pptTheme, setPptTheme] = useState<'warm' | 'cobalt' | 'emerald' | 'light'>('warm');

  const slides = [
    {
      title: 'LocalOffice · 纯本地离线 Office',
      sub: '面向 Googlebook、Chromebook 与全平台 Chromium 的开源办公套件',
      points: ['零后端上传', 'MS Office Ribbon 体验', 'Material 3 Expressive 视觉'],
    },
    {
      title: 'ONLYOFFICE Web SDK + x2t-wasm',
      sub: '同源静态部署在你的服务器，断网后依靠 Service Worker 照常编辑与导出',
      points: ['DOCX / XLSX / PPTX 全家桶', 'Ctrl+S 原地覆写保存', 'Local Font Access 本机字体'],
    },
    {
      title: '一键 Docker 静态部署上线',
      sub: 'docker compose up -d --build 自动拉取 ONLYOFFICE 9.3 + x2t-wasm 并注入 M3 皮肤',
      points: ['1核1G 轻量 VPS 即可托管', 'Brotli 预压缩 WASM', 'AGPL-3.0 开源合规'],
    },
  ];

  const evalCell = (raw: string, depth = 0): string | number => {
    if (!raw.startsWith('=') || depth > 4) return raw;
    const m = raw
      .slice(1)
      .trim()
      .toUpperCase()
      .match(/^SUM\(([A-Z])(\d+):([A-Z])(\d+)\)$/);
    if (!m) return raw;
    const c1 = m[1].charCodeAt(0) - 65;
    const r1 = Number(m[2]) - 1;
    const c2 = m[3].charCodeAt(0) - 65;
    const r2 = Number(m[4]) - 1;
    let sum = 0;
    for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
      for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
        const v = Number(evalCell(sheet[r]?.[c] ?? '', depth + 1));
        if (!Number.isNaN(v)) sum += v;
      }
    }
    return sum;
  };

  const commitFormula = (val: string) => {
    const next = sheet.map((row) => [...row]);
    next[selectedCell.r][selectedCell.c] = val;
    setSheet(next);
    onDirty();
  };

  const ribbonTabsMap: Record<EditableDocType, Array<[string, string]>> = {
    word: [
      ['home', '开始'],
      ['insert', '插入'],
      ['layout', '布局'],
      ['review', '审阅'],
      ['view', '视图'],
    ],
    excel: [
      ['home', '开始'],
      ['insert', '插入'],
      ['formula', '公式'],
      ['data', '数据'],
      ['view', '视图'],
    ],
    ppt: [
      ['home', '开始'],
      ['insert', '插入'],
      ['design', '设计'],
      ['transition', '切换'],
      ['slideshow', '幻灯片放映'],
    ],
    pdf: [
      ['home', '阅读与批注'],
      ['view', '视图'],
    ],
  };

  const docType = (tab.type === 'home' ? 'word' : tab.type) as EditableDocType;

  return (
    <div className="flex flex-1 flex-col">
      {/* Microsoft Office Ribbon × Material 3 Expressive */}
      <div
        className="no-print sticky top-[50px] z-30 flex flex-col gap-1.5 border-b px-3 pt-1.5 pb-2.5"
        style={{
          backgroundColor: 'var(--md-surface-container-low)',
          borderColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
        }}
      >
        <div className="no-scrollbar flex items-center gap-1 overflow-x-auto">
          <button
            onClick={onOpenBackstage}
            className="mr-1 h-[30px] shrink-0 cursor-pointer rounded-full px-3.5 text-xs font-bold"
            style={{
              backgroundColor: 'var(--md-primary)',
              color: 'var(--md-on-primary)',
            }}
          >
            文件
          </button>
          {ribbonTabsMap[docType].map(([key, label]) => (
            <button
              key={key}
              onClick={() => setRibbonTab(key)}
              className="m3-spring h-[30px] shrink-0 cursor-pointer px-3 text-xs font-semibold transition-all"
              style={{
                backgroundColor: ribbonTab === key ? 'var(--md-primary-container)' : 'transparent',
                color:
                  ribbonTab === key
                    ? 'var(--md-on-primary-container)'
                    : 'var(--md-on-surface-variant)',
                borderRadius: ribbonTab === key ? '10px' : '9999px',
              }}
            >
              {label}
            </button>
          ))}
          <div className="ml-auto flex shrink-0 items-center gap-1.5">
            <button
              onClick={onSave}
              className="inline-flex h-7 cursor-pointer items-center gap-1.5 rounded-full px-3 text-[11.5px] font-semibold"
              style={{
                backgroundColor: 'var(--md-secondary-container)',
                color: 'var(--md-on-secondary-container)',
              }}
            >
              <Save className="h-3.5 w-3.5" />
              保存 (Ctrl+S)
            </button>
          </div>
        </div>

        {/* Floating Expressive Ribbon Bar */}
        <div
          className="no-scrollbar flex min-h-[50px] items-center gap-2.5 overflow-x-auto rounded-[18px] px-3 py-1.5 shadow-xs"
          style={{ backgroundColor: 'var(--md-surface-container-lowest)' }}
        >
          {docType === 'word' && (
            <>
              <div className="m3-btn-group">
                <button onClick={() => document.execCommand('bold')}>
                  <b>B</b>
                </button>
                <button onClick={() => document.execCommand('italic')}>
                  <i>I</i>
                </button>
                <button onClick={() => document.execCommand('underline')}>
                  <u>U</u>
                </button>
              </div>
              <div className="m3-btn-group">
                <button onClick={() => document.execCommand('justifyLeft')}>左</button>
                <button onClick={() => document.execCommand('justifyCenter')}>中</button>
                <button onClick={() => document.execCommand('justifyRight')}>右</button>
              </div>
              <button
                onClick={() => window.print()}
                className="inline-flex h-8 cursor-pointer items-center gap-1.5 rounded-xl px-3 text-xs font-semibold"
                style={{ backgroundColor: 'var(--md-surface-container-low)' }}
              >
                <Printer className="h-3.5 w-3.5" />
                原生打印 / 导出 PDF
              </button>
            </>
          )}

          {docType === 'excel' && (
            <>
              <button
                onClick={() => {
                  const col = String.fromCharCode(65 + selectedCell.c);
                  const f = `=SUM(${col}2:${col}4)`;
                  setFormulaInput(f);
                  commitFormula(f);
                  onToast(`已插入公式 ${f}`);
                }}
                className="h-8 cursor-pointer rounded-xl px-3 text-xs font-semibold"
                style={{ backgroundColor: 'var(--md-surface-container-low)' }}
              >
                ∑ 自动求和
              </button>
              <span className="text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                点击单元格并在下方公式栏修改数值，合计行自动实时重算
              </span>
            </>
          )}

          {docType === 'ppt' && (
            <>
              <span className="text-xs font-semibold" style={{ color: 'var(--md-on-surface-variant)' }}>
                母版主题：
              </span>
              {(
                [
                  ['warm', '#C43E1C'],
                  ['cobalt', '#185ABD'],
                  ['emerald', '#107C41'],
                  ['light', '#FFDAD1'],
                ] as const
              ).map(([k, color]) => (
                <button
                  key={k}
                  onClick={() => {
                    setPptTheme(k);
                    onToast('已切换演示文稿母版配色');
                  }}
                  className="h-7 w-7 cursor-pointer rounded-full border-2 border-white shadow-xs"
                  style={{ backgroundColor: color }}
                />
              ))}
              <button
                onClick={() => onToast('全屏演示模式就绪（接入 ONLYOFFICE 运行时支持完整动画切换）')}
                className="ml-auto inline-flex h-8 cursor-pointer items-center gap-1.5 rounded-xl px-3 text-xs font-semibold"
                style={{
                  backgroundColor: 'var(--md-primary-container)',
                  color: 'var(--md-on-primary-container)',
                }}
              >
                <Play className="h-3.5 w-3.5" />
                从当前页放映
              </button>
            </>
          )}

          {docType === 'pdf' && (
            <span className="text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
              本地 PDF 阅读与批注视图（接入 ONLYOFFICE 9.3 运行时支持完整表单与批注）
            </span>
          )}
        </div>
      </div>

      {/* Main Editor Canvas */}
      {docType === 'word' && (
        <div className="flex flex-1 justify-center p-4 sm:p-8" style={{ backgroundColor: 'var(--canvas-bg)' }}>
          <article
            contentEditable
            suppressContentEditableWarning
            onInput={(e) => {
              setWordChars((e.currentTarget.textContent || '').replace(/\s+/g, '').length);
              onDirty();
            }}
            className="min-h-[680px] w-full max-w-[794px] rounded-2xl p-7 shadow-md outline-none sm:p-14"
            style={{
              backgroundColor: 'var(--paper-bg)',
              color: 'var(--paper-text)',
              lineHeight: 1.75,
            }}
          >
            <h1 className="mb-3 text-2xl font-extrabold" style={{ color: 'var(--md-primary)' }}>
              {tab.title}
            </h1>
            <p className="mb-3 text-[15px]">
              当前为 LocalOffice 轻量前端开发预览画布（可直接编辑文字、测试加粗/对齐与 Ctrl+S 本地保存）。当你执行{' '}
              <code>docker compose up -d --build</code> 部署到你的服务器后，此处将自动无缝切换为完整的{' '}
              <b>ONLYOFFICE 9.3 + x2t-wasm</b> 原生 Canvas Word 引擎，并自动注入我们的 Material 3 Expressive 皮肤。
            </p>
            <div
              className="my-4 rounded-2xl border-l-4 px-4 py-3 text-sm"
              style={{
                borderColor: 'var(--md-primary)',
                backgroundColor: 'color-mix(in srgb, var(--md-primary-container) 40%, transparent)',
              }}
            >
              <b>100% 本地离线保证：</b> 所有文档字节流均通过浏览器 File System Access API 与 OPFS 处理，不向任何后端接口上传用户文件内容。
            </div>
          </article>
        </div>
      )}

      {docType === 'excel' && (
        <div className="flex flex-1 flex-col">
          <div
            className="flex items-center gap-2 border-b px-3 py-1.5"
            style={{
              backgroundColor: 'var(--md-surface-container-low)',
              borderColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
            }}
          >
            <span
              className="grid h-7 w-14 place-items-center rounded-lg border text-xs font-bold"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
              }}
            >
              {String.fromCharCode(65 + selectedCell.c)}
              {selectedCell.r + 1}
            </span>
            <span
              className="grid h-7 place-items-center rounded-lg px-2.5 text-xs font-extrabold italic"
              style={{
                backgroundColor: 'var(--md-primary-container)',
                color: 'var(--md-on-primary-container)',
              }}
            >
              fx
            </span>
            <input
              value={formulaInput}
              onChange={(e) => setFormulaInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') commitFormula(formulaInput);
              }}
              onBlur={() => commitFormula(formulaInput)}
              className="h-7 flex-1 rounded-lg border px-2.5 font-mono text-xs outline-none"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
              }}
            />
          </div>

          <div className="flex-1 overflow-auto" style={{ backgroundColor: 'var(--paper-bg)' }}>
            <table className="w-full min-w-[680px] border-collapse text-[13px] tabular-nums">
              <thead>
                <tr>
                  <th className="w-10 border p-1.5 text-xs opacity-60" style={{ borderColor: 'var(--md-outline-variant)', backgroundColor: 'var(--md-surface-container-low)' }} />
                  {['A', 'B', 'C', 'D', 'E', 'F'].map((col) => (
                    <th
                      key={col}
                      className="border p-1.5 text-xs font-semibold"
                      style={{
                        borderColor: 'var(--md-outline-variant)',
                        backgroundColor: 'var(--md-surface-container-low)',
                      }}
                    >
                      {col}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {sheet.map((row, r) => (
                  <tr key={r}>
                    <td
                      className="border text-center text-xs font-semibold opacity-65"
                      style={{
                        borderColor: 'var(--md-outline-variant)',
                        backgroundColor: 'var(--md-surface-container-low)',
                      }}
                    >
                      {r + 1}
                    </td>
                    {row.map((cell, c) => {
                      const val = evalCell(cell);
                      const isNum = val !== '' && !Number.isNaN(Number(val));
                      const isSel = selectedCell.r === r && selectedCell.c === c;
                      const isTotal = r === 4 || (c === 5 && r > 0);
                      return (
                        <td
                          key={c}
                          onClick={() => {
                            setSelectedCell({ r, c });
                            setFormulaInput(cell);
                          }}
                          className={`cursor-cell border px-2.5 py-2 ${isNum ? 'text-right' : ''} ${r === 0 || isTotal ? 'font-bold' : ''}`}
                          style={{
                            borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
                            outline: isSel ? '2px solid var(--md-primary)' : 'none',
                            outlineOffset: '-2px',
                            color: isTotal ? 'var(--md-primary)' : 'var(--paper-text)',
                            backgroundColor:
                              r === 0 || isTotal
                                ? 'color-mix(in srgb, var(--md-primary-container) 30%, var(--paper-bg))'
                                : 'var(--paper-bg)',
                          }}
                        >
                          {isNum ? Number(val).toLocaleString('zh-CN') : val}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {(docType === 'ppt' || docType === 'pdf') && (
        <div className="flex flex-1 flex-col md:flex-row" style={{ backgroundColor: 'var(--canvas-bg)' }}>
          <aside
            className="flex gap-2 overflow-x-auto border-b p-3 md:w-56 md:flex-col md:border-r md:border-b-0"
            style={{
              backgroundColor: 'var(--md-surface-container-low)',
              borderColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
            }}
          >
            {slides.map((s, idx) => (
              <button
                key={idx}
                onClick={() => setSlideIdx(idx)}
                className="flex w-36 shrink-0 cursor-pointer flex-col rounded-xl p-2 text-left transition-all md:w-full"
                style={{
                  backgroundColor:
                    slideIdx === idx ? 'var(--md-primary-container)' : 'var(--md-surface-container-lowest)',
                }}
              >
                <span className="mb-1 text-[10px] font-bold opacity-65">幻灯片 {idx + 1}</span>
                <strong className="line-clamp-2 text-xs">{s.title}</strong>
              </button>
            ))}
          </aside>

          <div className="grid flex-1 place-items-center p-5 sm:p-8">
            <div
              className="flex aspect-video w-full max-w-[820px] flex-col justify-center gap-4 rounded-[22px] p-7 shadow-2xl sm:p-12"
              style={{
                background:
                  pptTheme === 'cobalt'
                    ? 'linear-gradient(135deg,#0B1B3B,#185ABD)'
                    : pptTheme === 'emerald'
                      ? 'linear-gradient(135deg,#082316,#107C41)'
                      : pptTheme === 'light'
                        ? 'linear-gradient(135deg,#FFF8F6,#FCE6DF)'
                        : 'linear-gradient(135deg,#211210,#5B1C0E 55%,#B83A18)',
                color: pptTheme === 'light' ? '#2B1510' : '#FFFFFF',
              }}
            >
              <h1 className="text-xl font-extrabold sm:text-3xl">{slides[slideIdx].title}</h1>
              <p className="text-xs opacity-90 sm:text-base">{slides[slideIdx].sub}</p>
              <div className="mt-2 grid grid-cols-1 gap-2.5 sm:grid-cols-3">
                {slides[slideIdx].points.map((pt) => (
                  <div
                    key={pt}
                    className="rounded-2xl border p-3.5 text-xs font-semibold sm:text-sm"
                    style={{
                      backgroundColor:
                        pptTheme === 'light' ? 'rgba(196,62,28,0.08)' : 'rgba(255,255,255,0.14)',
                      borderColor:
                        pptTheme === 'light' ? 'rgba(196,62,28,0.2)' : 'rgba(255,255,255,0.22)',
                    }}
                  >
                    {pt}
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Status Bar */}
      <footer
        className="no-print flex min-h-[32px] flex-wrap items-center justify-between gap-2 border-t px-3.5 py-1 text-[11.5px]"
        style={{
          backgroundColor: 'var(--md-surface-container)',
          borderColor: 'color-mix(in srgb, var(--md-outline-variant) 45%, transparent)',
          color: 'var(--md-on-surface-variant)',
        }}
      >
        <div className="flex items-center gap-3">
          <span>{tab.title}</span>
          {docType === 'word' && <span>{wordChars} 字符</span>}
          <span className="font-semibold" style={{ color: 'var(--md-primary)' }}>
            ● 纯本地运行（零上传）
          </span>
        </div>
        <span>{tab.fileHandle ? '已绑定磁盘句柄 (Ctrl+S 原地覆写)' : '支持 Ctrl+S 另存至本机磁盘'}</span>
      </footer>
    </div>
  );
}
