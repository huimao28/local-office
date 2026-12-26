import { useState } from 'react';
import {
  ChevronDown,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Plus,
  Presentation,
  RotateCcw,
  Search,
  ShieldCheck,
  Sparkles,
  Trash2,
  Type,
} from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { OFFICE_TEMPLATES } from '@/engine/templates';
import type { EditableDocType } from '@/types/office';

type FilterType = 'all' | EditableDocType;

export function HomeHub() {
  const {
    tabs,
    recentFiles,
    opfsDrafts,
    runtimeStatus,
    switchTab,
    createBlankDocument,
    createFromTemplate,
    openLocalFileViaPicker,
    openRecentFile,
    recoverOpfsDraft,
    discardOpfsDraft,
    openBackstage,
  } = useWorkspaceStore();

  const [query, setQuery] = useState('');
  const [filter, setFilter] = useState<FilterType>('all');
  const [splitOpen, setSplitOpen] = useState(false);
  const [fabOpen, setFabOpen] = useState(false);

  const openEditorTabs = tabs.filter((t) => t.type !== 'home');
  const mergedCards = [
    ...recentFiles.map((r) => ({
      id: r.id,
      title: r.name,
      type: r.type,
      subtitle: `${(r.size / 1024).toFixed(1)} KB · 本机磁盘`,
      dirty: Boolean(r.unsaved),
      onClick: () => void openRecentFile(r),
    })),
    ...openEditorTabs
      .filter((t) => !recentFiles.some((r) => r.name === t.title))
      .map((t) => ({
        id: t.id,
        title: t.title,
        type: t.type as EditableDocType,
        subtitle: t.fileHandle ? '本机文件句柄已绑定' : '演示工作簿 · 点击直接体验',
        dirty: t.dirty,
        onClick: () => switchTab(t.id),
      })),
  ].filter((item) => {
    if (filter !== 'all' && item.type !== filter) return false;
    if (query.trim() && !item.title.toLowerCase().includes(query.trim().toLowerCase())) return false;
    return true;
  });

  return (
    <section
      className="relative flex-1 px-4 pt-6 pb-28 sm:px-8"
      style={{
        background:
          'radial-gradient(circle at 10% 4%, color-mix(in srgb, var(--md-primary-container) 45%, transparent) 0%, transparent 40%), radial-gradient(circle at 90% 10%, color-mix(in srgb, var(--brand-ppt-soft) 32%, transparent) 0%, transparent 35%), var(--md-surface)',
      }}
      onClick={() => splitOpen && setSplitOpen(false)}
    >
      <div className="mx-auto flex max-w-[1140px] flex-col gap-7">
        {/* Hero */}
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div>
            <h1 className="mb-1.5 text-2xl font-extrabold tracking-tight sm:text-[32px]">
              你好，开始纯本地创作
            </h1>
            <p className="text-sm" style={{ color: 'var(--md-on-surface-variant)' }}>
              所有 Word / Excel / PowerPoint / PDF 操作 100% 在本机浏览器离线完成，适配 Googlebook、Chromebook 与全平台 Chromium。
            </p>
          </div>

          <div className="flex w-full max-w-[540px] flex-wrap items-center gap-2.5">
            {/* Search Pill */}
            <div
              className="flex h-11 min-w-[200px] flex-1 items-center gap-2.5 rounded-full border px-4 shadow-xs"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
              }}
            >
              <Search className="h-4 w-4 shrink-0 opacity-60" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="搜索本机文档..."
                className="w-full bg-transparent text-sm outline-none"
              />
            </div>

            {/* M3 Expressive Split Button */}
            <div className="relative inline-flex items-stretch gap-0.5">
              <button
                onClick={() => void openLocalFileViaPicker()}
                className="m3-spring inline-flex h-11 cursor-pointer items-center gap-2 rounded-l-full rounded-r-[6px] px-4 text-[13.5px] font-bold transition-transform hover:brightness-105 active:scale-95"
                style={{
                  backgroundColor: 'var(--md-primary)',
                  color: 'var(--md-on-primary)',
                }}
              >
                <FolderOpen className="h-4 w-4" />
                打开本地文件
              </button>
              <button
                onClick={(e) => {
                  e.stopPropagation();
                  setSplitOpen((v) => !v);
                }}
                aria-label="更多打开选项"
                className="m3-spring grid h-11 w-9 cursor-pointer place-items-center rounded-l-[6px] rounded-r-full transition-transform hover:brightness-105 active:scale-95"
                style={{
                  backgroundColor: 'var(--md-primary)',
                  color: 'var(--md-on-primary)',
                }}
              >
                <ChevronDown className="h-4 w-4" />
              </button>

              {splitOpen && (
                <div
                  className="absolute top-[50px] right-0 z-50 flex w-60 flex-col gap-0.5 rounded-[20px] border p-1.5 shadow-xl"
                  style={{
                    backgroundColor: 'var(--md-surface-container-lowest)',
                    borderColor: 'var(--md-outline-variant)',
                  }}
                >
                  <button
                    onClick={() => {
                      setSplitOpen(false);
                      void openLocalFileViaPicker();
                    }}
                    className="flex cursor-pointer items-center gap-2.5 rounded-xl px-3 py-2.5 text-left text-[13px] font-medium hover:opacity-85"
                    style={{ backgroundColor: 'var(--md-surface-container-low)' }}
                  >
                    <FolderOpen className="h-4 w-4" />
                    选择 .docx / .xlsx / .pptx / .pdf
                  </button>
                  <button
                    onClick={() => {
                      setSplitOpen(false);
                      openBackstage('fonts');
                    }}
                    className="flex cursor-pointer items-center gap-2.5 rounded-xl px-3 py-2.5 text-left text-[13px] font-medium hover:opacity-85"
                  >
                    <Type className="h-4 w-4" />
                    管理本机系统字体
                  </button>
                  <button
                    onClick={() => {
                      setSplitOpen(false);
                      openBackstage('offline');
                    }}
                    className="flex cursor-pointer items-center gap-2.5 rounded-xl px-3 py-2.5 text-left text-[13px] font-medium hover:opacity-85"
                  >
                    <ShieldCheck className="h-4 w-4" />
                    查看 ONLYOFFICE + x2t 状态
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>

        {/* Runtime Status Notice when assets not yet fetched locally */}
        {runtimeStatus.checked && (!runtimeStatus.onlyofficeReady || !runtimeStatus.x2tReady) && (
          <div
            className="flex flex-wrap items-center justify-between gap-3 rounded-[20px] border px-4 py-3 text-[13px]"
            style={{
              backgroundColor: 'var(--md-surface-container-lowest)',
              borderColor: 'var(--md-outline-variant)',
            }}
          >
            <div>
              <strong className="font-bold">当前处于轻量前端开发 / 预览模式：</strong>
              <span style={{ color: 'var(--md-on-surface-variant)' }}>
                尚未检测到 <code>/vendor/onlyoffice</code> 或 <code>/vendor/x2t</code> 静态运行时。运行{' '}
                <code>docker compose up --build</code> 或 <code>pnpm fetch:assets</code> 后即可自动切换为完整 ONLYOFFICE 9.3 + x2t-wasm 内核。
              </span>
            </div>
            <button
              onClick={() => openBackstage('offline')}
              className="cursor-pointer rounded-full px-3.5 py-1.5 text-xs font-bold"
              style={{
                backgroundColor: 'var(--md-primary-container)',
                color: 'var(--md-on-primary-container)',
              }}
            >
              查看部署说明
            </button>
          </div>
        )}

        {/* OPFS Unsaved Draft Crash-Recovery Strip */}
        {opfsDrafts.length > 0 && (
          <div
            className="flex flex-col gap-3 rounded-[24px] border p-4 shadow-xs"
            style={{
              backgroundColor: 'color-mix(in srgb, var(--md-primary-container) 35%, var(--md-surface-container-lowest))',
              borderColor: 'color-mix(in srgb, var(--md-primary) 28%, var(--md-outline-variant))',
            }}
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <RotateCcw className="h-4 w-4" style={{ color: 'var(--md-primary)' }} />
                <strong className="text-[13.5px] font-bold">
                  检测到 {opfsDrafts.length} 份未保存的本地草稿（OPFS 崩溃保护）
                </strong>
              </div>
              <span className="text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                所有草稿仅存于本机浏览器私有文件系统
              </span>
            </div>

            <div className="flex flex-col gap-2">
              {opfsDrafts.map((draft) => (
                <div
                  key={draft.draftKey}
                  className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border px-3.5 py-2.5"
                  style={{
                    backgroundColor: 'var(--md-surface-container-lowest)',
                    borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                  }}
                >
                  <div className="min-w-0">
                    <div className="truncate text-[13px] font-bold">{draft.title}</div>
                    <div className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                      {(draft.size / 1024).toFixed(1)} KB · 上次自动暂存{' '}
                      {new Date(draft.updatedAt).toLocaleString('zh-CN', {
                        month: '2-digit',
                        day: '2-digit',
                        hour: '2-digit',
                        minute: '2-digit',
                      })}
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => void recoverOpfsDraft(draft)}
                      className="m3-spring inline-flex cursor-pointer items-center gap-1.5 rounded-full px-3.5 py-1.5 text-xs font-bold transition-transform hover:brightness-105 active:scale-95"
                      style={{
                        backgroundColor: 'var(--md-primary)',
                        color: 'var(--md-on-primary)',
                      }}
                    >
                      <RotateCcw className="h-3.5 w-3.5" />
                      恢复继续编辑
                    </button>
                    <button
                      onClick={() => void discardOpfsDraft(draft.draftKey)}
                      title="丢弃此草稿"
                      className="m3-spring inline-flex cursor-pointer items-center gap-1 rounded-full border px-3 py-1.5 text-xs font-semibold transition-transform hover:opacity-80 active:scale-95"
                      style={{
                        borderColor: 'var(--md-outline-variant)',
                        color: 'var(--md-on-surface-variant)',
                      }}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      丢弃
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Quick Create Strip (Expressive Shapes) */}
        <div>
          <h2 className="mb-3 text-[15px] font-bold">快速新建 / 体验套件</h2>
          <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
            <button
              onClick={() => switchTab('demo-word')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[24px] border p-4 text-left shadow-xs transition-all hover:-translate-y-1 hover:shadow-md active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-squircle grid h-11 w-11 shrink-0 place-items-center text-lg font-extrabold"
                style={{ backgroundColor: 'var(--brand-word-soft)', color: 'var(--brand-word)' }}
              >
                W
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-sm font-bold">Word 文档</strong>
                <span className="block truncate text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                  .docx · 分页与审阅
                </span>
              </div>
            </button>

            <button
              onClick={() => switchTab('demo-excel')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[24px] border p-4 text-left shadow-xs transition-all hover:-translate-y-1 hover:shadow-md active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-pill-tile grid h-11 w-11 shrink-0 place-items-center text-lg font-extrabold"
                style={{ backgroundColor: 'var(--brand-excel-soft)', color: 'var(--brand-excel)' }}
              >
                X
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-sm font-bold">Excel 表格</strong>
                <span className="block truncate text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                  .xlsx · 公式与透视
                </span>
              </div>
            </button>

            <button
              onClick={() => switchTab('demo-ppt')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[24px] border p-4 text-left shadow-xs transition-all hover:-translate-y-1 hover:shadow-md active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-arch grid h-11 w-11 shrink-0 place-items-center text-lg font-extrabold"
                style={{ backgroundColor: 'var(--brand-ppt-soft)', color: 'var(--brand-ppt)' }}
              >
                P
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-sm font-bold">PowerPoint</strong>
                <span className="block truncate text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                  .pptx · 母版与放映
                </span>
              </div>
            </button>

            <button
              onClick={() => openBackstage('offline')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[24px] border p-4 text-left shadow-xs transition-all hover:-translate-y-1 hover:shadow-md active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="grid h-11 w-11 shrink-0 place-items-center rounded-full"
                style={{
                  backgroundColor: 'var(--md-primary-container)',
                  color: 'var(--md-on-primary-container)',
                }}
              >
                <ShieldCheck className="h-5 w-5" />
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-sm font-bold">离线隐私空间</strong>
                <span className="block truncate text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                  OPFS 保护 · 零上传
                </span>
              </div>
            </button>
          </div>
        </div>

        {/* 6 Real Local OOXML Templates */}
        <div>
          <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Sparkles className="h-4 w-4" style={{ color: 'var(--md-primary)' }} />
              <h2 className="text-[15px] font-bold">精选本地模板</h2>
            </div>
            <span className="text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
              浏览器内置 OOXML 实时生成 · 无需联网下载
            </span>
          </div>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {OFFICE_TEMPLATES.map((tpl) => {
              const palette =
                tpl.type === 'word'
                  ? { bg: 'var(--brand-word-soft)', fg: 'var(--brand-word)', Icon: FileText }
                  : tpl.type === 'excel'
                    ? { bg: 'var(--brand-excel-soft)', fg: 'var(--brand-excel)', Icon: FileSpreadsheet }
                    : { bg: 'var(--brand-ppt-soft)', fg: 'var(--brand-ppt)', Icon: Presentation };
              const Icon = palette.Icon;
              return (
                <button
                  key={tpl.id}
                  onClick={() => createFromTemplate(tpl.id)}
                  className="m3-spring flex cursor-pointer items-start gap-3 rounded-[20px] border p-3.5 text-left shadow-xs transition-all hover:-translate-y-0.5 hover:shadow-md active:scale-[0.98]"
                  style={{
                    backgroundColor: 'var(--md-surface-container-lowest)',
                    borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                  }}
                >
                  <div
                    className="grid h-10 w-10 shrink-0 place-items-center rounded-2xl"
                    style={{ backgroundColor: palette.bg, color: palette.fg }}
                  >
                    <Icon className="h-5 w-5" />
                  </div>
                  <div className="min-w-0 flex-1">
                    <div className="flex items-center justify-between gap-2">
                      <strong className="truncate text-[13.5px] font-bold">{tpl.title}</strong>
                      <span
                        className="shrink-0 rounded-full px-2 py-0.5 text-[10px] font-bold"
                        style={{ backgroundColor: palette.bg, color: palette.fg }}
                      >
                        .{tpl.extension}
                      </span>
                    </div>
                    <p
                      className="mt-0.5 line-clamp-2 text-[11.5px] leading-relaxed"
                      style={{ color: 'var(--md-on-surface-variant)' }}
                    >
                      {tpl.description}
                    </p>
                  </div>
                </button>
              );
            })}
          </div>
        </div>

        {/* Recent Local Files */}
        <div>
          <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
            <h2 className="text-[15px] font-bold">本机文档</h2>
            <div
              className="inline-flex items-center gap-1 rounded-full p-1"
              style={{ backgroundColor: 'var(--md-surface-container)' }}
            >
              {(
                [
                  ['all', '全部'],
                  ['word', 'Word'],
                  ['excel', 'Excel'],
                  ['ppt', 'PPT'],
                ] as const
              ).map(([key, label]) => (
                <button
                  key={key}
                  onClick={() => setFilter(key)}
                  className="m3-spring h-7 cursor-pointer px-3 text-xs font-semibold transition-all"
                  style={{
                    backgroundColor: filter === key ? 'var(--md-primary-container)' : 'transparent',
                    color:
                      filter === key
                        ? 'var(--md-on-primary-container)'
                        : 'var(--md-on-surface-variant)',
                    borderRadius: filter === key ? '10px' : '9999px',
                  }}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-3">
            {mergedCards.map((card) => (
              <div
                key={card.id}
                onClick={card.onClick}
                className="m3-spring flex cursor-pointer flex-col overflow-hidden rounded-[20px] border shadow-xs transition-all hover:-translate-y-1 hover:shadow-md"
                style={{
                  backgroundColor: 'var(--md-surface-container-lowest)',
                  borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                }}
              >
                <div
                  className="relative flex h-32 items-start justify-center overflow-hidden p-3.5"
                  style={{ backgroundColor: 'var(--md-surface-container-low)' }}
                >
                  {card.type === 'word' && (
                    <div
                      className="flex h-28 w-4/5 flex-col gap-1.5 rounded-t-lg p-3 shadow-xs"
                      style={{ backgroundColor: 'var(--paper-bg)' }}
                    >
                      <div className="h-2 w-2/3 rounded-full" style={{ backgroundColor: 'var(--brand-word)' }} />
                      <div className="h-1.5 w-11/12 rounded-full opacity-25" style={{ backgroundColor: 'var(--md-outline)' }} />
                      <div className="h-1.5 w-5/6 rounded-full opacity-25" style={{ backgroundColor: 'var(--md-outline)' }} />
                      <div className="h-1.5 w-3/4 rounded-full opacity-25" style={{ backgroundColor: 'var(--md-outline)' }} />
                    </div>
                  )}
                  {card.type === 'excel' && (
                    <div
                      className="grid h-24 w-11/12 grid-cols-4 grid-rows-4 overflow-hidden rounded-lg border shadow-xs"
                      style={{
                        backgroundColor: 'var(--paper-bg)',
                        borderColor: 'var(--md-outline-variant)',
                      }}
                    >
                      {Array.from({ length: 16 }).map((_, idx) => (
                        <div
                          key={idx}
                          className="border-r border-b"
                          style={{
                            borderColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
                            backgroundColor: idx < 4 ? 'var(--brand-excel-soft)' : 'transparent',
                          }}
                        />
                      ))}
                    </div>
                  )}
                  {(card.type === 'ppt' || card.type === 'pdf') && (
                    <div
                      className="flex aspect-video w-11/12 flex-col justify-end rounded-xl p-3 text-white shadow-md"
                      style={{
                        background:
                          card.type === 'pdf'
                            ? 'linear-gradient(135deg,#3B0D0C,#B3261E)'
                            : 'linear-gradient(135deg,#271513 0%,#6D2212 55%,#C43E1C 100%)',
                      }}
                    >
                      <small className="text-[10px] opacity-80">16:9 本地文稿</small>
                      <strong className="truncate text-xs">{card.title}</strong>
                    </div>
                  )}
                  {card.dirty && (
                    <span className="absolute top-2.5 right-2.5 rounded-full bg-amber-100 px-2.5 py-0.5 text-[10.5px] font-bold text-amber-900">
                      未保存
                    </span>
                  )}
                </div>

                <div className="flex flex-col gap-1 px-4 py-3">
                  <strong className="truncate text-[13.5px] font-bold">{card.title}</strong>
                  <span className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                    {card.subtitle}
                  </span>
                </div>
              </div>
            ))}
          </div>
        </div>

        {/* Optional MIIT ICP Filing Footer (shown automatically when VITE_ICP_RECORD is set) */}
        {import.meta.env.VITE_ICP_RECORD && (
          <footer
            className="mt-6 border-t pt-4 text-center text-xs"
            style={{
              borderColor: 'color-mix(in srgb, var(--md-outline-variant) 45%, transparent)',
              color: 'var(--md-on-surface-variant)',
            }}
          >
            <a
              href="https://beian.miit.gov.cn/"
              target="_blank"
              rel="noreferrer"
              className="hover:underline"
            >
              {import.meta.env.VITE_ICP_RECORD}
            </a>
          </footer>
        )}
      </div>

      {/* M3 Expressive FAB Menu */}
      <div className="fixed right-5 bottom-5 z-50 flex flex-col items-end gap-2.5">
        {fabOpen && (
          <div className="flex flex-col items-end gap-2">
            {(
              [
                ['word', 'W', 'var(--brand-word-soft)', 'var(--brand-word)', '新建 Word 文档'],
                ['excel', 'X', 'var(--brand-excel-soft)', 'var(--brand-excel)', '新建 Excel 表格'],
                ['ppt', 'P', 'var(--brand-ppt-soft)', 'var(--brand-ppt)', '新建 PowerPoint'],
              ] as const
            ).map(([type, badge, bg, fg, label]) => (
              <button
                key={type}
                onClick={() => {
                  setFabOpen(false);
                  createBlankDocument(type);
                }}
                className="m3-spring flex h-10 cursor-pointer items-center gap-2.5 rounded-full border px-3.5 text-[13px] font-semibold shadow-lg transition-transform hover:-translate-x-1"
                style={{
                  backgroundColor: 'var(--md-surface-container-lowest)',
                  borderColor: 'var(--md-outline-variant)',
                }}
              >
                <span
                  className="grid h-5 w-5 place-items-center rounded-md text-[10px] font-extrabold"
                  style={{ backgroundColor: bg, color: fg }}
                >
                  {badge}
                </span>
                {label}
              </button>
            ))}
          </div>
        )}

        <button
          onClick={() => setFabOpen((v) => !v)}
          className="m3-spring flex h-14 cursor-pointer items-center gap-2.5 px-5 text-sm font-bold shadow-xl transition-all hover:scale-105 active:scale-95"
          style={{
            borderRadius: fabOpen ? '9999px' : '18px',
            backgroundColor: fabOpen ? 'var(--md-primary)' : 'var(--md-primary-container)',
            color: fabOpen ? 'var(--md-on-primary)' : 'var(--md-on-primary-container)',
          }}
        >
          <Plus className={`h-5 w-5 transition-transform ${fabOpen ? 'rotate-45' : ''}`} />
          <span>新建文档</span>
        </button>
      </div>
    </section>
  );
}
