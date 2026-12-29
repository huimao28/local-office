import { useEffect, useState } from 'react';
import { ArrowLeft, Download, FileDown, HardDrive, Printer, RefreshCw, Save, Type } from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { getStorageQuotaSummary, requestPersistentStorage } from '@/services/storage';
import { METRIC_COMPATIBLE_FONT_MAP } from '@/services/localFonts';

export function BackstageModal() {
  const {
    backstageOpen,
    backstageSection,
    tabs,
    activeTabId,
    runtimeStatus,
    localFonts,
    openBackstage,
    closeBackstage,
    saveActiveDocument,
    exportActiveDocumentAsPdf,
    refreshLocalFonts,
    showToast,
  } = useWorkspaceStore();

  const [quota, setQuota] = useState({ usageMB: 0, quotaMB: 0, persisted: false });

  useEffect(() => {
    if (!backstageOpen) return;
    void getStorageQuotaSummary().then(setQuota);
  }, [backstageOpen]);

  if (!backstageOpen) return null;

  const activeTab = tabs.find((t) => t.id === activeTabId);
  const hasActiveDoc = Boolean(activeTab && activeTab.type !== 'home');

  return (
    <div
      onClick={(e) => {
        if (e.target === e.currentTarget) closeBackstage();
      }}
      className="no-print fixed inset-0 z-80 flex items-center justify-center bg-black/45 p-3 backdrop-blur-xs"
    >
      <div
        className="grid max-h-[88vh] w-full max-w-[760px] grid-cols-1 overflow-hidden rounded-[28px] shadow-2xl md:grid-cols-[210px_1fr]"
        style={{ backgroundColor: 'var(--md-surface-container-lowest)' }}
      >
        {/* Left M3 Navigation Rail */}
        <nav
          className="flex flex-row flex-wrap gap-1.5 p-3 md:flex-col md:p-4"
          style={{
            backgroundColor: 'var(--md-primary-container)',
            color: 'var(--md-on-primary-container)',
          }}
        >
          <button
            onClick={closeBackstage}
            className="inline-flex h-9 cursor-pointer items-center gap-2 rounded-full px-3.5 text-[13px] font-bold hover:bg-white/25"
          >
            <ArrowLeft className="h-4 w-4" />
            返回
          </button>

          {(
            [
              ['info', '文档信息'],
              ['export', '保存与导出'],
              ['offline', '存储与引擎'],
              ['fonts', '本机字体'],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              onClick={() => openBackstage(key)}
              className="h-9 cursor-pointer rounded-full px-3.5 text-left text-[13px] font-semibold transition-colors"
              style={{
                backgroundColor: backstageSection === key ? 'var(--md-primary)' : 'transparent',
                color:
                  backstageSection === key
                    ? 'var(--md-on-primary)'
                    : 'var(--md-on-primary-container)',
              }}
            >
              {label}
            </button>
          ))}
        </nav>

        {/* Right Body */}
        <div className="flex flex-col gap-4 overflow-y-auto p-6">
          {backstageSection === 'info' && (
            <>
              <h2 className="text-xl font-extrabold">文档信息</h2>
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <StatCard label="当前文档" value={hasActiveDoc ? activeTab!.title : '未打开文档'} />
                <StatCard
                  label="存储位置"
                  value={
                    !hasActiveDoc
                      ? '本机工作台'
                      : activeTab?.fileHandle
                        ? '本机磁盘（支持 Ctrl+S 原地覆盖）'
                        : '本机浏览器文档库'
                  }
                />
                <StatCard label="隐私保障" value="全程本机离线处理 · 零文档上传" highlight />
                <StatCard
                  label="本地引擎"
                  value={
                    runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady
                      ? '完整编辑与转换引擎已就绪'
                      : '轻量兼容模式'
                  }
                  highlight={runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady}
                />
              </div>
              {hasActiveDoc && (
                <div className="flex flex-wrap gap-2.5 pt-1">
                  <button
                    onClick={() => {
                      void saveActiveDocument(false);
                      closeBackstage();
                    }}
                    className="inline-flex h-10 cursor-pointer items-center gap-2 rounded-full px-5 text-xs font-bold"
                    style={{ backgroundColor: 'var(--md-primary)', color: 'var(--md-on-primary)' }}
                  >
                    <Save className="h-4 w-4" />
                    保存 (Ctrl+S)
                  </button>
                  <button
                    onClick={() => {
                      exportActiveDocumentAsPdf();
                      closeBackstage();
                    }}
                    className="inline-flex h-10 cursor-pointer items-center gap-2 rounded-full px-5 text-xs font-bold"
                    style={{
                      backgroundColor: 'var(--md-secondary-container)',
                      color: 'var(--md-on-secondary-container)',
                    }}
                  >
                    <FileDown className="h-4 w-4" />
                    导出为 PDF
                  </button>
                </div>
              )}
            </>
          )}

          {backstageSection === 'export' && (
            <>
              <h2 className="text-xl font-extrabold">保存与本地导出</h2>
              <p className="text-sm" style={{ color: 'var(--md-on-surface-variant)' }}>
                所有文档保存与格式转换均在本机完成，支持原地保存、另存副本或导出矢量 PDF。
              </p>
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <button
                  disabled={!hasActiveDoc}
                  onClick={() => {
                    void saveActiveDocument(true);
                    closeBackstage();
                  }}
                  className="flex cursor-pointer items-center gap-3 rounded-2xl border p-4 text-left disabled:cursor-not-allowed disabled:opacity-50"
                  style={{ borderColor: 'var(--md-outline-variant)' }}
                >
                  <Download className="h-5 w-5" style={{ color: 'var(--md-primary)' }} />
                  <div>
                    <strong className="block text-sm">另存为原格式</strong>
                    <span className="text-xs opacity-70">.docx / .xlsx / .pptx</span>
                  </div>
                </button>
                <button
                  disabled={!hasActiveDoc}
                  onClick={() => {
                    exportActiveDocumentAsPdf();
                    closeBackstage();
                  }}
                  className="flex cursor-pointer items-center gap-3 rounded-2xl border p-4 text-left disabled:cursor-not-allowed disabled:opacity-50"
                  style={{ borderColor: 'var(--md-outline-variant)' }}
                >
                  <FileDown className="h-5 w-5" style={{ color: 'var(--md-primary)' }} />
                  <div>
                    <strong className="block text-sm">导出为 PDF</strong>
                    <span className="text-xs opacity-70">本地矢量转换 · 离线可用</span>
                  </div>
                </button>
                <button
                  disabled={!hasActiveDoc}
                  onClick={() => {
                    closeBackstage();
                    window.print();
                  }}
                  className="flex cursor-pointer items-center gap-3 rounded-2xl border p-4 text-left disabled:cursor-not-allowed disabled:opacity-50"
                  style={{ borderColor: 'var(--md-outline-variant)' }}
                >
                  <Printer className="h-5 w-5" style={{ color: 'var(--md-primary)' }} />
                  <div>
                    <strong className="block text-sm">系统打印</strong>
                    <span className="text-xs opacity-70">调用本机打印机</span>
                  </div>
                </button>
              </div>
            </>
          )}

          {backstageSection === 'offline' && (
            <>
              <h2 className="text-xl font-extrabold">纯本地离线引擎与存储</h2>
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <StatCard
                  label="ONLYOFFICE 静态运行时"
                  value={
                    runtimeStatus.onlyofficeReady
                      ? `已就绪 (${runtimeStatus.onlyofficeBaseUrl})`
                      : '未检测到（需执行 fetch:assets 或 Docker 构建）'
                  }
                  highlight={runtimeStatus.onlyofficeReady}
                />
                <StatCard
                  label="x2t-wasm 转换引擎"
                  value={
                    runtimeStatus.x2tReady
                      ? `已就绪 (${runtimeStatus.x2tBaseUrl})`
                      : '未检测到（需执行 fetch:assets 或 Docker 构建）'
                  }
                  highlight={runtimeStatus.x2tReady}
                />
                <StatCard
                  label="本机离线缓存用量"
                  value={`${quota.usageMB} MB / ${quota.quotaMB} MB`}
                />
                <StatCard
                  label="持久化存储保护"
                  value={quota.persisted ? '已开启（不会被系统自动清理）' : '标准缓存配额'}
                  highlight={quota.persisted}
                />
              </div>

              <div className="flex flex-wrap gap-2.5">
                <button
                  onClick={async () => {
                    const ok = await requestPersistentStorage();
                    setQuota(await getStorageQuotaSummary());
                    showToast(ok ? '已申请本机持久化存储保护' : '浏览器暂未授予持久化权限');
                  }}
                  className="inline-flex h-9 cursor-pointer items-center gap-2 rounded-full px-4 text-xs font-bold"
                  style={{
                    backgroundColor: 'var(--md-primary-container)',
                    color: 'var(--md-on-primary-container)',
                  }}
                >
                  <HardDrive className="h-4 w-4" />
                  申请持久化离线缓存
                </button>
              </div>
            </>
          )}

          {backstageSection === 'fonts' && (
            <>
              <h2 className="text-xl font-extrabold">本机字体与排版度量映射</h2>
              <p className="text-xs leading-relaxed" style={{ color: 'var(--md-on-surface-variant)' }}>
                在 Googlebook / Chromebook / Linux 上，当文档使用 Windows 字体时，自动使用等宽等高的度量兼容字体防止分页错乱；并可通过 Chromium Local Font Access API 读取你本机安装的字体。
              </p>

              <div className="flex items-center justify-between rounded-2xl p-3.5" style={{ backgroundColor: 'var(--md-surface-container-low)' }}>
                <div className="flex items-center gap-2.5">
                  <Type className="h-4 w-4" style={{ color: 'var(--md-primary)' }} />
                  <span className="text-xs font-semibold">
                    {localFonts.permissionGranted
                      ? `已授权读取 ${localFonts.familyCount} 套本机字体`
                      : localFonts.supported
                        ? '支持 Local Font Access API（点击授权读取本机字体）'
                        : typeof window !== 'undefined' && !window.isSecureContext
                          ? '当前为非 HTTPS (http://) 访问，浏览器已暂时隐藏本机字体 API（上线 https://huimaodocs.com 后自动解锁）'
                          : '当前浏览器不支持 Local Font Access API'}
                  </span>
                </div>
                {localFonts.supported && (
                  <button
                    onClick={() => void refreshLocalFonts()}
                    className="inline-flex h-8 cursor-pointer items-center gap-1.5 rounded-full px-3.5 text-xs font-bold"
                    style={{ backgroundColor: 'var(--md-primary)', color: 'var(--md-on-primary)' }}
                  >
                    <RefreshCw className="h-3.5 w-3.5" />
                    读取本机字体
                  </button>
                )}
              </div>

              <div className="grid grid-cols-2 gap-2 text-xs">
                {Object.entries(METRIC_COMPATIBLE_FONT_MAP).map(([winFont, fallback]) => (
                  <div
                    key={winFont}
                    className="flex items-center justify-between rounded-xl px-3 py-2"
                    style={{ backgroundColor: 'var(--md-surface-container-low)' }}
                  >
                    <span className="font-semibold">{winFont}</span>
                    <span style={{ color: 'var(--md-on-surface-variant)' }}>→ {fallback}</span>
                  </div>
                ))}
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

function StatCard({
  label,
  value,
  highlight = false,
}: {
  label: string;
  value: string;
  highlight?: boolean;
}) {
  return (
    <div
      className="rounded-2xl px-4 py-3"
      style={{ backgroundColor: 'var(--md-surface-container-low)' }}
    >
      <small className="mb-1 block text-[11px]" style={{ color: 'var(--md-on-surface-variant)' }}>
        {label}
      </small>
      <strong
        className="text-[13px] font-bold"
        style={{ color: highlight ? '#149650' : 'var(--md-on-surface)' }}
      >
        {value}
      </strong>
    </div>
  );
}
