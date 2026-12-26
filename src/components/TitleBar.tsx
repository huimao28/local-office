import { Moon, Plus, Save, Sparkles, Sun, X } from 'lucide-react';
import { BRAND } from '@/config/brand';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import type { DocAppType } from '@/types/office';

const BADGE_STYLE: Record<DocAppType, { label: string; bg: string; fg: string; round?: boolean }> = {
  home: {
    label: '⌂',
    bg: 'var(--md-primary-container)',
    fg: 'var(--md-on-primary-container)',
    round: true,
  },
  word: { label: 'W', bg: 'var(--brand-word-soft)', fg: 'var(--brand-word)' },
  excel: { label: 'X', bg: 'var(--brand-excel-soft)', fg: 'var(--brand-excel)' },
  ppt: { label: 'P', bg: 'var(--brand-ppt-soft)', fg: 'var(--brand-ppt)' },
  pdf: { label: 'PDF', bg: 'var(--brand-pdf-soft)', fg: 'var(--brand-pdf)' },
};

export function TitleBar() {
  const {
    tabs,
    activeTabId,
    themeMode,
    runtimeStatus,
    aiDrawerOpen,
    switchTab,
    closeTab,
    createBlankDocument,
    saveActiveDocument,
    toggleThemeMode,
    openBackstage,
    toggleAiDrawer,
  } = useWorkspaceStore();

  const activeTab = tabs.find((t) => t.id === activeTabId);
  const activeType: DocAppType = activeTab?.type ?? 'home';
  const markLabel =
    activeType === 'home'
      ? BRAND.shortMark
      : activeType === 'word'
        ? 'W'
        : activeType === 'excel'
          ? 'X'
          : activeType === 'ppt'
            ? 'P'
            : 'F';

  return (
    <header
      className="no-print sticky top-0 z-40 flex min-h-[50px] items-center gap-2 px-3 py-1.5 select-none border-b"
      style={{
        backgroundColor: 'var(--md-surface-container)',
        borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
      }}
    >
      {/* Brand Home Pill */}
      <button
        onClick={() => switchTab('home')}
        title={`返回 ${BRAND.appName} 主页`}
        className="m3-spring flex shrink-0 items-center gap-2 rounded-full py-1 pr-3 pl-1.5 shadow-xs transition-transform hover:scale-[1.03] active:scale-95 cursor-pointer"
        style={{ backgroundColor: 'var(--md-surface-container-lowest)' }}
      >
        <span
          className="grid h-6 w-6 place-items-center rounded-lg text-xs font-extrabold transition-all"
          style={{
            backgroundColor: 'var(--md-primary)',
            color: 'var(--md-on-primary)',
          }}
        >
          {markLabel}
        </span>
        <span className="hidden text-[13px] font-bold tracking-tight sm:inline">
          {BRAND.appName}
        </span>
      </button>

      {/* Quick Save Pill (visible in editor views) */}
      {activeType !== 'home' && (
        <div
          className="flex shrink-0 items-center gap-0.5 rounded-full p-0.5"
          style={{ backgroundColor: 'var(--md-surface-container-high)' }}
        >
          <button
            onClick={() => void saveActiveDocument(false)}
            title="原地保存到本地磁盘 (Ctrl+S)"
            className="m3-spring grid h-7 w-7 place-items-center rounded-full transition-all hover:scale-105 active:scale-90 cursor-pointer"
            style={{ color: 'var(--md-on-surface-variant)' }}
          >
            <Save className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Multi-Document Expressive Pill Tabs */}
      <div className="no-scrollbar flex min-w-0 flex-1 items-center gap-1 overflow-x-auto px-0.5">
        {tabs.map((tab) => {
          const isActive = tab.id === activeTabId;
          const badge = BADGE_STYLE[tab.type];
          return (
            <div
              key={tab.id}
              onClick={() => switchTab(tab.id)}
              role="tab"
              aria-selected={isActive}
              className="m3-spring flex h-[34px] max-w-[200px] shrink-0 cursor-pointer items-center gap-1.5 px-2.5 text-[12.5px] transition-all active:scale-95"
              style={{
                backgroundColor: isActive ? 'var(--md-surface-container-lowest)' : 'transparent',
                color: isActive ? 'var(--md-on-surface)' : 'var(--md-on-surface-variant)',
                fontWeight: isActive ? 700 : 500,
                borderRadius: isActive ? '13px' : '9999px',
                boxShadow: isActive ? '0 1px 3px rgba(15,23,42,0.08)' : 'none',
              }}
            >
              <span
                className="grid h-[18px] w-[18px] shrink-0 place-items-center text-[9.5px] font-extrabold"
                style={{
                  backgroundColor: badge.bg,
                  color: badge.fg,
                  borderRadius: badge.round ? '9999px' : '6px',
                }}
              >
                {badge.label}
              </span>
              <span className="truncate">{tab.title}</span>
              {tab.dirty && (
                <span
                  className="h-1.5 w-1.5 shrink-0 rounded-full"
                  style={{ backgroundColor: 'var(--md-primary)' }}
                  title="有未保存到磁盘的更改"
                />
              )}
              {tab.closable && (
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    closeTab(tab.id);
                  }}
                  aria-label={`关闭 ${tab.title}`}
                  className="grid h-[18px] w-[18px] shrink-0 place-items-center rounded-full opacity-60 hover:opacity-100 cursor-pointer"
                >
                  <X className="h-3 w-3" />
                </button>
              )}
            </div>
          );
        })}

        <button
          onClick={() => createBlankDocument('word')}
          title="新建空白 Word 文档"
          className="m3-spring grid h-7 w-7 shrink-0 place-items-center rounded-full transition-transform hover:rotate-90 cursor-pointer"
          style={{ color: 'var(--md-on-surface-variant)' }}
        >
          <Plus className="h-4 w-4" />
        </button>
      </div>

      {/* Right Status & Theme Controls */}
      <div className="flex shrink-0 items-center gap-1.5">
        <button
          onClick={toggleAiDrawer}
          title="打开端侧离线 AI 助手（Chrome Built-in AI / Gemini Nano）"
          className="m3-spring flex h-7 cursor-pointer items-center gap-1.5 rounded-full px-2.5 text-[11.5px] font-semibold shadow-xs transition-all hover:scale-[1.03] active:scale-95"
          style={{
            backgroundColor: aiDrawerOpen
              ? 'var(--md-primary-container)'
              : 'var(--md-surface-container-lowest)',
            color: aiDrawerOpen
              ? 'var(--md-on-primary-container)'
              : 'var(--md-on-surface-variant)',
          }}
        >
          <Sparkles className="h-3.5 w-3.5" style={{ color: 'var(--md-primary)' }} />
          <span className="hidden sm:inline">端侧 AI</span>
        </button>

        <button
          onClick={() => openBackstage('offline')}
          title="查看纯本地离线引擎与缓存状态"
          className="m3-spring flex h-7 items-center gap-1.5 rounded-full px-2.5 text-[11.5px] font-semibold shadow-xs transition-transform hover:scale-[1.03] cursor-pointer"
          style={{
            backgroundColor: 'var(--md-surface-container-lowest)',
            color: 'var(--md-on-surface-variant)',
          }}
        >
          <span
            className="h-2 w-2 rounded-full"
            style={{
              backgroundColor:
                runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady ? '#149650' : '#D97706',
              boxShadow:
                runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady
                  ? '0 0 0 3px rgba(20,150,80,0.22)'
                  : '0 0 0 3px rgba(217,119,6,0.2)',
            }}
          />
          <span>纯本地离线</span>
          <span className="hidden md:inline">
            · {runtimeStatus.onlyofficeReady ? 'ONLYOFFICE 9.3' : '原型预览态'}
          </span>
        </button>

        <button
          onClick={toggleThemeMode}
          title={themeMode === 'dark' ? '切换明亮模式' : '切换深色模式'}
          className="m3-spring grid h-8 w-8 place-items-center rounded-full transition-transform hover:scale-105 active:scale-90 cursor-pointer"
          style={{
            backgroundColor: 'var(--md-surface-container-lowest)',
            color: 'var(--md-on-surface)',
          }}
        >
          {themeMode === 'dark' ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
        </button>
      </div>
    </header>
  );
}
