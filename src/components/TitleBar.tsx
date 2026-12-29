import { useEffect, useState } from 'react';
import {
  FileDown,
  FolderOpen,
  Keyboard,
  Moon,
  Plus,
  Save,
  Settings,
  Sparkles,
  Sun,
  X,
} from 'lucide-react';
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
    openLocalFileViaPicker,
    renameDocument,
    saveActiveDocument,
    exportActiveDocumentAsPdf,
    toggleThemeMode,
    openBackstage,
    toggleAiDrawer,
    toggleShortcutsModal,
  } = useWorkspaceStore();

  const [newMenuOpen, setNewMenuOpen] = useState(false);
  const [renamingTabId, setRenamingTabId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');

  useEffect(() => {
    const close = () => setNewMenuOpen(false);
    window.addEventListener('click', close);
    return () => window.removeEventListener('click', close);
  }, []);

  const activeTab = tabs.find((t) => t.id === activeTabId);
  const activeType: DocAppType = activeTab?.type ?? 'home';
  const isEditorView = activeType !== 'home';
  const engineReady = runtimeStatus.onlyofficeReady && runtimeStatus.x2tReady;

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

  const commitInlineRename = async () => {
    if (!renamingTabId) return;
    const id = renamingTabId;
    const val = renameDraft.trim();
    setRenamingTabId(null);
    if (val) {
      await renameDocument(id, val);
    }
  };

  return (
    <header
      className={`no-print sticky top-0 z-40 flex h-[48px] items-center gap-2 px-3 select-none ${
        isEditorView ? '' : 'border-b'
      }`}
      style={{
        backgroundColor: 'var(--md-surface-container)',
        borderColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
      }}
    >
      {/* Brand Home Pill */}
      <button
        onClick={() => switchTab('home')}
        title={`返回 ${BRAND.appName} 工作台`}
        className="m3-spring flex h-8 shrink-0 cursor-pointer items-center gap-2 rounded-full pr-3 pl-1.5 transition-transform hover:brightness-105 active:scale-95"
        style={{ backgroundColor: 'var(--md-surface-container-lowest)' }}
      >
        <span
          className="grid h-5.5 w-5.5 place-items-center rounded-lg text-[11px] font-extrabold transition-all"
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

      {/* Editor Quick Actions Pill (Save + Export PDF) */}
      {isEditorView && (
        <div
          className="flex shrink-0 items-center gap-0.5 rounded-full p-0.5"
          style={{ backgroundColor: 'var(--md-surface-container-high)' }}
        >
          <button
            onClick={() => void saveActiveDocument(false)}
            title="保存到本地 (Ctrl+S)"
            className="m3-spring grid h-7 w-7 cursor-pointer place-items-center rounded-full transition-all hover:scale-105 active:scale-90"
            style={{ color: 'var(--md-on-surface-variant)' }}
          >
            <Save className="h-3.5 w-3.5" />
          </button>
          {activeType !== 'pdf' && (
            <button
              onClick={exportActiveDocumentAsPdf}
              title="导出为 PDF"
              className="m3-spring grid h-7 w-7 cursor-pointer place-items-center rounded-full transition-all hover:scale-105 active:scale-90"
              style={{ color: 'var(--md-on-surface-variant)' }}
            >
              <FileDown className="h-3.5 w-3.5" />
            </button>
          )}
        </div>
      )}

      {/* Multi-Document Expressive Pill Tabs */}
      <div className="no-scrollbar flex min-w-0 flex-1 items-center gap-1 overflow-x-auto px-0.5">
        {tabs.map((tab) => {
          const isActive = tab.id === activeTabId;
          const badge = BADGE_STYLE[tab.type];
          const isRenaming = renamingTabId === tab.id;
          return (
            <div
              key={tab.id}
              onClick={() => switchTab(tab.id)}
              onDoubleClick={() => {
                if (tab.type !== 'home') {
                  setRenamingTabId(tab.id);
                  setRenameDraft(tab.title);
                }
              }}
              role="tab"
              aria-selected={isActive}
              title={tab.type !== 'home' ? `${tab.title}（双击可重命名）` : '返回工作台'}
              className="m3-spring flex h-[32px] max-w-[220px] shrink-0 cursor-pointer items-center gap-1.5 px-2.5 text-[12.5px] transition-all"
              style={{
                backgroundColor: isActive ? 'var(--md-surface-container-lowest)' : 'transparent',
                color: isActive ? 'var(--md-on-surface)' : 'var(--md-on-surface-variant)',
                fontWeight: isActive ? 700 : 500,
                borderRadius: isActive ? '12px' : '9999px',
                boxShadow: isActive ? '0 1px 2px rgba(15,23,42,0.08)' : 'none',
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

              {isRenaming ? (
                <input
                  autoFocus
                  value={renameDraft}
                  onClick={(e) => e.stopPropagation()}
                  onChange={(e) => setRenameDraft(e.target.value)}
                  onBlur={() => void commitInlineRename()}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') void commitInlineRename();
                    if (e.key === 'Escape') setRenamingTabId(null);
                  }}
                  className="h-5 w-32 rounded border px-1 text-xs font-semibold outline-none"
                  style={{
                    backgroundColor: 'var(--md-surface)',
                    borderColor: 'var(--md-primary)',
                  }}
                />
              ) : (
                <span className="truncate">{tab.title}</span>
              )}

              {tab.dirty && (
                <span
                  className="h-1.5 w-1.5 shrink-0 rounded-full"
                  style={{ backgroundColor: 'var(--md-primary)' }}
                  title="有未保存更改"
                />
              )}

              {tab.closable && (
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    closeTab(tab.id);
                  }}
                  aria-label={`关闭 ${tab.title}`}
                  className="grid h-[18px] w-[18px] shrink-0 cursor-pointer place-items-center rounded-full opacity-55 hover:opacity-100"
                >
                  <X className="h-3 w-3" />
                </button>
              )}
            </div>
          );
        })}

        {/* New Document Menu Trigger */}
        <div className="relative shrink-0">
          <button
            onClick={(e) => {
              e.stopPropagation();
              setNewMenuOpen((v) => !v);
            }}
            title="新建或打开文档"
            className="m3-spring grid h-7 w-7 cursor-pointer place-items-center rounded-full transition-transform hover:scale-105"
            style={{ color: 'var(--md-on-surface-variant)' }}
          >
            <Plus className={`h-4 w-4 transition-transform ${newMenuOpen ? 'rotate-45' : ''}`} />
          </button>

          {newMenuOpen && (
            <div
              onClick={(e) => e.stopPropagation()}
              className="fixed top-[50px] z-50 flex w-44 flex-col gap-0.5 rounded-2xl border p-1.5 shadow-xl"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
              }}
            >
              {(
                [
                  ['word', 'W', 'var(--brand-word-soft)', 'var(--brand-word)', '新建 Word 文档'],
                  ['excel', 'X', 'var(--brand-excel-soft)', 'var(--brand-excel)', '新建 Excel 工作簿'],
                  ['ppt', 'P', 'var(--brand-ppt-soft)', 'var(--brand-ppt)', '新建 PowerPoint'],
                ] as const
              ).map(([type, badge, bg, fg, label]) => (
                <button
                  key={type}
                  onClick={() => {
                    setNewMenuOpen(false);
                    void createBlankDocument(type);
                  }}
                  className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-semibold hover:opacity-80"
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
              <div
                className="my-0.5 h-px"
                style={{
                  backgroundColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)',
                }}
              />
              <button
                onClick={() => {
                  setNewMenuOpen(false);
                  void openLocalFileViaPicker();
                }}
                className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-semibold hover:opacity-80"
              >
                <FolderOpen className="h-4 w-4 opacity-75" />
                打开本地文件...
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Right Utility Controls (Clean, Zero Developer Badges) */}
      <div className="flex shrink-0 items-center gap-1.5">
        <button
          onClick={toggleAiDrawer}
          title="AI 写作与公式助手"
          className="m3-spring flex h-8 cursor-pointer items-center gap-1.5 rounded-full px-3 text-xs font-semibold transition-all hover:brightness-105 active:scale-95"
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
          <span className="hidden sm:inline">AI 助手</span>
        </button>

        <button
          onClick={toggleShortcutsModal}
          title="快捷键速查 (Ctrl+/)"
          className="m3-spring hidden h-8 w-8 cursor-pointer place-items-center rounded-full transition-transform hover:scale-105 active:scale-90 sm:grid"
          style={{
            backgroundColor: 'var(--md-surface-container-lowest)',
            color: 'var(--md-on-surface-variant)',
          }}
        >
          <Keyboard className="h-4 w-4" />
        </button>

        <button
          onClick={toggleThemeMode}
          title={themeMode === 'dark' ? '切换浅色外观' : '切换深色外观'}
          className="m3-spring grid h-8 w-8 cursor-pointer place-items-center rounded-full transition-transform hover:scale-105 active:scale-90"
          style={{
            backgroundColor: 'var(--md-surface-container-lowest)',
            color: 'var(--md-on-surface)',
          }}
        >
          {themeMode === 'dark' ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
        </button>

        <button
          onClick={() => openBackstage(isEditorView ? 'info' : 'offline')}
          title={engineReady ? '设置与离线存储（离线引擎已就绪）' : '设置与离线存储'}
          className="m3-spring relative grid h-8 w-8 cursor-pointer place-items-center rounded-full transition-transform hover:scale-105 active:scale-90"
          style={{
            backgroundColor: 'var(--md-surface-container-lowest)',
            color: 'var(--md-on-surface-variant)',
          }}
        >
          <Settings className="h-4 w-4" />
          <span
            className="absolute right-1.5 bottom-1.5 h-2 w-2 rounded-full ring-2"
            style={{
              backgroundColor: engineReady ? '#149650' : '#D97706',
              ['--tw-ring-color' as string]: 'var(--md-surface-container-lowest)',
            }}
          />
        </button>
      </div>
    </header>
  );
}
