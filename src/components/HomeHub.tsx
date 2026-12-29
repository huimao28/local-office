import { useEffect, useState } from 'react';
import {
  ChevronDown,
  ChevronUp,
  Copy,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  LayoutGrid,
  List,
  MoreHorizontal,
  Pencil,
  Pin,
  PinOff,
  Plus,
  Presentation,
  RotateCcw,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { OFFICE_TEMPLATES } from '@/engine/templates';
import { loadHomeViewMode, saveHomeViewMode } from '@/services/storage';
import type { EditableDocType, RecentLocalFile } from '@/types/office';

type FilterType = 'all' | 'pinned' | EditableDocType;

function formatRelativeTime(timestamp: number): string {
  const diff = Date.now() - timestamp;
  if (diff < 60_000) return '刚刚';
  if (diff < 3_600_000) return `${Math.floor(diff / 60_000)} 分钟前`;
  if (diff < 86_400_000) return `${Math.floor(diff / 3_600_000)} 小时前`;
  const d = new Date(timestamp);
  return d.toLocaleDateString('zh-CN', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
}

function formatBytes(bytes: number): string {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

function getAppBadge(type: EditableDocType) {
  switch (type) {
    case 'word':
      return { label: 'W', bg: 'var(--brand-word-soft)', fg: 'var(--brand-word)', name: 'Word 文档' };
    case 'excel':
      return { label: 'X', bg: 'var(--brand-excel-soft)', fg: 'var(--brand-excel)', name: 'Excel 表格' };
    case 'ppt':
      return { label: 'P', bg: 'var(--brand-ppt-soft)', fg: 'var(--brand-ppt)', name: 'PowerPoint' };
    case 'pdf':
      return { label: 'PDF', bg: 'var(--brand-pdf-soft)', fg: 'var(--brand-pdf)', name: 'PDF 文档' };
  }
}

export function HomeHub() {
  const {
    tabs,
    recentFiles,
    opfsDrafts,
    createBlankDocument,
    createFromTemplate,
    openLocalFileViaPicker,
    openRecentFile,
    renameDocument,
    togglePinDocument,
    duplicateDocument,
    deleteRecentDocument,
    recoverOpfsDraft,
    discardOpfsDraft,
  } = useWorkspaceStore();

  const [query, setQuery] = useState('');
  const [filter, setFilter] = useState<FilterType>('all');
  const [viewMode, setViewMode] = useState<'list' | 'grid'>(() => loadHomeViewMode());
  const [templatesExpanded, setTemplatesExpanded] = useState(true);
  const [openMenuId, setOpenMenuId] = useState<string | null>(null);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState('');
  const [fabOpen, setFabOpen] = useState(false);

  useEffect(() => {
    const closeMenus = () => setOpenMenuId(null);
    window.addEventListener('click', closeMenus);
    return () => window.removeEventListener('click', closeMenus);
  }, []);

  const setAndSaveViewMode = (mode: 'list' | 'grid') => {
    setViewMode(mode);
    saveHomeViewMode(mode);
  };

  const openTabMap = new Map(tabs.map((t) => [t.id, t]));

  const filteredDocs = recentFiles.filter((item) => {
    if (filter === 'pinned' && !item.pinned) return false;
    if (filter !== 'all' && filter !== 'pinned' && item.type !== filter) return false;
    if (query.trim() && !item.name.toLowerCase().includes(query.trim().toLowerCase())) {
      return false;
    }
    return true;
  });

  const startRename = (doc: RecentLocalFile) => {
    setOpenMenuId(null);
    setRenamingId(doc.id);
    setRenameDraft(doc.name);
  };

  const commitRename = async () => {
    if (!renamingId) return;
    const id = renamingId;
    const val = renameDraft.trim();
    setRenamingId(null);
    if (val) {
      await renameDocument(id, val);
    }
  };

  return (
    <section
      className="relative flex-1 px-4 pt-6 pb-24 sm:px-8"
      style={{ backgroundColor: 'var(--md-surface)' }}
    >
      <div className="mx-auto flex max-w-[1160px] flex-col gap-7">
        {/* Top Action Bar */}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <h1 className="text-xl font-extrabold tracking-tight sm:text-2xl">工作台</h1>
            {recentFiles.length > 0 && (
              <span
                className="rounded-full px-2.5 py-0.5 text-xs font-semibold"
                style={{
                  backgroundColor: 'var(--md-surface-container)',
                  color: 'var(--md-on-surface-variant)',
                }}
              >
                {recentFiles.length} 份文档
              </span>
            )}
          </div>

          <div className="flex w-full flex-wrap items-center gap-2.5 sm:w-auto">
            {/* Search Pill */}
            <div
              className="flex h-10 min-w-[200px] flex-1 items-center gap-2 rounded-full border px-3.5 sm:w-[260px] sm:flex-none"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 75%, transparent)',
              }}
            >
              <Search className="h-4 w-4 shrink-0 opacity-55" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="搜索文档..."
                className="w-full bg-transparent text-[13px] outline-none"
              />
            </div>

            <button
              onClick={() => void openLocalFileViaPicker()}
              className="m3-spring inline-flex h-10 cursor-pointer items-center gap-2 rounded-full px-4 text-[13px] font-bold transition-transform hover:brightness-105 active:scale-95"
              style={{
                backgroundColor: 'var(--md-primary)',
                color: 'var(--md-on-primary)',
              }}
            >
              <FolderOpen className="h-4 w-4" />
              打开本地文件
            </button>
          </div>
        </div>

        {/* OPFS Unsaved Draft Crash-Recovery Strip (only when unrecovered drafts exist) */}
        {opfsDrafts.length > 0 && (
          <div
            className="flex flex-col gap-2.5 rounded-[20px] border p-4"
            style={{
              backgroundColor:
                'color-mix(in srgb, var(--md-primary-container) 30%, var(--md-surface-container-lowest))',
              borderColor: 'color-mix(in srgb, var(--md-primary) 28%, var(--md-outline-variant))',
            }}
          >
            <div className="flex items-center gap-2">
              <RotateCcw className="h-4 w-4" style={{ color: 'var(--md-primary)' }} />
              <strong className="text-[13px] font-bold">
                恢复未保存草稿（{opfsDrafts.length}）
              </strong>
            </div>
            <div className="flex flex-col gap-2">
              {opfsDrafts.map((draft) => (
                <div
                  key={draft.draftKey}
                  className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border px-3.5 py-2"
                  style={{
                    backgroundColor: 'var(--md-surface-container-lowest)',
                    borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                  }}
                >
                  <div className="min-w-0">
                    <div className="truncate text-[13px] font-semibold">{draft.title}</div>
                    <div className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                      {formatBytes(draft.size)} · {formatRelativeTime(draft.updatedAt)}
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => void recoverOpfsDraft(draft)}
                      className="m3-spring inline-flex cursor-pointer items-center gap-1.5 rounded-full px-3 py-1 text-xs font-bold"
                      style={{
                        backgroundColor: 'var(--md-primary)',
                        color: 'var(--md-on-primary)',
                      }}
                    >
                      <RotateCcw className="h-3.5 w-3.5" />
                      恢复
                    </button>
                    <button
                      onClick={() => void discardOpfsDraft(draft.draftKey)}
                      className="m3-spring inline-flex cursor-pointer items-center gap-1 rounded-full border px-2.5 py-1 text-xs font-medium hover:opacity-80"
                      style={{
                        borderColor: 'var(--md-outline-variant)',
                        color: 'var(--md-on-surface-variant)',
                      }}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      清除
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Create New Strip */}
        <div>
          <h2
            className="mb-2.5 text-xs font-bold tracking-wider uppercase"
            style={{ color: 'var(--md-on-surface-variant)' }}
          >
            新建
          </h2>
          <div className="grid grid-cols-2 gap-3 lg:grid-cols-4">
            <button
              onClick={() => void createBlankDocument('word')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[20px] border p-3.5 text-left transition-all hover:-translate-y-0.5 hover:shadow-sm active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-squircle grid h-10 w-10 shrink-0 place-items-center text-base font-extrabold"
                style={{ backgroundColor: 'var(--brand-word-soft)', color: 'var(--brand-word)' }}
              >
                W
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-[13.5px] font-bold">空白文档</strong>
                <span className="block truncate text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                  Word · .docx
                </span>
              </div>
            </button>

            <button
              onClick={() => void createBlankDocument('excel')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[20px] border p-3.5 text-left transition-all hover:-translate-y-0.5 hover:shadow-sm active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-pill-tile grid h-10 w-10 shrink-0 place-items-center text-base font-extrabold"
                style={{ backgroundColor: 'var(--brand-excel-soft)', color: 'var(--brand-excel)' }}
              >
                X
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-[13.5px] font-bold">空白工作簿</strong>
                <span className="block truncate text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                  Excel · .xlsx
                </span>
              </div>
            </button>

            <button
              onClick={() => void createBlankDocument('ppt')}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[20px] border p-3.5 text-left transition-all hover:-translate-y-0.5 hover:shadow-sm active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="shape-arch grid h-10 w-10 shrink-0 place-items-center text-base font-extrabold"
                style={{ backgroundColor: 'var(--brand-ppt-soft)', color: 'var(--brand-ppt)' }}
              >
                P
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-[13.5px] font-bold">空白演示文稿</strong>
                <span className="block truncate text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                  PowerPoint · .pptx
                </span>
              </div>
            </button>

            <button
              onClick={() => void openLocalFileViaPicker({ pdfOnly: true })}
              className="m3-spring flex cursor-pointer items-center gap-3 rounded-[20px] border p-3.5 text-left transition-all hover:-translate-y-0.5 hover:shadow-sm active:scale-[0.98]"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div
                className="grid h-10 w-10 shrink-0 place-items-center rounded-xl text-xs font-extrabold"
                style={{ backgroundColor: 'var(--brand-pdf-soft)', color: 'var(--brand-pdf)' }}
              >
                PDF
              </div>
              <div className="min-w-0">
                <strong className="block truncate text-[13.5px] font-bold">打开 PDF</strong>
                <span className="block truncate text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                  阅读、批注与表单
                </span>
              </div>
            </button>
          </div>
        </div>

        {/* Collapsible Template Strip */}
        <div>
          <div className="mb-2.5 flex items-center justify-between">
            <h2
              className="text-xs font-bold tracking-wider uppercase"
              style={{ color: 'var(--md-on-surface-variant)' }}
            >
              常用模板
            </h2>
            <button
              onClick={() => setTemplatesExpanded((v) => !v)}
              className="inline-flex cursor-pointer items-center gap-1 rounded-full px-2.5 py-1 text-xs font-semibold hover:opacity-80"
              style={{ color: 'var(--md-on-surface-variant)' }}
            >
              {templatesExpanded ? '收起' : '展开全部'}
              {templatesExpanded ? (
                <ChevronUp className="h-3.5 w-3.5" />
              ) : (
                <ChevronDown className="h-3.5 w-3.5" />
              )}
            </button>
          </div>

          {templatesExpanded && (
            <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-3 lg:grid-cols-6">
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
                    onClick={() => void createFromTemplate(tpl.id)}
                    title={tpl.description}
                    className="m3-spring flex cursor-pointer flex-col gap-2 rounded-[18px] border p-3 text-left transition-all hover:-translate-y-0.5 hover:shadow-sm active:scale-[0.98]"
                    style={{
                      backgroundColor: 'var(--md-surface-container-lowest)',
                      borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                    }}
                  >
                    <div className="flex items-center justify-between">
                      <div
                        className="grid h-8 w-8 place-items-center rounded-xl"
                        style={{ backgroundColor: palette.bg, color: palette.fg }}
                      >
                        <Icon className="h-4 w-4" />
                      </div>
                      <span
                        className="rounded-full px-2 py-0.5 text-[10px] font-bold"
                        style={{ backgroundColor: palette.bg, color: palette.fg }}
                      >
                        .{tpl.extension}
                      </span>
                    </div>
                    <strong className="truncate text-[13px] font-bold">{tpl.title}</strong>
                  </button>
                );
              })}
            </div>
          )}
        </div>

        {/* Real Persistent Document Library */}
        <div>
          <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
            <h2
              className="text-xs font-bold tracking-wider uppercase"
              style={{ color: 'var(--md-on-surface-variant)' }}
            >
              最近文档
            </h2>

            <div className="flex flex-wrap items-center gap-2">
              <div
                className="inline-flex items-center gap-0.5 rounded-full p-1"
                style={{ backgroundColor: 'var(--md-surface-container)' }}
              >
                {(
                  [
                    ['all', '全部'],
                    ['pinned', '已置顶'],
                    ['word', 'Word'],
                    ['excel', 'Excel'],
                    ['ppt', 'PPT'],
                    ['pdf', 'PDF'],
                  ] as const
                ).map(([key, label]) => (
                  <button
                    key={key}
                    onClick={() => setFilter(key)}
                    className="m3-spring h-7 cursor-pointer px-2.5 text-xs font-semibold transition-all"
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

              <div
                className="inline-flex items-center gap-0.5 rounded-full p-1"
                style={{ backgroundColor: 'var(--md-surface-container)' }}
              >
                <button
                  onClick={() => setAndSaveViewMode('list')}
                  title="列表视图"
                  className="grid h-7 w-7 cursor-pointer place-items-center rounded-full"
                  style={{
                    backgroundColor:
                      viewMode === 'list' ? 'var(--md-surface-container-lowest)' : 'transparent',
                    color:
                      viewMode === 'list' ? 'var(--md-primary)' : 'var(--md-on-surface-variant)',
                  }}
                >
                  <List className="h-3.5 w-3.5" />
                </button>
                <button
                  onClick={() => setAndSaveViewMode('grid')}
                  title="网格视图"
                  className="grid h-7 w-7 cursor-pointer place-items-center rounded-full"
                  style={{
                    backgroundColor:
                      viewMode === 'grid' ? 'var(--md-surface-container-lowest)' : 'transparent',
                    color:
                      viewMode === 'grid' ? 'var(--md-primary)' : 'var(--md-on-surface-variant)',
                  }}
                >
                  <LayoutGrid className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          </div>

          {filteredDocs.length === 0 ? (
            <div
              className="flex flex-col items-center justify-center gap-3 rounded-[24px] border border-dashed px-6 py-14 text-center"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
              }}
            >
              <div
                className="grid h-12 w-12 place-items-center rounded-2xl"
                style={{
                  backgroundColor: 'var(--md-surface-container)',
                  color: 'var(--md-on-surface-variant)',
                }}
              >
                <Upload className="h-5 w-5" />
              </div>
              <div>
                <p className="text-sm font-bold">
                  {recentFiles.length === 0 ? '还没有文档' : '没有匹配的文档'}
                </p>
                <p className="mt-1 text-xs" style={{ color: 'var(--md-on-surface-variant)' }}>
                  {recentFiles.length === 0
                    ? '点击上方新建文档，或直接将 .docx / .xlsx / .pptx / .pdf 文件拖入此窗口'
                    : '尝试调整筛选条件或清空搜索关键词'}
                </p>
              </div>
              {recentFiles.length === 0 && (
                <button
                  onClick={() => void openLocalFileViaPicker()}
                  className="m3-spring mt-1 inline-flex h-9 cursor-pointer items-center gap-2 rounded-full px-4 text-xs font-bold"
                  style={{
                    backgroundColor: 'var(--md-primary-container)',
                    color: 'var(--md-on-primary-container)',
                  }}
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  浏览本机文件
                </button>
              )}
            </div>
          ) : viewMode === 'list' ? (
            <div
              className="overflow-visible rounded-[20px] border"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
              }}
            >
              {/* Table Header */}
              <div
                className="hidden grid-cols-[minmax(0,1fr)_120px_130px_48px] items-center gap-3 border-b px-4 py-2.5 text-[11.5px] font-semibold sm:grid"
                style={{
                  borderColor: 'color-mix(in srgb, var(--md-outline-variant) 45%, transparent)',
                  color: 'var(--md-on-surface-variant)',
                }}
              >
                <span>名称</span>
                <span>大小</span>
                <span>最近修改</span>
                <span />
              </div>

              {filteredDocs.map((doc, idx) => {
                const badge = getAppBadge(doc.type);
                const openTab = openTabMap.get(doc.id);
                const isDirty = Boolean(openTab?.dirty || doc.unsaved);
                const isMenuOpen = openMenuId === doc.id;
                const isRenaming = renamingId === doc.id;

                return (
                  <div
                    key={doc.id}
                    onClick={() => !isRenaming && void openRecentFile(doc)}
                    className="group relative flex cursor-pointer items-center justify-between gap-3 px-4 py-3 transition-colors sm:grid sm:grid-cols-[minmax(0,1fr)_120px_130px_48px]"
                    style={{
                      borderTop:
                        idx > 0
                          ? '1px solid color-mix(in srgb, var(--md-outline-variant) 38%, transparent)'
                          : 'none',
                    }}
                  >
                    <div className="flex min-w-0 items-center gap-3">
                      <span
                        className="grid h-8 w-8 shrink-0 place-items-center rounded-xl text-[11px] font-extrabold"
                        style={{ backgroundColor: badge.bg, color: badge.fg }}
                      >
                        {badge.label}
                      </span>
                      <div className="min-w-0 flex-1">
                        {isRenaming ? (
                          <input
                            autoFocus
                            value={renameDraft}
                            onClick={(e) => e.stopPropagation()}
                            onChange={(e) => setRenameDraft(e.target.value)}
                            onBlur={() => void commitRename()}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') void commitRename();
                              if (e.key === 'Escape') setRenamingId(null);
                            }}
                            className="h-7 w-full max-w-[300px] rounded-lg border px-2 text-[13px] font-semibold outline-none"
                            style={{
                              backgroundColor: 'var(--md-surface)',
                              borderColor: 'var(--md-primary)',
                            }}
                          />
                        ) : (
                          <div className="flex items-center gap-1.5">
                            {doc.pinned && (
                              <Pin
                                className="h-3 w-3 shrink-0"
                                style={{ color: 'var(--md-primary)' }}
                              />
                            )}
                            <span className="truncate text-[13.5px] font-semibold">{doc.name}</span>
                            {isDirty && (
                              <span
                                className="h-1.5 w-1.5 shrink-0 rounded-full"
                                style={{ backgroundColor: 'var(--md-primary)' }}
                                title="有未导出更改"
                              />
                            )}
                            {openTab && (
                              <span
                                className="hidden rounded-full px-2 py-0.5 text-[10px] font-bold md:inline"
                                style={{
                                  backgroundColor: 'var(--md-primary-container)',
                                  color: 'var(--md-on-primary-container)',
                                }}
                              >
                                已打开
                              </span>
                            )}
                          </div>
                        )}
                        <div
                          className="mt-0.5 text-[11.5px] sm:hidden"
                          style={{ color: 'var(--md-on-surface-variant)' }}
                        >
                          {formatBytes(doc.size)} · {formatRelativeTime(doc.updatedAt ?? doc.lastOpened)}
                        </div>
                      </div>
                    </div>

                    <span
                      className="hidden text-xs sm:inline"
                      style={{ color: 'var(--md-on-surface-variant)' }}
                    >
                      {formatBytes(doc.size)}
                    </span>

                    <span
                      className="hidden text-xs sm:inline"
                      style={{ color: 'var(--md-on-surface-variant)' }}
                    >
                      {formatRelativeTime(doc.updatedAt ?? doc.lastOpened)}
                    </span>

                    <div className="relative flex justify-end">
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          setOpenMenuId(isMenuOpen ? null : doc.id);
                        }}
                        aria-label="更多操作"
                        className="grid h-8 w-8 cursor-pointer place-items-center rounded-full opacity-70 hover:opacity-100"
                        style={{ backgroundColor: isMenuOpen ? 'var(--md-surface-container)' : 'transparent' }}
                      >
                        <MoreHorizontal className="h-4 w-4" />
                      </button>

                      {isMenuOpen && (
                        <DocumentActionMenu
                          doc={doc}
                          onPin={() => {
                            setOpenMenuId(null);
                            void togglePinDocument(doc.id);
                          }}
                          onRename={() => startRename(doc)}
                          onDuplicate={() => {
                            setOpenMenuId(null);
                            void duplicateDocument(doc.id);
                          }}
                          onDelete={() => {
                            setOpenMenuId(null);
                            void deleteRecentDocument(doc.id);
                          }}
                        />
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          ) : (
            <div className="grid grid-cols-1 gap-3.5 sm:grid-cols-2 lg:grid-cols-3">
              {filteredDocs.map((doc) => {
                const badge = getAppBadge(doc.type);
                const openTab = openTabMap.get(doc.id);
                const isDirty = Boolean(openTab?.dirty || doc.unsaved);
                const isMenuOpen = openMenuId === doc.id;
                const isRenaming = renamingId === doc.id;

                return (
                  <div
                    key={doc.id}
                    onClick={() => !isRenaming && void openRecentFile(doc)}
                    className="m3-spring relative flex cursor-pointer flex-col rounded-[20px] border transition-all hover:-translate-y-0.5 hover:shadow-md"
                    style={{
                      backgroundColor: 'var(--md-surface-container-lowest)',
                      borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
                    }}
                  >
                    <div
                      className="relative flex h-28 items-start justify-center overflow-hidden rounded-t-[20px] p-3.5"
                      style={{ backgroundColor: 'var(--md-surface-container-low)' }}
                    >
                      {doc.type === 'word' && (
                        <div
                          className="flex h-24 w-4/5 flex-col gap-1.5 rounded-t-lg p-3 shadow-xs"
                          style={{ backgroundColor: 'var(--paper-bg)' }}
                        >
                          <div className="h-2 w-2/3 rounded-full" style={{ backgroundColor: 'var(--brand-word)' }} />
                          <div className="h-1.5 w-11/12 rounded-full opacity-25" style={{ backgroundColor: 'var(--md-outline)' }} />
                          <div className="h-1.5 w-5/6 rounded-full opacity-25" style={{ backgroundColor: 'var(--md-outline)' }} />
                        </div>
                      )}
                      {doc.type === 'excel' && (
                        <div
                          className="grid h-20 w-11/12 grid-cols-4 grid-rows-3 overflow-hidden rounded-lg border shadow-xs"
                          style={{
                            backgroundColor: 'var(--paper-bg)',
                            borderColor: 'var(--md-outline-variant)',
                          }}
                        >
                          {Array.from({ length: 12 }).map((_, i) => (
                            <div
                              key={i}
                              className="border-r border-b"
                              style={{
                                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 45%, transparent)',
                                backgroundColor: i < 4 ? 'var(--brand-excel-soft)' : 'transparent',
                              }}
                            />
                          ))}
                        </div>
                      )}
                      {(doc.type === 'ppt' || doc.type === 'pdf') && (
                        <div
                          className="flex aspect-video w-10/12 flex-col justify-end rounded-xl p-2.5 text-white shadow-sm"
                          style={{
                            background:
                              doc.type === 'pdf'
                                ? 'linear-gradient(135deg,#471211,#B3261E)'
                                : 'linear-gradient(135deg,#2C1612 0%,#7A2814 60%,#C43E1C 100%)',
                          }}
                        >
                          <strong className="truncate text-[11.5px]">{doc.name}</strong>
                        </div>
                      )}
                      {doc.pinned && (
                        <span
                          className="absolute top-2.5 left-2.5 grid h-6 w-6 place-items-center rounded-full"
                          style={{
                            backgroundColor: 'var(--md-primary-container)',
                            color: 'var(--md-on-primary-container)',
                          }}
                        >
                          <Pin className="h-3 w-3" />
                        </span>
                      )}
                      {isDirty && (
                        <span className="absolute top-2.5 right-2.5 rounded-full bg-amber-100 px-2 py-0.5 text-[10px] font-bold text-amber-900">
                          未保存
                        </span>
                      )}
                    </div>

                    <div className="flex items-center justify-between gap-2 px-3.5 py-3">
                      <div className="flex min-w-0 items-center gap-2.5">
                        <span
                          className="grid h-7 w-7 shrink-0 place-items-center rounded-lg text-[10px] font-extrabold"
                          style={{ backgroundColor: badge.bg, color: badge.fg }}
                        >
                          {badge.label}
                        </span>
                        <div className="min-w-0">
                          {isRenaming ? (
                            <input
                              autoFocus
                              value={renameDraft}
                              onClick={(e) => e.stopPropagation()}
                              onChange={(e) => setRenameDraft(e.target.value)}
                              onBlur={() => void commitRename()}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') void commitRename();
                                if (e.key === 'Escape') setRenamingId(null);
                              }}
                              className="h-7 w-full rounded-lg border px-2 text-xs font-semibold outline-none"
                              style={{
                                backgroundColor: 'var(--md-surface)',
                                borderColor: 'var(--md-primary)',
                              }}
                            />
                          ) : (
                            <strong className="block truncate text-[13px] font-bold">{doc.name}</strong>
                          )}
                          <span className="text-[11px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                            {formatBytes(doc.size)} · {formatRelativeTime(doc.updatedAt ?? doc.lastOpened)}
                          </span>
                        </div>
                      </div>

                      <div className="relative">
                        <button
                          onClick={(e) => {
                            e.stopPropagation();
                            setOpenMenuId(isMenuOpen ? null : doc.id);
                          }}
                          aria-label="更多操作"
                          className="grid h-7 w-7 cursor-pointer place-items-center rounded-full opacity-70 hover:opacity-100"
                        >
                          <MoreHorizontal className="h-4 w-4" />
                        </button>
                        {isMenuOpen && (
                          <DocumentActionMenu
                            doc={doc}
                            onPin={() => {
                              setOpenMenuId(null);
                              void togglePinDocument(doc.id);
                            }}
                            onRename={() => startRename(doc)}
                            onDuplicate={() => {
                              setOpenMenuId(null);
                              void duplicateDocument(doc.id);
                            }}
                            onDelete={() => {
                              setOpenMenuId(null);
                              void deleteRecentDocument(doc.id);
                            }}
                          />
                        )}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Optional MIIT ICP Filing Footer */}
        {import.meta.env.VITE_ICP_RECORD && (
          <footer
            className="mt-4 border-t pt-4 text-center text-xs"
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

      {/* M3 Expressive Quick-Create FAB */}
      <div className="fixed right-5 bottom-5 z-40 flex flex-col items-end gap-2">
        {fabOpen && (
          <div className="flex flex-col items-end gap-1.5">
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
                  void createBlankDocument(type);
                }}
                className="m3-spring flex h-9 cursor-pointer items-center gap-2 rounded-full border px-3 text-xs font-semibold shadow-md transition-transform hover:-translate-x-0.5"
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
          className="m3-spring flex h-12 cursor-pointer items-center gap-2 px-4 text-[13px] font-bold shadow-lg transition-all hover:scale-105 active:scale-95"
          style={{
            borderRadius: fabOpen ? '9999px' : '16px',
            backgroundColor: fabOpen ? 'var(--md-primary)' : 'var(--md-primary-container)',
            color: fabOpen ? 'var(--md-on-primary)' : 'var(--md-on-primary-container)',
          }}
        >
          <Plus className={`h-4.5 w-4.5 transition-transform ${fabOpen ? 'rotate-45' : ''}`} />
          <span>新建</span>
        </button>
      </div>
    </section>
  );
}

function DocumentActionMenu({
  doc,
  onPin,
  onRename,
  onDuplicate,
  onDelete,
}: {
  doc: RecentLocalFile;
  onPin: () => void;
  onRename: () => void;
  onDuplicate: () => void;
  onDelete: () => void;
}) {
  return (
    <div
      onClick={(e) => e.stopPropagation()}
      className="absolute top-9 right-0 z-50 flex w-40 flex-col gap-0.5 rounded-2xl border p-1.5 shadow-xl"
      style={{
        backgroundColor: 'var(--md-surface-container-lowest)',
        borderColor: 'var(--md-outline-variant)',
      }}
    >
      <button
        onClick={onPin}
        className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-medium hover:opacity-80"
        style={{ backgroundColor: 'transparent' }}
      >
        {doc.pinned ? <PinOff className="h-3.5 w-3.5" /> : <Pin className="h-3.5 w-3.5" />}
        {doc.pinned ? '取消置顶' : '置顶文档'}
      </button>
      <button
        onClick={onRename}
        className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-medium hover:opacity-80"
      >
        <Pencil className="h-3.5 w-3.5" />
        重命名
      </button>
      <button
        onClick={onDuplicate}
        className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-medium hover:opacity-80"
      >
        <Copy className="h-3.5 w-3.5" />
        创建副本
      </button>
      <div
        className="my-0.5 h-px"
        style={{ backgroundColor: 'color-mix(in srgb, var(--md-outline-variant) 50%, transparent)' }}
      />
      <button
        onClick={onDelete}
        className="flex cursor-pointer items-center gap-2 rounded-xl px-2.5 py-2 text-left text-xs font-medium text-red-600 hover:opacity-80"
      >
        <Trash2 className="h-3.5 w-3.5" />
        移出列表
      </button>
    </div>
  );
}
