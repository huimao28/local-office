import { create } from 'zustand';
import type {
  DocAppType,
  EditableDocType,
  LocalFontSummary,
  OpenDocumentTab,
  RecentLocalFile,
  RuntimeAssetsStatus,
} from '@/types/office';
import { applyMaterial3ExpressiveTheme, type ThemeMode } from '@/theme/m3Theme';
import {
  detectDocType,
  pickLocalOfficeFile,
  readFromFileHandle,
  saveLocalOfficeFile,
  type PickedLocalFile,
} from '@/services/fileSystem';
import {
  listOpfsDrafts,
  listRecentFiles,
  readDraftFromOpfs,
  removeDraftFromOpfs,
  saveDraftToOpfs,
  upsertRecentFile,
  type OpfsDraftMeta,
} from '@/services/storage';
import { inspectLocalFonts } from '@/services/localFonts';
import { probeRuntimeAssets } from '@/engine/onlyofficeRuntime';
import { createBlankOfficeBuffer } from '@/engine/blankOoxml';
import { createTemplateBuffer, OFFICE_TEMPLATES } from '@/engine/templates';

const HOME_TAB: OpenDocumentTab = {
  id: 'home',
  type: 'home',
  title: '主页',
  closable: false,
  dirty: false,
};

const DEMO_TABS: OpenDocumentTab[] = [
  HOME_TAB,
  {
    id: 'demo-word',
    type: 'word',
    title: 'HuimaoDocs_架构方案.docx',
    extension: 'docx',
    closable: true,
    dirty: false,
    fileSize: 28400,
    lastModified: Date.now() - 120_000,
  },
  {
    id: 'demo-excel',
    type: 'excel',
    title: '2026_Q4_研发预算.xlsx',
    extension: 'xlsx',
    closable: true,
    dirty: false,
    fileSize: 19200,
    lastModified: Date.now() - 900_000,
  },
  {
    id: 'demo-ppt',
    type: 'ppt',
    title: 'Googlebook_本地办公路演.pptx',
    extension: 'pptx',
    closable: true,
    dirty: false,
    fileSize: 156000,
    lastModified: Date.now() - 86_400_000,
  },
];

type LiveSaveTrigger = (forceSaveAs: boolean) => boolean;

interface WorkspaceState {
  themeMode: ThemeMode;
  activeTabId: string;
  tabs: OpenDocumentTab[];
  recentFiles: RecentLocalFile[];
  opfsDrafts: OpfsDraftMeta[];
  backstageOpen: boolean;
  backstageSection: 'info' | 'export' | 'offline' | 'fonts';
  aiDrawerOpen: boolean;
  toastMessage: string | null;
  runtimeStatus: RuntimeAssetsStatus;
  localFonts: LocalFontSummary;
  liveSaveTrigger: LiveSaveTrigger | null;

  bootstrap: () => Promise<void>;
  setThemeMode: (mode: ThemeMode) => void;
  toggleThemeMode: () => void;
  switchTab: (id: string) => void;
  closeTab: (id: string) => void;
  createBlankDocument: (type: EditableDocType) => void;
  createFromTemplate: (templateId: string) => void;
  openLocalFileViaPicker: () => Promise<void>;
  openPickedFile: (picked: PickedLocalFile) => Promise<void>;
  openRecentFile: (entry: RecentLocalFile) => Promise<void>;
  recoverOpfsDraft: (draft: OpfsDraftMeta) => Promise<void>;
  discardOpfsDraft: (draftKey: string) => Promise<void>;
  markTabDirty: (id: string, dirty: boolean, latestBuffer?: ArrayBuffer) => Promise<void>;
  registerLiveSaveTrigger: (trigger: LiveSaveTrigger | null) => void;
  persistConvertedBytes: (
    tabId: string,
    bytes: ArrayBuffer,
    extension: string,
    forceSaveAs?: boolean,
  ) => Promise<void>;
  saveActiveDocument: (forceSaveAs?: boolean) => Promise<void>;
  openBackstage: (section?: 'info' | 'export' | 'offline' | 'fonts') => void;
  closeBackstage: () => void;
  toggleAiDrawer: () => void;
  closeAiDrawer: () => void;
  refreshLocalFonts: () => Promise<void>;
  showToast: (message: string) => void;
}

let toastTimeout: ReturnType<typeof setTimeout> | null = null;

function syncTheme(tabs: OpenDocumentTab[], activeTabId: string, mode: ThemeMode) {
  const current = tabs.find((t) => t.id === activeTabId);
  const app: DocAppType = current?.type ?? 'home';
  applyMaterial3ExpressiveTheme(app, mode);
}

export const useWorkspaceStore = create<WorkspaceState>((set, get) => ({
  themeMode:
    typeof window !== 'undefined' && window.matchMedia?.('(prefers-color-scheme: dark)').matches
      ? 'dark'
      : 'light',
  activeTabId: 'home',
  tabs: DEMO_TABS,
  recentFiles: [],
  opfsDrafts: [],
  backstageOpen: false,
  backstageSection: 'info',
  aiDrawerOpen: false,
  toastMessage: null,
  runtimeStatus: {
    checked: false,
    onlyofficeReady: false,
    x2tReady: false,
    onlyofficeBaseUrl: '/vendor/onlyoffice',
    x2tBaseUrl: '/vendor/x2t',
  },
  localFonts: {
    supported: typeof window !== 'undefined' && typeof window.queryLocalFonts === 'function',
    permissionGranted: false,
    familyCount: 0,
    sampleFamilies: [],
  },
  liveSaveTrigger: null,

  bootstrap: async () => {
    const { tabs, activeTabId, themeMode } = get();
    syncTheme(tabs, activeTabId, themeMode);

    const [recentFiles, opfsDrafts, runtimeStatus] = await Promise.all([
      listRecentFiles(),
      listOpfsDrafts(),
      probeRuntimeAssets(),
    ]);
    set({ recentFiles, opfsDrafts, runtimeStatus });
  },

  setThemeMode: (mode) => {
    const { tabs, activeTabId } = get();
    set({ themeMode: mode });
    syncTheme(tabs, activeTabId, mode);
  },

  toggleThemeMode: () => {
    const next: ThemeMode = get().themeMode === 'dark' ? 'light' : 'dark';
    get().setThemeMode(next);
  },

  switchTab: (id) => {
    const { tabs, themeMode } = get();
    if (!tabs.some((t) => t.id === id)) return;
    set({ activeTabId: id });
    syncTheme(tabs, id, themeMode);
  },

  closeTab: (id) => {
    const { tabs, activeTabId, themeMode } = get();
    const idx = tabs.findIndex((t) => t.id === id);
    if (idx <= 0) return;
    const nextTabs = tabs.filter((t) => t.id !== id);
    const nextActive =
      activeTabId === id ? nextTabs[Math.max(0, idx - 1)].id : activeTabId;
    set({ tabs: nextTabs, activeTabId: nextActive });
    syncTheme(nextTabs, nextActive, themeMode);
  },

  createBlankDocument: (type) => {
    const extMap: Record<EditableDocType, { ext: string; label: string }> = {
      word: { ext: 'docx', label: '新建文档' },
      excel: { ext: 'xlsx', label: '新建工作簿' },
      ppt: { ext: 'pptx', label: '新建演示文稿' },
      pdf: { ext: 'pdf', label: '新建 PDF' },
    };
    const meta = extMap[type];
    const id = `${type}-${Date.now()}`;
    const blankBuffer = createBlankOfficeBuffer(type);
    const newTab: OpenDocumentTab = {
      id,
      type,
      title: `${meta.label}.${meta.ext}`,
      extension: meta.ext,
      closable: true,
      dirty: true,
      fileSize: blankBuffer?.byteLength ?? 0,
      lastModified: Date.now(),
      buffer: blankBuffer,
      draftKey: id,
    };
    const nextTabs = [...get().tabs, newTab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);
    get().showToast(`已创建标准本地 ${newTab.title}`);
  },

  createFromTemplate: (templateId) => {
    const template = OFFICE_TEMPLATES.find((t) => t.id === templateId);
    if (!template) return;
    const buffer = createTemplateBuffer(template.id);
    if (!buffer) return;

    const id = `tpl-${template.id}-${Date.now()}`;
    const newTab: OpenDocumentTab = {
      id,
      type: template.type,
      title: template.fileName,
      extension: template.extension,
      closable: true,
      dirty: true,
      fileSize: buffer.byteLength,
      lastModified: Date.now(),
      buffer,
      draftKey: id,
    };
    const nextTabs = [...get().tabs, newTab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);
    get().showToast(`已从本地模板生成 ${template.fileName}`);
  },

  openLocalFileViaPicker: async () => {
    try {
      const picked = await pickLocalOfficeFile();
      if (!picked) return;
      await get().openPickedFile(picked);
    } catch (err) {
      get().showToast(`打开本地文件失败：${err instanceof Error ? err.message : String(err)}`);
    }
  },

  openPickedFile: async (picked) => {
    const { type, extension } = detectDocType(picked.name);
    const id = `local-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    const tab: OpenDocumentTab = {
      id,
      type,
      title: picked.name,
      extension,
      closable: true,
      dirty: false,
      fileSize: picked.size,
      lastModified: picked.lastModified,
      fileHandle: picked.fileHandle,
      buffer: picked.buffer,
      draftKey: id,
    };

    const nextTabs = [...get().tabs, tab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);

    await upsertRecentFile({
      id,
      name: picked.name,
      type,
      extension,
      size: picked.size,
      lastOpened: Date.now(),
      unsaved: false,
      fileHandle: picked.fileHandle,
    });
    const recentFiles = await listRecentFiles();
    set({ recentFiles });
    get().showToast(`已在本地载入 ${picked.name}（数据零上传）`);
  },

  openRecentFile: async (entry) => {
    if (!entry.fileHandle) {
      const existing = get().tabs.find((t) => t.title === entry.name);
      if (existing) {
        get().switchTab(existing.id);
        return;
      }
      get().showToast('该历史记录缺少磁盘句柄，请重新选择本地文件');
      return;
    }
    try {
      const picked = await readFromFileHandle(entry.fileHandle);
      await get().openPickedFile(picked);
    } catch (err) {
      get().showToast(`无法读取文件：${err instanceof Error ? err.message : String(err)}`);
    }
  },

  recoverOpfsDraft: async (draft) => {
    const buffer = await readDraftFromOpfs(draft.draftKey);
    if (!buffer) {
      await removeDraftFromOpfs(draft.draftKey);
      const opfsDrafts = await listOpfsDrafts();
      set({ opfsDrafts });
      get().showToast('该草稿的 OPFS 本地数据已失效，已自动清理');
      return;
    }

    const { type, extension } = detectDocType(draft.title || `recovered.${draft.extension}`);
    const id = `recovered-${Date.now()}`;
    const newTab: OpenDocumentTab = {
      id,
      type,
      title: draft.title,
      extension: draft.extension || extension,
      closable: true,
      dirty: true,
      fileSize: buffer.byteLength,
      lastModified: draft.updatedAt,
      buffer,
      draftKey: draft.draftKey,
    };

    const nextTabs = [...get().tabs, newTab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);
    get().showToast(`已从本机 OPFS 恢复草稿：${draft.title}`);
  },

  discardOpfsDraft: async (draftKey) => {
    await removeDraftFromOpfs(draftKey);
    const opfsDrafts = await listOpfsDrafts();
    set({ opfsDrafts });
    get().showToast('已清除该条本地 OPFS 草稿');
  },

  markTabDirty: async (id, dirty, latestBuffer) => {
    const tabs = get().tabs.map((t) =>
      t.id === id
        ? { ...t, dirty, buffer: latestBuffer ?? t.buffer, lastModified: Date.now() }
        : t,
    );
    set({ tabs });
    const target = tabs.find((t) => t.id === id);
    if (dirty && target?.draftKey && latestBuffer) {
      await saveDraftToOpfs(target.draftKey, latestBuffer, {
        title: target.title,
        extension: target.extension || 'docx',
      });
      const opfsDrafts = await listOpfsDrafts();
      set({ opfsDrafts });
    }
  },

  registerLiveSaveTrigger: (trigger) => set({ liveSaveTrigger: trigger }),

  persistConvertedBytes: async (tabId, bytes, extension, forceSaveAs = false) => {
    const tab = get().tabs.find((t) => t.id === tabId);
    if (!tab || tab.type === 'home') return;

    const baseName = tab.title.replace(/\.[^.]+$/, '');
    const suggestedName = `${baseName}.${extension}`;

    const result = await saveLocalOfficeFile({
      suggestedName,
      data: bytes,
      fileHandle: tab.fileHandle,
      forceSaveAs,
    });

    const updatedTabs = get().tabs.map((t) =>
      t.id === tab.id
        ? {
            ...t,
            dirty: false,
            buffer: bytes,
            fileSize: bytes.byteLength,
            fileHandle: result.savedHandle ?? t.fileHandle,
            title: result.savedHandle?.name ?? suggestedName,
            lastModified: Date.now(),
          }
        : t,
    );
    set({ tabs: updatedTabs });

    if (tab.draftKey) {
      await removeDraftFromOpfs(tab.draftKey);
      const opfsDrafts = await listOpfsDrafts();
      set({ opfsDrafts });
    }

    const methodLabel =
      result.method === 'in-place'
        ? '已原地覆写保存到本地磁盘'
        : result.method === 'save-as'
          ? '已另存到本地磁盘'
          : '已导出保存到本地';
    get().showToast(`✓ ${result.savedHandle?.name ?? suggestedName} ${methodLabel}`);
  },

  saveActiveDocument: async (forceSaveAs = false) => {
    const { tabs, activeTabId, liveSaveTrigger } = get();
    const tab = tabs.find((t) => t.id === activeTabId);
    if (!tab || tab.type === 'home') return;

    // If ONLYOFFICE live editor is mounted, trigger its internal serialization -> x2t-wasm -> persistConvertedBytes
    if (liveSaveTrigger && liveSaveTrigger(forceSaveAs)) {
      return;
    }

    try {
      const payload =
        tab.buffer ??
        createBlankOfficeBuffer(tab.type) ??
        new TextEncoder().encode(`Huimao Docs (${tab.title})`).buffer;

      await get().persistConvertedBytes(tab.id, payload, tab.extension || 'docx', forceSaveAs);
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') return;
      get().showToast(`保存失败：${err instanceof Error ? err.message : String(err)}`);
    }
  },

  openBackstage: (section = 'info') => set({ backstageOpen: true, backstageSection: section }),
  closeBackstage: () => set({ backstageOpen: false }),
  toggleAiDrawer: () => set((s) => ({ aiDrawerOpen: !s.aiDrawerOpen })),
  closeAiDrawer: () => set({ aiDrawerOpen: false }),

  refreshLocalFonts: async () => {
    const summary = await inspectLocalFonts();
    set({ localFonts: summary });
    if (summary.permissionGranted) {
      get().showToast(`已读取本机 ${summary.familyCount} 套系统字体`);
    } else if (!summary.supported) {
      get().showToast('当前浏览器不支持 Local Font Access API，将使用内置度量兼容字体');
    }
  },

  showToast: (message) => {
    set({ toastMessage: message });
    if (toastTimeout) clearTimeout(toastTimeout);
    toastTimeout = setTimeout(() => set({ toastMessage: null }), 2800);
  },
}));
