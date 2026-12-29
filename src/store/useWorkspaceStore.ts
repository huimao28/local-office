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
  pickLocalOfficeFiles,
  readFromFileHandle,
  saveLocalOfficeFile,
  type PickedLocalFile,
} from '@/services/fileSystem';
import {
  listOpfsDrafts,
  listRecentFiles,
  loadDocumentBlob,
  loadSavedThemeMode,
  patchRecentFile,
  readDraftFromOpfs,
  removeDraftFromOpfs,
  removeRecentFile,
  saveDocumentBlob,
  saveDraftToOpfs,
  saveThemeMode,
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

type LiveSaveTrigger = (forceSaveAs: boolean) => boolean;
type LiveExportPdfTrigger = () => boolean;

interface WorkspaceState {
  themeMode: ThemeMode;
  activeTabId: string;
  tabs: OpenDocumentTab[];
  recentFiles: RecentLocalFile[];
  opfsDrafts: OpfsDraftMeta[];
  backstageOpen: boolean;
  backstageSection: 'info' | 'export' | 'offline' | 'fonts';
  aiDrawerOpen: boolean;
  shortcutsOpen: boolean;
  toastMessage: string | null;
  runtimeStatus: RuntimeAssetsStatus;
  localFonts: LocalFontSummary;
  liveSaveTrigger: LiveSaveTrigger | null;
  liveExportPdfTrigger: LiveExportPdfTrigger | null;

  bootstrap: () => Promise<void>;
  setThemeMode: (mode: ThemeMode) => void;
  toggleThemeMode: () => void;
  switchTab: (id: string) => void;
  closeTab: (id: string) => void;
  createBlankDocument: (type: EditableDocType) => Promise<void>;
  createFromTemplate: (templateId: string) => Promise<void>;
  openLocalFileViaPicker: (options?: { pdfOnly?: boolean }) => Promise<void>;
  openPickedFile: (picked: PickedLocalFile) => Promise<void>;
  openRecentFile: (entry: RecentLocalFile) => Promise<void>;
  renameDocument: (id: string, nextTitle: string) => Promise<void>;
  togglePinDocument: (id: string) => Promise<void>;
  duplicateDocument: (id: string) => Promise<void>;
  deleteRecentDocument: (id: string) => Promise<void>;
  recoverOpfsDraft: (draft: OpfsDraftMeta) => Promise<void>;
  discardOpfsDraft: (draftKey: string) => Promise<void>;
  markTabDirty: (id: string, dirty: boolean, latestBuffer?: ArrayBuffer) => Promise<void>;
  registerLiveSaveTrigger: (trigger: LiveSaveTrigger | null) => void;
  registerLiveExportPdfTrigger: (trigger: LiveExportPdfTrigger | null) => void;
  persistConvertedBytes: (
    tabId: string,
    bytes: ArrayBuffer,
    extension: string,
    forceSaveAs?: boolean,
  ) => Promise<void>;
  saveActiveDocument: (forceSaveAs?: boolean) => Promise<void>;
  exportActiveDocumentAsPdf: () => void;
  openBackstage: (section?: 'info' | 'export' | 'offline' | 'fonts') => void;
  closeBackstage: () => void;
  toggleAiDrawer: () => void;
  closeAiDrawer: () => void;
  toggleShortcutsModal: () => void;
  closeShortcutsModal: () => void;
  refreshLocalFonts: () => Promise<void>;
  showToast: (message: string) => void;
}

let toastTimeout: ReturnType<typeof setTimeout> | null = null;

function syncTheme(tabs: OpenDocumentTab[], activeTabId: string, mode: ThemeMode) {
  const current = tabs.find((t) => t.id === activeTabId);
  const app: DocAppType = current?.type ?? 'home';
  applyMaterial3ExpressiveTheme(app, mode);
}

function normalizeTitleWithExtension(rawTitle: string, fallbackExt: string): string {
  const cleaned = rawTitle.trim().replace(/[\\/:*?"<>|]/g, '_');
  if (!cleaned) return `未命名文档.${fallbackExt}`;
  if (cleaned.includes('.')) return cleaned;
  return `${cleaned}.${fallbackExt}`;
}

export const useWorkspaceStore = create<WorkspaceState>((set, get) => ({
  themeMode: loadSavedThemeMode(),
  activeTabId: 'home',
  tabs: [HOME_TAB],
  recentFiles: [],
  opfsDrafts: [],
  backstageOpen: false,
  backstageSection: 'info',
  aiDrawerOpen: false,
  shortcutsOpen: false,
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
  liveExportPdfTrigger: null,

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
    saveThemeMode(mode);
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

  createBlankDocument: async (type) => {
    if (type === 'pdf') {
      await get().openLocalFileViaPicker({ pdfOnly: true });
      return;
    }

    const extMap: Record<Exclude<EditableDocType, 'pdf'>, { ext: string; label: string }> = {
      word: { ext: 'docx', label: '未命名文档' },
      excel: { ext: 'xlsx', label: '未命名工作簿' },
      ppt: { ext: 'pptx', label: '未命名演示文稿' },
    };
    const meta = extMap[type];
    const now = Date.now();
    const id = `doc-${type}-${now}-${Math.random().toString(36).slice(2, 5)}`;
    const blankBuffer = createBlankOfficeBuffer(type);
    const title = `${meta.label}.${meta.ext}`;

    const newTab: OpenDocumentTab = {
      id,
      type,
      title,
      extension: meta.ext,
      closable: true,
      dirty: false,
      fileSize: blankBuffer?.byteLength ?? 0,
      lastModified: now,
      buffer: blankBuffer,
      draftKey: id,
    };
    const nextTabs = [...get().tabs, newTab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);

    if (blankBuffer) {
      await saveDocumentBlob(id, blankBuffer);
    }
    await upsertRecentFile({
      id,
      name: title,
      type,
      extension: meta.ext,
      size: blankBuffer?.byteLength ?? 0,
      lastOpened: now,
      updatedAt: now,
      hasLocalCopy: Boolean(blankBuffer),
      unsaved: false,
    });
    set({ recentFiles: await listRecentFiles() });
  },

  createFromTemplate: async (templateId) => {
    const template = OFFICE_TEMPLATES.find((t) => t.id === templateId);
    if (!template) return;
    const buffer = createTemplateBuffer(template.id);
    if (!buffer) return;

    const now = Date.now();
    const id = `doc-${template.id}-${now}-${Math.random().toString(36).slice(2, 5)}`;
    const newTab: OpenDocumentTab = {
      id,
      type: template.type,
      title: template.fileName,
      extension: template.extension,
      closable: true,
      dirty: false,
      fileSize: buffer.byteLength,
      lastModified: now,
      buffer,
      draftKey: id,
    };
    const nextTabs = [...get().tabs, newTab];
    set({ tabs: nextTabs, activeTabId: id });
    syncTheme(nextTabs, id, get().themeMode);

    await saveDocumentBlob(id, buffer);
    await upsertRecentFile({
      id,
      name: template.fileName,
      type: template.type,
      extension: template.extension,
      size: buffer.byteLength,
      lastOpened: now,
      updatedAt: now,
      hasLocalCopy: true,
      unsaved: false,
    });
    set({ recentFiles: await listRecentFiles() });
  },

  openLocalFileViaPicker: async (options) => {
    try {
      const pickedList = await pickLocalOfficeFiles({
        multiple: !options?.pdfOnly,
        pdfOnly: options?.pdfOnly,
      });
      for (const picked of pickedList) {
        await get().openPickedFile(picked);
      }
    } catch (err) {
      get().showToast(`打开文件失败：${err instanceof Error ? err.message : String(err)}`);
    }
  },

  openPickedFile: async (picked) => {
    const { type, extension } = detectDocType(picked.name);
    const now = Date.now();
    const id = `local-${now}-${Math.random().toString(36).slice(2, 6)}`;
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

    await saveDocumentBlob(id, picked.buffer);
    await upsertRecentFile({
      id,
      name: picked.name,
      type,
      extension,
      size: picked.size,
      lastOpened: now,
      updatedAt: picked.lastModified || now,
      hasLocalCopy: true,
      unsaved: false,
      fileHandle: picked.fileHandle,
    });
    set({ recentFiles: await listRecentFiles() });
  },

  openRecentFile: async (entry) => {
    const existingTab = get().tabs.find((t) => t.id === entry.id);
    if (existingTab) {
      get().switchTab(existingTab.id);
      return;
    }

    let buffer: ArrayBuffer | null = null;
    let fileHandle = entry.fileHandle;
    let size = entry.size;
    let lastModified = entry.updatedAt ?? entry.lastOpened;
    let name = entry.name;

    if (entry.fileHandle) {
      try {
        const picked = await readFromFileHandle(entry.fileHandle);
        buffer = picked.buffer;
        size = picked.size;
        lastModified = picked.lastModified;
        name = picked.name;
      } catch {
        // Fallback seamlessly to local IndexedDB copy if disk permission was declined or file moved
        buffer = await loadDocumentBlob(entry.id);
        fileHandle = undefined;
      }
    } else {
      buffer = await loadDocumentBlob(entry.id);
    }

    if (!buffer) {
      get().showToast('未找到该文档的本地副本，请从磁盘重新打开');
      return;
    }

    const now = Date.now();
    const tab: OpenDocumentTab = {
      id: entry.id,
      type: entry.type,
      title: name,
      extension: entry.extension,
      closable: true,
      dirty: Boolean(entry.unsaved),
      fileSize: size,
      lastModified,
      fileHandle,
      buffer,
      draftKey: entry.id,
    };

    const nextTabs = [...get().tabs, tab];
    set({ tabs: nextTabs, activeTabId: entry.id });
    syncTheme(nextTabs, entry.id, get().themeMode);

    await patchRecentFile(entry.id, { lastOpened: now, size, name });
    set({ recentFiles: await listRecentFiles() });
  },

  renameDocument: async (id, nextTitle) => {
    const openTab = get().tabs.find((t) => t.id === id);
    const recentEntry = get().recentFiles.find((r) => r.id === id);
    const fallbackExt = openTab?.extension || recentEntry?.extension || 'docx';
    const normalized = normalizeTitleWithExtension(nextTitle, fallbackExt);

    if (openTab) {
      set({
        tabs: get().tabs.map((t) => (t.id === id ? { ...t, title: normalized } : t)),
      });
    }
    await patchRecentFile(id, { name: normalized, updatedAt: Date.now() });
    set({ recentFiles: await listRecentFiles() });
    get().showToast(`已重命名为 ${normalized}`);
  },

  togglePinDocument: async (id) => {
    const entry = get().recentFiles.find((r) => r.id === id);
    if (!entry) return;
    const nextPinned = !entry.pinned;
    await patchRecentFile(id, { pinned: nextPinned });
    set({ recentFiles: await listRecentFiles() });
    get().showToast(nextPinned ? '已置顶文档' : '已取消置顶');
  },

  duplicateDocument: async (id) => {
    const entry = get().recentFiles.find((r) => r.id === id);
    if (!entry) return;
    const openTab = get().tabs.find((t) => t.id === id);
    const sourceBuffer = openTab?.buffer ?? (await loadDocumentBlob(id));
    if (!sourceBuffer) {
      get().showToast('未找到文档本地副本，无法创建副本');
      return;
    }

    const now = Date.now();
    const copyId = `doc-copy-${now}-${Math.random().toString(36).slice(2, 5)}`;
    const baseName = entry.name.replace(/\.[^.]+$/, '');
    const copyName = `${baseName}（副本）.${entry.extension}`;

    await saveDocumentBlob(copyId, sourceBuffer);
    await upsertRecentFile({
      id: copyId,
      name: copyName,
      type: entry.type,
      extension: entry.extension,
      size: sourceBuffer.byteLength,
      lastOpened: now,
      updatedAt: now,
      pinned: false,
      hasLocalCopy: true,
      unsaved: false,
    });
    set({ recentFiles: await listRecentFiles() });
    get().showToast(`已创建副本 ${copyName}`);
  },

  deleteRecentDocument: async (id) => {
    if (get().tabs.some((t) => t.id === id)) {
      get().closeTab(id);
    }
    await removeRecentFile(id);
    await removeDraftFromOpfs(id);
    const [recentFiles, opfsDrafts] = await Promise.all([listRecentFiles(), listOpfsDrafts()]);
    set({ recentFiles, opfsDrafts });
    get().showToast('已从本机文档库移除');
  },

  recoverOpfsDraft: async (draft) => {
    const buffer = await readDraftFromOpfs(draft.draftKey);
    if (!buffer) {
      await removeDraftFromOpfs(draft.draftKey);
      set({ opfsDrafts: await listOpfsDrafts() });
      get().showToast('该草稿的本地缓存已失效，已自动清理');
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
    get().showToast(`已恢复草稿：${draft.title}`);
  },

  discardOpfsDraft: async (draftKey) => {
    await removeDraftFromOpfs(draftKey);
    set({ opfsDrafts: await listOpfsDrafts() });
    get().showToast('已清除该条本地草稿');
  },

  markTabDirty: async (id, dirty, latestBuffer) => {
    const now = Date.now();
    const tabs = get().tabs.map((t) =>
      t.id === id
        ? { ...t, dirty, buffer: latestBuffer ?? t.buffer, lastModified: now }
        : t,
    );
    set({ tabs });
    const target = tabs.find((t) => t.id === id);
    if (dirty && target?.draftKey && latestBuffer) {
      await saveDocumentBlob(id, latestBuffer);
      await saveDraftToOpfs(target.draftKey, latestBuffer, {
        title: target.title,
        extension: target.extension || 'docx',
      });
      await patchRecentFile(id, {
        unsaved: true,
        updatedAt: now,
        size: latestBuffer.byteLength,
      });
      const [recentFiles, opfsDrafts] = await Promise.all([listRecentFiles(), listOpfsDrafts()]);
      set({ recentFiles, opfsDrafts });
    }
  },

  registerLiveSaveTrigger: (trigger) => set({ liveSaveTrigger: trigger }),
  registerLiveExportPdfTrigger: (trigger) => set({ liveExportPdfTrigger: trigger }),

  persistConvertedBytes: async (tabId, bytes, extension, forceSaveAs = false) => {
    const tab = get().tabs.find((t) => t.id === tabId);
    if (!tab || tab.type === 'home') return;

    const baseName = tab.title.replace(/\.[^.]+$/, '');
    const suggestedName = `${baseName}.${extension}`;
    const isPdfExport = extension.toLowerCase() === 'pdf' && tab.type !== 'pdf';

    const result = await saveLocalOfficeFile({
      suggestedName,
      data: bytes,
      fileHandle: isPdfExport ? undefined : tab.fileHandle,
      forceSaveAs: isPdfExport ? true : forceSaveAs,
    });

    const now = Date.now();
    if (!isPdfExport) {
      const nextTitle = result.savedHandle?.name ?? suggestedName;
      const updatedTabs = get().tabs.map((t) =>
        t.id === tab.id
          ? {
              ...t,
              dirty: false,
              buffer: bytes,
              fileSize: bytes.byteLength,
              fileHandle: result.savedHandle ?? t.fileHandle,
              title: nextTitle,
              lastModified: now,
            }
          : t,
      );
      set({ tabs: updatedTabs });

      await saveDocumentBlob(tab.id, bytes);
      await upsertRecentFile({
        id: tab.id,
        name: nextTitle,
        type: tab.type,
        extension: extension || tab.extension || 'docx',
        size: bytes.byteLength,
        lastOpened: now,
        updatedAt: now,
        hasLocalCopy: true,
        unsaved: false,
        fileHandle: result.savedHandle ?? tab.fileHandle,
        pinned: get().recentFiles.find((r) => r.id === tab.id)?.pinned ?? false,
      });

      if (tab.draftKey) {
        await removeDraftFromOpfs(tab.draftKey);
      }
      const [recentFiles, opfsDrafts] = await Promise.all([listRecentFiles(), listOpfsDrafts()]);
      set({ recentFiles, opfsDrafts });
    }

    const methodLabel = isPdfExport
      ? '已导出为 PDF'
      : result.method === 'in-place'
        ? '已保存到本地文件'
        : result.method === 'save-as'
          ? '已另存为本地文件'
          : '已保存并下载到本地';
    get().showToast(`✓ ${result.savedHandle?.name ?? suggestedName} ${methodLabel}`);
  },

  saveActiveDocument: async (forceSaveAs = false) => {
    const { tabs, activeTabId, liveSaveTrigger } = get();
    const tab = tabs.find((t) => t.id === activeTabId);
    if (!tab || tab.type === 'home') return;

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

  exportActiveDocumentAsPdf: () => {
    const { tabs, activeTabId, liveExportPdfTrigger } = get();
    const tab = tabs.find((t) => t.id === activeTabId);
    if (!tab || tab.type === 'home') return;

    if (liveExportPdfTrigger && liveExportPdfTrigger()) {
      get().showToast('正在本地生成 PDF...');
      return;
    }
    window.print();
  },

  openBackstage: (section = 'info') => set({ backstageOpen: true, backstageSection: section }),
  closeBackstage: () => set({ backstageOpen: false }),
  toggleAiDrawer: () => set((s) => ({ aiDrawerOpen: !s.aiDrawerOpen })),
  closeAiDrawer: () => set({ aiDrawerOpen: false }),
  toggleShortcutsModal: () => set((s) => ({ shortcutsOpen: !s.shortcutsOpen })),
  closeShortcutsModal: () => set({ shortcutsOpen: false }),

  refreshLocalFonts: async () => {
    const summary = await inspectLocalFonts();
    set({ localFonts: summary });
    if (summary.permissionGranted) {
      get().showToast(`已读取本机 ${summary.familyCount} 套系统字体`);
    } else if (!summary.supported) {
      get().showToast('当前环境暂未开放本机字体 API，已自动启用兼容字体映射');
    }
  },

  showToast: (message) => {
    set({ toastMessage: message });
    if (toastTimeout) clearTimeout(toastTimeout);
    toastTimeout = setTimeout(() => set({ toastMessage: null }), 2800);
  },
}));
