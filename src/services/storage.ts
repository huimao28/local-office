import { openDB, type IDBPDatabase } from 'idb';
import type { RecentLocalFile } from '@/types/office';
import type { ThemeMode } from '@/theme/m3Theme';

const DB_NAME = 'local-office-db';
const DB_VERSION = 3;
const STORE_RECENT = 'recent-files';
const STORE_DRAFTS = 'opfs-drafts-meta';
const STORE_DOC_BLOBS = 'local-doc-blobs';

const THEME_STORAGE_KEY = 'huimao_docs_theme_v1';
const VIEW_MODE_STORAGE_KEY = 'huimao_docs_home_view_v1';

export interface OpfsDraftMeta {
  draftKey: string;
  title: string;
  extension: string;
  size: number;
  updatedAt: number;
}

interface StoredDocBlob {
  id: string;
  buffer: ArrayBuffer;
  updatedAt: number;
}

let dbPromise: Promise<IDBPDatabase> | null = null;

function getDb() {
  if (!dbPromise) {
    dbPromise = openDB(DB_NAME, DB_VERSION, {
      upgrade(db) {
        if (!db.objectStoreNames.contains(STORE_RECENT)) {
          const store = db.createObjectStore(STORE_RECENT, { keyPath: 'id' });
          store.createIndex('lastOpened', 'lastOpened');
        }
        if (!db.objectStoreNames.contains(STORE_DRAFTS)) {
          const draftStore = db.createObjectStore(STORE_DRAFTS, { keyPath: 'draftKey' });
          draftStore.createIndex('updatedAt', 'updatedAt');
        }
        if (!db.objectStoreNames.contains(STORE_DOC_BLOBS)) {
          db.createObjectStore(STORE_DOC_BLOBS, { keyPath: 'id' });
        }
      },
    });
  }
  return dbPromise;
}

export function loadSavedThemeMode(): ThemeMode {
  if (typeof window === 'undefined') return 'light';
  try {
    const saved = window.localStorage.getItem(THEME_STORAGE_KEY);
    if (saved === 'light' || saved === 'dark') return saved;
  } catch {
    // ignore
  }
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}

export function saveThemeMode(mode: ThemeMode): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(THEME_STORAGE_KEY, mode);
  } catch {
    // ignore
  }
}

export function loadHomeViewMode(): 'list' | 'grid' {
  if (typeof window === 'undefined') return 'list';
  try {
    const saved = window.localStorage.getItem(VIEW_MODE_STORAGE_KEY);
    if (saved === 'list' || saved === 'grid') return saved;
  } catch {
    // ignore
  }
  return 'list';
}

export function saveHomeViewMode(mode: 'list' | 'grid'): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(VIEW_MODE_STORAGE_KEY, mode);
  } catch {
    // ignore
  }
}

export async function listRecentFiles(): Promise<RecentLocalFile[]> {
  try {
    const db = await getDb();
    const all = (await db.getAll(STORE_RECENT)) as RecentLocalFile[];
    return all
      .sort((a, b) => {
        if (Boolean(a.pinned) !== Boolean(b.pinned)) {
          return a.pinned ? -1 : 1;
        }
        return (b.updatedAt ?? b.lastOpened) - (a.updatedAt ?? a.lastOpened);
      })
      .slice(0, 48);
  } catch {
    return [];
  }
}

export async function upsertRecentFile(entry: RecentLocalFile): Promise<void> {
  try {
    const db = await getDb();
    await db.put(STORE_RECENT, entry);
  } catch (err) {
    console.warn('[storage] Failed to persist recent file record:', err);
  }
}

export async function patchRecentFile(
  id: string,
  patch: Partial<RecentLocalFile>,
): Promise<RecentLocalFile | null> {
  try {
    const db = await getDb();
    const existing = (await db.get(STORE_RECENT, id)) as RecentLocalFile | undefined;
    if (!existing) return null;
    const updated: RecentLocalFile = { ...existing, ...patch };
    await db.put(STORE_RECENT, updated);
    return updated;
  } catch {
    return null;
  }
}

export async function removeRecentFile(id: string): Promise<void> {
  try {
    const db = await getDb();
    await db.delete(STORE_RECENT, id);
    await db.delete(STORE_DOC_BLOBS, id);
  } catch (err) {
    console.warn('[storage] Failed to delete recent file record:', err);
  }
}

export async function saveDocumentBlob(id: string, buffer: ArrayBuffer): Promise<void> {
  try {
    const db = await getDb();
    const copy = buffer.slice(0);
    await db.put(STORE_DOC_BLOBS, {
      id,
      buffer: copy,
      updatedAt: Date.now(),
    } satisfies StoredDocBlob);
  } catch (err) {
    console.warn('[storage] Failed to persist local document binary:', err);
  }
}

export async function loadDocumentBlob(id: string): Promise<ArrayBuffer | null> {
  try {
    const db = await getDb();
    const record = (await db.get(STORE_DOC_BLOBS, id)) as StoredDocBlob | undefined;
    return record?.buffer ? record.buffer.slice(0) : null;
  } catch {
    return null;
  }
}

/**
 * OPFS (Origin Private File System) auto-save draft recovery.
 * Keeps uncommitted edits safe across browser restarts or battery loss.
 */
export async function saveDraftToOpfs(
  draftKey: string,
  data: ArrayBuffer,
  meta?: { title: string; extension: string },
): Promise<boolean> {
  if (!navigator.storage?.getDirectory) return false;
  try {
    const root = await navigator.storage.getDirectory();
    const draftsDir = await root.getDirectoryHandle('drafts', { create: true });
    const fileHandle = await draftsDir.getFileHandle(sanitizeDraftKey(draftKey), { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(data);
    await writable.close();

    if (meta) {
      const db = await getDb();
      await db.put(STORE_DRAFTS, {
        draftKey,
        title: meta.title,
        extension: meta.extension,
        size: data.byteLength,
        updatedAt: Date.now(),
      } satisfies OpfsDraftMeta);
    }
    return true;
  } catch (err) {
    console.warn('[opfs] saveDraftToOpfs failed:', err);
    return false;
  }
}

export async function listOpfsDrafts(): Promise<OpfsDraftMeta[]> {
  try {
    const db = await getDb();
    const all = (await db.getAll(STORE_DRAFTS)) as OpfsDraftMeta[];
    return all.sort((a, b) => b.updatedAt - a.updatedAt).slice(0, 10);
  } catch {
    return [];
  }
}

export async function readDraftFromOpfs(draftKey: string): Promise<ArrayBuffer | null> {
  if (!navigator.storage?.getDirectory) return null;
  try {
    const root = await navigator.storage.getDirectory();
    const draftsDir = await root.getDirectoryHandle('drafts');
    const fileHandle = await draftsDir.getFileHandle(sanitizeDraftKey(draftKey));
    const file = await fileHandle.getFile();
    return await file.arrayBuffer();
  } catch {
    return null;
  }
}

export async function removeDraftFromOpfs(draftKey: string): Promise<void> {
  try {
    const db = await getDb();
    await db.delete(STORE_DRAFTS, draftKey);
  } catch {
    // ignore
  }
  if (!navigator.storage?.getDirectory) return;
  try {
    const root = await navigator.storage.getDirectory();
    const draftsDir = await root.getDirectoryHandle('drafts');
    await draftsDir.removeEntry(sanitizeDraftKey(draftKey));
  } catch {
    // Ignore missing draft
  }
}

export async function getStorageQuotaSummary(): Promise<{
  usageMB: number;
  quotaMB: number;
  persisted: boolean;
}> {
  try {
    const estimate = (await navigator.storage?.estimate?.()) ?? {};
    const persisted = (await navigator.storage?.persisted?.()) ?? false;
    return {
      usageMB: Number((((estimate.usage ?? 0) / 1024 / 1024)).toFixed(1)),
      quotaMB: Number((((estimate.quota ?? 0) / 1024 / 1024)).toFixed(0)),
      persisted,
    };
  } catch {
    return { usageMB: 0, quotaMB: 0, persisted: false };
  }
}

export async function requestPersistentStorage(): Promise<boolean> {
  try {
    return (await navigator.storage?.persist?.()) ?? false;
  } catch {
    return false;
  }
}

function sanitizeDraftKey(key: string): string {
  return key.replace(/[^a-zA-Z0-9._-]/g, '_');
}
