import { openDB, type IDBPDatabase } from 'idb';
import type { RecentLocalFile } from '@/types/office';

const DB_NAME = 'local-office-db';
const DB_VERSION = 1;
const STORE_RECENT = 'recent-files';

let dbPromise: Promise<IDBPDatabase> | null = null;

function getDb() {
  if (!dbPromise) {
    dbPromise = openDB(DB_NAME, DB_VERSION, {
      upgrade(db) {
        if (!db.objectStoreNames.contains(STORE_RECENT)) {
          const store = db.createObjectStore(STORE_RECENT, { keyPath: 'id' });
          store.createIndex('lastOpened', 'lastOpened');
        }
      },
    });
  }
  return dbPromise;
}

export async function listRecentFiles(): Promise<RecentLocalFile[]> {
  try {
    const db = await getDb();
    const all = (await db.getAll(STORE_RECENT)) as RecentLocalFile[];
    return all.sort((a, b) => b.lastOpened - a.lastOpened).slice(0, 24);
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

export async function removeRecentFile(id: string): Promise<void> {
  try {
    const db = await getDb();
    await db.delete(STORE_RECENT, id);
  } catch (err) {
    console.warn('[storage] Failed to delete recent file record:', err);
  }
}

/**
 * OPFS (Origin Private File System) auto-save draft recovery.
 * Keeps uncommitted edits safe across browser restarts or battery loss.
 */
export async function saveDraftToOpfs(draftKey: string, data: ArrayBuffer): Promise<boolean> {
  if (!navigator.storage?.getDirectory) return false;
  try {
    const root = await navigator.storage.getDirectory();
    const draftsDir = await root.getDirectoryHandle('drafts', { create: true });
    const fileHandle = await draftsDir.getFileHandle(sanitizeDraftKey(draftKey), { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(data);
    await writable.close();
    return true;
  } catch (err) {
    console.warn('[opfs] saveDraftToOpfs failed:', err);
    return false;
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
