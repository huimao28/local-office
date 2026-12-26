import type { EditableDocType } from '@/types/office';

const OFFICE_PICKER_TYPES = [
  {
    description: 'Office 文档 (.docx, .xlsx, .pptx, .pdf, .csv)',
    accept: {
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
      'application/msword': ['.doc'],
      'application/vnd.oasis.opendocument.text': ['.odt'],
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
      'application/vnd.ms-excel': ['.xls'],
      'text/csv': ['.csv'],
      'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
      'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
      'application/vnd.ms-powerpoint': ['.ppt'],
      'application/vnd.oasis.opendocument.presentation': ['.odp'],
      'application/pdf': ['.pdf'],
    },
  },
];

export function detectDocType(fileName: string): { type: EditableDocType; extension: string } {
  const ext = (fileName.split('.').pop() || 'docx').toLowerCase();
  if (['xlsx', 'xls', 'csv', 'ods'].includes(ext)) return { type: 'excel', extension: ext };
  if (['pptx', 'ppt', 'odp'].includes(ext)) return { type: 'ppt', extension: ext };
  if (ext === 'pdf') return { type: 'pdf', extension: ext };
  return { type: 'word', extension: ext };
}

export function supportsFileSystemAccess(): boolean {
  return typeof window !== 'undefined' && typeof window.showOpenFilePicker === 'function';
}

export interface PickedLocalFile {
  name: string;
  size: number;
  lastModified: number;
  buffer: ArrayBuffer;
  fileHandle?: FileSystemFileHandle;
}

/**
 * Opens a local file using Chromium's File System Access API when available,
 * falling back cleanly to <input type="file"> on Firefox/Safari.
 */
export async function pickLocalOfficeFile(): Promise<PickedLocalFile | null> {
  if (window.showOpenFilePicker) {
    try {
      const handles = await window.showOpenFilePicker({
        multiple: false,
        types: OFFICE_PICKER_TYPES,
      });
      const handle = handles[0];
      if (!handle) return null;
      return await readFromFileHandle(handle);
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') return null;
      throw err;
    }
  }

  return await new Promise<PickedLocalFile | null>((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.doc,.odt,.xlsx,.xls,.csv,.ods,.pptx,.ppt,.odp,.pdf';
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) {
        resolve(null);
        return;
      }
      resolve({
        name: file.name,
        size: file.size,
        lastModified: file.lastModified,
        buffer: await file.arrayBuffer(),
      });
    };
    input.click();
  });
}

export async function readFromFileHandle(handle: FileSystemFileHandle): Promise<PickedLocalFile> {
  const permission = await ensureHandlePermission(handle, 'read');
  if (!permission) {
    throw new Error('未获得本地文件读取权限');
  }
  const file = await handle.getFile();
  return {
    name: file.name,
    size: file.size,
    lastModified: file.lastModified,
    buffer: await file.arrayBuffer(),
    fileHandle: handle,
  };
}

/**
 * True desktop-class Ctrl+S save: writes atomically back to the existing FileSystemFileHandle,
 * prompts showSaveFilePicker for newly created documents, or triggers Blob download on fallback browsers.
 */
export async function saveLocalOfficeFile(params: {
  suggestedName: string;
  data: BlobPart;
  fileHandle?: FileSystemFileHandle;
  forceSaveAs?: boolean;
}): Promise<{ savedHandle?: FileSystemFileHandle; method: 'in-place' | 'save-as' | 'download' }> {
  const blob = new Blob([params.data]);

  if (params.fileHandle && !params.forceSaveAs) {
    const granted = await ensureHandlePermission(params.fileHandle, 'readwrite');
    if (granted) {
      const writable = await params.fileHandle.createWritable();
      await writable.write(blob);
      await writable.close();
      return { savedHandle: params.fileHandle, method: 'in-place' };
    }
  }

  if (window.showSaveFilePicker) {
    const newHandle = await window.showSaveFilePicker({
      suggestedName: params.suggestedName,
      types: OFFICE_PICKER_TYPES,
    });
    const writable = await newHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    return { savedHandle: newHandle, method: 'save-as' };
  }

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = params.suggestedName;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { method: 'download' };
}

async function ensureHandlePermission(
  handle: FileSystemFileHandle,
  mode: 'read' | 'readwrite',
): Promise<boolean> {
  const h = handle as FileSystemFileHandle & {
    queryPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
    requestPermission?: (desc: { mode: 'read' | 'readwrite' }) => Promise<PermissionState>;
  };
  if (typeof h.queryPermission !== 'function') return true;
  if ((await h.queryPermission({ mode })) === 'granted') return true;
  if (typeof h.requestPermission === 'function') {
    return (await h.requestPermission({ mode })) === 'granted';
  }
  return false;
}

/**
 * Registers ChromeOS / Googlebook / Chromium PWA File Handling launchQueue consumer
 * so double-clicking .docx/.xlsx/.pptx in the OS Files app opens straight into LocalOffice.
 */
export function registerPwaFileLaunchConsumer(
  onFileLaunched: (picked: PickedLocalFile) => void,
): void {
  if (!window.launchQueue) return;
  window.launchQueue.setConsumer(async (launchParams) => {
    if (!launchParams.files?.length) return;
    for (const handle of launchParams.files) {
      try {
        const picked = await readFromFileHandle(handle);
        onFileLaunched(picked);
      } catch (err) {
        console.error('[launchQueue] Failed to open launched file:', err);
      }
    }
  });
}
