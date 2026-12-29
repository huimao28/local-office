export type DocAppType = 'home' | 'word' | 'excel' | 'ppt' | 'pdf';
export type EditableDocType = Exclude<DocAppType, 'home'>;

export interface OpenDocumentTab {
  id: string;
  type: DocAppType;
  title: string;
  extension?: string;
  closable: boolean;
  dirty: boolean;
  lastModified?: number;
  fileSize?: number;
  /** Chromium File System Access API handle for true Ctrl+S in-place overwrite */
  fileHandle?: FileSystemFileHandle;
  /** Raw bytes kept locally in browser memory / OPFS */
  buffer?: ArrayBuffer;
  /** OPFS draft recovery key */
  draftKey?: string;
}

export interface RecentLocalFile {
  id: string;
  name: string;
  type: EditableDocType;
  extension: string;
  size: number;
  lastOpened: number;
  updatedAt?: number;
  pinned?: boolean;
  hasLocalCopy?: boolean;
  unsaved?: boolean;
  fileHandle?: FileSystemFileHandle;
}

export interface RuntimeAssetsStatus {
  checked: boolean;
  onlyofficeReady: boolean;
  x2tReady: boolean;
  onlyofficeBaseUrl: string;
  x2tBaseUrl: string;
}

export interface LocalFontSummary {
  supported: boolean;
  permissionGranted: boolean;
  familyCount: number;
  sampleFamilies: string[];
}

declare global {
  interface Window {
    launchQueue?: {
      setConsumer(consumer: (launchParams: { files: FileSystemFileHandle[] }) => void): void;
    };
    queryLocalFonts?: () => Promise<Array<{ family: string; fullName: string; postscriptName: string }>>;
    showOpenFilePicker?: (options?: {
      multiple?: boolean;
      types?: Array<{ description?: string; accept: Record<string, string[]> }>;
    }) => Promise<FileSystemFileHandle[]>;
    showSaveFilePicker?: (options?: {
      suggestedName?: string;
      types?: Array<{ description?: string; accept: Record<string, string[]> }>;
    }) => Promise<FileSystemFileHandle>;
    DocsAPI?: {
      DocEditor: new (placeholderId: string, config: Record<string, unknown>) => {
        destroyEditor?: () => void;
        downloadAs?: (format?: string) => void;
      };
    };
  }
}
