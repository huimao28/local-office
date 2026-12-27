import { createMockIoFactory, type MockSocket } from './mockSocket';
import { x2tClient } from './x2tClient';

export const AscSaveTypes = {
  PartStart: 0,
  Part: 1,
  Complete: 2,
  CompleteAll: 3,
} as const;

export interface DownloadAsCommand {
  c?: string;
  savetype?: number;
  title?: string;
  format?: string;
  outputformat?: number;
  nobase64?: boolean;
}

export interface LocalServerCallbacks {
  onDirtyChange?: (dirty: boolean) => void;
  onSaveConverted?: (data: ArrayBuffer, extension: string, isPrint: boolean) => Promise<void> | void;
  onError?: (message: string) => void;
}

function mergeUint8Arrays(chunks: Uint8Array[]): ArrayBuffer {
  const total = chunks.reduce((sum, c) => sum + c.byteLength, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out.buffer;
}

/**
 * Pure browser-side DocumentServer shim for ONLYOFFICE 9.3.
 * Protocol-accurate implementation:
 *  - Socket.IO handshake (auth, authChanges, documentOpen, saveChanges, isSaveLock, getLock, rpc pathurls)
 *  - Media uploads (/upload/<key>) kept in memory & mapped to blob: URLs
 *  - Chunked Save / Download As / Print (/downloadas/<key>?cmd=...) reassembled across
 *    AscSaveTypes (PartStart/Part/Complete/CompleteAll), converted via x2t-wasm Worker,
 *    and acknowledged over WebSocket `documentOpen` so ONLYOFFICE exits its save spinner cleanly.
 */
export class LocalDocumentServer {
  public readonly docKey: string;
  public readonly title: string;
  public readonly fileType: string;

  private readonly sessionId = `sess-${Math.random().toString(36).slice(2, 10)}`;
  private readonly user = { id: 'local-user', name: '本地用户' };
  private fsMap = new Map<string, Uint8Array>();
  private urlsMap = new Map<string, string>();
  private changes: string[] = [];
  private syncChangesIndex = 0;
  private socket: MockSocket | null = null;
  private callbacks: LocalServerCallbacks;
  private loadPromise: Promise<void> | null = null;
  private expectPrintNext = false;

  private downloadId = '';
  private downloadParts: Uint8Array[] = [];

  constructor(params: {
    docKey: string;
    title: string;
    fileType: string;
    initialBuffer: ArrayBuffer;
    callbacks?: LocalServerCallbacks;
    skipInitialConvert?: boolean;
  }) {
    this.docKey = params.docKey;
    this.title = params.title;
    this.fileType = params.fileType.toLowerCase();
    this.callbacks = params.callbacks ?? {};
    if (!params.skipInitialConvert) {
      this.loadPromise = this.prepareInitialBinary(params.initialBuffer);
    } else {
      this.registerFile('Editor.bin', new Uint8Array(params.initialBuffer));
    }
  }

  public getIoFactory() {
    return createMockIoFactory((socket) => {
      this.socket = socket;
      socket.server.on('message', (msg: unknown) => {
        void this.handleSocketMessage(msg as Record<string, unknown>);
      });

      const buildVersion =
        (typeof window !== 'undefined' &&
          (window as unknown as { DocsAPI?: { DocEditor?: { version?: () => string } } })
            .DocsAPI?.DocEditor?.version?.()) ||
        '9.3.1';

      this.send({
        maxPayload: 100000000,
        pingInterval: 25000,
        pingTimeout: 20000,
        sid: this.sessionId,
        upgrades: [],
      });

      this.send({
        type: 'license',
        license: {
          type: 3,
          buildNumber: 1,
          buildVersion,
          light: false,
          mode: 0,
          rights: 1,
          protectionSupport: true,
          isAnonymousSupport: true,
          liveViewerSupport: true,
          branding: false,
          customization: true,
          advancedApi: false,
        },
      });
    });
  }

  public markNextExportAsPrint(): void {
    this.expectPrintNext = true;
  }

  public destroy(): void {
    this.socket?.disconnect();
    this.socket = null;
    for (const url of this.urlsMap.values()) {
      URL.revokeObjectURL(url);
    }
    this.urlsMap.clear();
    this.fsMap.clear();
    this.downloadParts = [];
  }

  private async prepareInitialBinary(inputBuffer: ArrayBuffer): Promise<void> {
    if (this.fileType === 'pdf') {
      this.registerFile('Editor.bin', new Uint8Array(inputBuffer), 'application/pdf');
      return;
    }

    const res = await x2tClient.convert({
      fileName: this.title,
      inputExt: this.fileType,
      outputExt: 'bin',
      data: inputBuffer,
      direction: 'to-bin',
    });

    if (!res.ok || !res.data) {
      throw new Error(res.error || 'x2t-wasm 解析初始文档失败');
    }

    this.registerFile('Editor.bin', new Uint8Array(res.data));
    if (res.media) {
      for (const [name, buf] of Object.entries(res.media)) {
        this.registerFile(`media/${name}`, new Uint8Array(buf));
      }
    }
  }

  private registerFile(path: string, bytes: Uint8Array, mime = 'application/octet-stream'): string {
    const oldUrl = this.urlsMap.get(path);
    if (oldUrl) URL.revokeObjectURL(oldUrl);
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const url = URL.createObjectURL(new Blob([copy], { type: mime }));
    this.fsMap.set(path, copy);
    this.urlsMap.set(path, url);
    return url;
  }

  private send(payload: Record<string, unknown>): void {
    this.socket?.server.emit('message', payload);
  }

  private async handleSocketMessage(msg: Record<string, unknown>): Promise<void> {
    const type = typeof msg?.type === 'string' ? msg.type : null;
    if (!type) return;

    switch (type) {
      case 'auth': {
        let loaded = true;
        try {
          if (this.loadPromise) await this.loadPromise;
        } catch (err) {
          loaded = false;
          this.callbacks.onError?.(err instanceof Error ? err.message : String(err));
        }

        const now = Date.now();
        this.send({
          type: 'authChanges',
          changes: (loaded ? this.changes : []).map((change) => ({
            docid: this.docKey,
            change: JSON.stringify(change),
            time: now,
            user: `${this.user.id}1`,
            useridoriginal: this.user.id,
          })),
        });

        this.send({
          type: 'auth',
          result: 1,
          sessionId: this.sessionId,
          participants: [
            {
              id: `${this.user.id}1`,
              idOriginal: this.user.id,
              username: this.user.name,
              indexUser: 1,
              view: false,
            },
          ],
          locks: [],
          indexUser: 1,
          buildVersion: '9.3.1',
          buildNumber: 1,
          licenseType: 3,
          editorType: 2,
          mode: 'edit',
          permissions: {
            comment: true,
            chat: false,
            download: true,
            edit: true,
            fillForms: true,
            modifyFilter: true,
            protect: true,
            print: true,
            review: true,
            copy: true,
          },
        });

        this.send({
          type: 'documentOpen',
          data: {
            type: 'open',
            status: 'ok',
            data: loaded ? Object.fromEntries(this.urlsMap) : { 'Editor.bin': '' },
          },
        });
        break;
      }

      case 'rpc': {
        const rpcData = msg.data as { type?: string; data?: string[] } | undefined;
        if (rpcData?.type === 'pathurls') {
          this.send({
            type: 'rpc',
            responseKey: msg.responseKey,
            data: {
              status: 'ok',
              data: (rpcData.data ?? []).map((p) => this.urlsMap.get(p) ?? p),
            },
          });
        }
        break;
      }

      case 'isSaveLock': {
        this.send({ type: 'saveLock', saveLock: false });
        break;
      }

      case 'saveChanges': {
        const incoming = msg.changes;
        if (Array.isArray(incoming)) {
          this.changes.push(...incoming.map((c) => String(c)));
        } else if (typeof incoming === 'string') {
          this.changes.push(incoming);
        }
        this.callbacks.onDirtyChange?.(true);

        if (msg.endSaveChanges === false) {
          this.send({ type: 'savePartChanges', changesIndex: -1, syncChangesIndex: -1 });
          break;
        }
        this.send({
          type: 'unSaveLock',
          index: -1,
          syncChangesIndex: ++this.syncChangesIndex,
          time: Date.now(),
        });
        break;
      }

      case 'getLock': {
        const block = String(msg.block ?? '');
        const lockObj = {
          [block]: { time: Date.now(), user: this.user.id, block },
        };
        this.send({ type: 'getLock', locks: lockObj });
        this.send({ type: 'releaseLock', locks: lockObj });
        break;
      }

      default:
        break;
    }
  }

  /**
   * HTTP middleware attached to both ProxyXMLHttpRequest and ProxyFetch inside the ONLYOFFICE iframe.
   */
  public async handleRequest(request: Request): Promise<Response | null> {
    const baseOrigin = typeof window !== 'undefined' ? window.location.origin : 'http://localhost';
    const url = new URL(request.url, baseOrigin);

    if (url.pathname.endsWith('/plugins.json')) {
      return Response.json({ pluginsData: [] });
    }

    if (url.pathname.includes(`/upload/${this.docKey}`)) {
      const bytes = new Uint8Array(await request.arrayBuffer());
      const filename = `image-${Date.now()}-${Math.random().toString(36).slice(2, 6)}.png`;
      const path = `media/${filename}`;
      const blobUrl = this.registerFile(path, bytes, 'image/png');
      return Response.json({ [path]: blobUrl });
    }

    if (url.pathname.includes(`/downloadas/${this.docKey}`)) {
      return await this.handleDownloadAs(url, request);
    }

    return null;
  }

  private async handleDownloadAs(url: URL, request: Request): Promise<Response> {
    let cmd: DownloadAsCommand = {};
    try {
      cmd = JSON.parse(url.searchParams.get('cmd') || '{}') as DownloadAsCommand;
    } catch {
      cmd = {};
    }

    const chunk = new Uint8Array(await request.arrayBuffer());
    const saveType = cmd.savetype ?? AscSaveTypes.CompleteAll;

    let shouldFinalize = false;
    switch (saveType) {
      case AscSaveTypes.PartStart:
        this.downloadId = `_${Math.round(Math.random() * 10000)}`;
        this.downloadParts = [chunk];
        break;
      case AscSaveTypes.Part:
        this.downloadParts.push(chunk);
        break;
      case AscSaveTypes.Complete:
        this.downloadParts.push(chunk);
        shouldFinalize = true;
        break;
      case AscSaveTypes.CompleteAll:
      default:
        this.downloadId = `_${Math.round(Math.random() * 10000)}`;
        this.downloadParts = [chunk];
        shouldFinalize = true;
        break;
    }

    if (!shouldFinalize) {
      return Response.json({
        status: 'ok',
        type: 'save',
        data: this.downloadId,
      });
    }

    const mergedBin = mergeUint8Arrays(this.downloadParts);
    this.downloadParts = [];

    const requestedExt = cmd.title?.includes('.')
      ? cmd.title.split('.').pop()?.toLowerCase()
      : undefined;
    const isPdf =
      this.expectPrintNext ||
      requestedExt === 'pdf' ||
      cmd.outputformat === 513 ||
      (cmd.c === 'savefromorigin' && cmd.format === 'pdf');
    const isPrint = this.expectPrintNext;
    this.expectPrintNext = false;

    const targetExt = isPdf ? 'pdf' : requestedExt || this.normalizeOutputExt(this.fileType);
    const mediaPayload: Record<string, ArrayBuffer> = {};
    for (const [k, v] of this.fsMap.entries()) {
      if (k.startsWith('media/')) {
        mediaPayload[k] = v.slice().buffer;
      }
    }

    let status: 'ok' | 'error' = 'ok';
    let printUrl: string | undefined;

    try {
      const res = await x2tClient.convert({
        fileName: this.title,
        inputExt: this.fileType,
        outputExt: targetExt,
        data: mergedBin,
        media: mediaPayload,
        direction: isPdf ? 'to-pdf' : 'from-bin',
      });

      if (!res.ok || !res.data) {
        status = 'error';
        this.callbacks.onError?.(res.error || 'x2t 导出转换失败');
      } else {
        const outCopy = res.data.slice(0);
        if (isPrint) {
          printUrl = URL.createObjectURL(new Blob([outCopy], { type: 'application/pdf' }));
        }
        await this.callbacks.onSaveConverted?.(outCopy, targetExt, isPrint);
      }
    } catch (err) {
      status = 'error';
      this.callbacks.onError?.(err instanceof Error ? err.message : String(err));
    }

    // Notify ONLYOFFICE editor over MockSocket so its Save/Download dialog resolves cleanly
    setTimeout(() => {
      this.send({
        type: 'documentOpen',
        data: {
          type: cmd.c || 'save',
          status,
          data: printUrl ?? 'data:,',
          filetype: targetExt,
        },
      });
    }, 60);

    return Response.json({
      status,
      type: 'save',
      data: this.downloadId,
    });
  }

  private normalizeOutputExt(ext: string): string {
    if (ext === 'doc') return 'docx';
    if (ext === 'xls') return 'xlsx';
    if (ext === 'ppt') return 'pptx';
    return ext || 'docx';
  }
}
