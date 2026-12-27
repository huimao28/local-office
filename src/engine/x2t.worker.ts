/// <reference lib="webworker" />

import {
  AvsFileType,
  extensionToAvsFormat,
  extensionToBinFormat,
  type X2tConvertRequest,
  type X2tConvertResponse,
} from './types';

interface EmscriptenFS {
  mkdir(path: string): void;
  writeFile(path: string, data: string | Uint8Array): void;
  readFile(path: string, opts?: { encoding?: 'binary' }): Uint8Array;
  readdir(path: string): string[];
  unlink(path: string): void;
  analyzePath(path: string): { exists: boolean };
}

interface X2tModule {
  calledRun?: boolean;
  onRuntimeInitialized?: () => void;
  FS: EmscriptenFS;
  ccall: (
    ident: string,
    returnType: string | string[] | null,
    argTypes: string[],
    args: unknown[],
  ) => unknown;
}

type WorkerInitMessage = { type: 'init'; baseUrl: string };
type WorkerConvertMessage = { type: 'convert'; payload: X2tConvertRequest };

let x2tBaseUrl = `${self.location.origin}/vendor/x2t/`;
let x2tModule: X2tModule | null = null;
let initPromise: Promise<void> | null = null;

async function ensureX2tInitialized(): Promise<X2tModule> {
  if (x2tModule) return x2tModule;
  if (!initPromise) {
    initPromise = (async () => {
      const normalized = x2tBaseUrl.endsWith('/') ? x2tBaseUrl : `${x2tBaseUrl}/`;
      const scriptUrl = `${normalized}x2t.js`;

      // Emscripten x2t.js uses __filename to resolve x2t.wasm in the same folder
      Object.assign(self, {
        __filename: normalized,
      });

      importScripts(scriptUrl);

      const mod = (self as unknown as { Module?: X2tModule }).Module;
      if (!mod) throw new Error('x2t Module 初始化失败');

      if (!mod.calledRun) {
        await new Promise<void>((resolve, reject) => {
          const timer = setTimeout(
            () => reject(new Error('x2t-wasm 运行时初始化超时，请刷新重试')),
            90_000,
          );
          mod.onRuntimeInitialized = () => {
            clearTimeout(timer);
            resolve();
          };
        });
      }

      for (const dir of ['/working', '/working/media', '/working/fonts', '/working/themes']) {
        try {
          if (!mod.FS.analyzePath(dir).exists) {
            mod.FS.mkdir(dir);
          }
        } catch {
          // Directory already exists
        }
      }
      x2tModule = mod;
    })().catch((err) => {
      initPromise = null;
      throw err;
    });
  }
  await initPromise;
  if (!x2tModule) throw new Error('x2t-wasm 未就绪');
  return x2tModule;
}

function safeUnlink(fs: EmscriptenFS, path: string): void {
  try {
    if (fs.analyzePath(path).exists) fs.unlink(path);
  } catch {
    // ignore cleanup error
  }
}

function clearMedia(fs: EmscriptenFS): void {
  try {
    for (const entry of fs.readdir('/working/media')) {
      if (entry !== '.' && entry !== '..') {
        safeUnlink(fs, `/working/media/${entry}`);
      }
    }
  } catch {
    // ignore
  }
}

async function runConvert(req: X2tConvertRequest): Promise<X2tConvertResponse> {
  const mod = await ensureX2tInitialized();
  const fs = mod.FS;

  const isToBin = req.direction === 'to-bin';
  const isToPdf = req.direction === 'to-pdf';

  const fileFrom = isToBin ? `/working/input.${req.inputExt}` : '/working/Editor.bin';
  const fileTo = isToBin
    ? '/working/Editor.bin'
    : isToPdf
      ? '/working/output.pdf'
      : `/working/output.${req.outputExt}`;

  const formatFrom = isToBin
    ? extensionToAvsFormat(req.inputExt)
    : extensionToBinFormat(req.inputExt);

  const formatTo = isToBin
    ? extensionToBinFormat(req.inputExt)
    : isToPdf
      ? AvsFileType.PDF
      : extensionToAvsFormat(req.outputExt);

  const xml = `<?xml version="1.0" encoding="utf-8"?>
<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema">
  <m_sFileFrom>${fileFrom}</m_sFileFrom>
  <m_sThemeDir>/working/themes</m_sThemeDir>
  <m_sFileTo>${fileTo}</m_sFileTo>
  <m_nFormatFrom>${formatFrom}</m_nFormatFrom>
  <m_nFormatTo>${formatTo}</m_nFormatTo>
  <m_sFontDir>/working/fonts/</m_sFontDir>
</TaskQueueDataConvert>`;

  const xmlPath = '/working/params.xml';
  clearMedia(fs);
  safeUnlink(fs, fileTo);
  fs.writeFile(xmlPath, xml);
  fs.writeFile(fileFrom, new Uint8Array(req.data));
  if (req.media) {
    for (const [relPath, buf] of Object.entries(req.media)) {
      const normalized = relPath.startsWith('media/')
        ? `/working/${relPath}`
        : `/working/media/${relPath}`;
      try {
        fs.writeFile(normalized, new Uint8Array(buf));
      } catch {
        // ignore invalid media path
      }
    }
  }

  try {
    try {
      mod.ccall('main1', 'number', ['string'], [xmlPath]);
    } catch (ccallErr) {
      console.error('[x2t.worker] ccall error:', ccallErr);
    }

    if (!fs.analyzePath(fileTo).exists) {
      return { id: req.id, ok: false, error: `x2t 未能生成输出文件 (${fileTo})` };
    }

    const outBytes = fs.readFile(fileTo, { encoding: 'binary' });
    if (!outBytes || outBytes.byteLength === 0) {
      return { id: req.id, ok: false, error: `x2t 输出文件为空 (${fileTo})` };
    }

    const outCopy = new Uint8Array(outBytes.byteLength);
    outCopy.set(outBytes);

    const media: Record<string, ArrayBuffer> = {};
    for (const entry of fs.readdir('/working/media')) {
      if (entry === '.' || entry === '..') continue;
      const bytes = fs.readFile(`/working/media/${entry}`, { encoding: 'binary' });
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      media[entry] = copy.buffer;
    }

    return {
      id: req.id,
      ok: true,
      data: outCopy.buffer,
      media,
    };
  } finally {
    safeUnlink(fs, xmlPath);
    safeUnlink(fs, fileFrom);
    safeUnlink(fs, fileTo);
    clearMedia(fs);
  }
}

self.onmessage = async (event: MessageEvent<WorkerInitMessage | WorkerConvertMessage>) => {
  const msg = event.data;
  if (msg.type === 'init') {
    x2tBaseUrl = msg.baseUrl;
    // Pre-warm x2t-wasm immediately on worker init
    ensureX2tInitialized().catch((err) => {
      console.error('[x2t.worker] pre-warm failed:', err);
    });
    return;
  }
  if (msg.type === 'convert') {
    try {
      const result = await runConvert(msg.payload);
      const transfer: Transferable[] = [];
      if (result.data) transfer.push(result.data);
      if (result.media) {
        for (const buf of Object.values(result.media)) transfer.push(buf);
      }
      self.postMessage(result, transfer);
    } catch (err) {
      self.postMessage({
        id: msg.payload.id,
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      } satisfies X2tConvertResponse);
    }
  }
};
