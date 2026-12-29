import { afterEach, describe, expect, it, vi } from 'vitest';
import { createBlankDocx, createBlankPptx, createBlankXlsx } from '../src/engine/blankOoxml';
import { createTemplateBuffer, OFFICE_TEMPLATES } from '../src/engine/templates';
import { AscSaveTypes, LocalDocumentServer } from '../src/engine/localDocumentServer';
import { x2tClient } from '../src/engine/x2tClient';
import { AvsFileType, extensionToAvsFormat, extensionToBinFormat } from '../src/engine/types';
import { MockSocket } from '../src/engine/mockSocket';
import { detectDocType } from '../src/services/fileSystem';
import {
  fetchProviderModels,
  probeLocalAiCapabilities,
  resolveAiEndpoint,
  resolveModelsEndpoint,
  runByokAiTask,
  type ByokProviderProfile,
} from '../src/services/localAi';

afterEach(() => {
  vi.restoreAllMocks();
});

describe('blankOoxml ZIP generator', () => {
  it('generates valid ZIP headers and required OOXML entries for docx/xlsx/pptx', () => {
    const cases: Array<[string, ArrayBuffer, string]> = [
      ['docx', createBlankDocx(), 'word/document.xml'],
      ['xlsx', createBlankXlsx(), 'xl/workbook.xml'],
      ['pptx', createBlankPptx(), 'ppt/presentation.xml'],
    ];

    for (const [, buf, expectedPart] of cases) {
      const bytes = new Uint8Array(buf);
      // Local file header magic: PK\x03\x04
      expect(bytes[0]).toBe(0x50);
      expect(bytes[1]).toBe(0x4b);
      expect(bytes[2]).toBe(0x03);
      expect(bytes[3]).toBe(0x04);

      const text = new TextDecoder().decode(bytes);
      expect(text).toContain('[Content_Types].xml');
      expect(text).toContain('_rels/.rels');
      expect(text).toContain(expectedPart);
    }
  });
});

describe('OOXML local templates', () => {
  it('generates 6 valid OOXML template binaries with real Excel formulas and multi-slide PPTX', () => {
    expect(OFFICE_TEMPLATES).toHaveLength(6);

    for (const tpl of OFFICE_TEMPLATES) {
      const buf = createTemplateBuffer(tpl.id);
      expect(buf).not.toBeNull();
      const bytes = new Uint8Array(buf!);
      expect(bytes[0]).toBe(0x50);
      expect(bytes[1]).toBe(0x4b);
      expect(bytes[2]).toBe(0x03);
      expect(bytes[3]).toBe(0x04);

      const text = new TextDecoder().decode(bytes);
      expect(text).toContain('[Content_Types].xml');
      expect(text).toContain('_rels/.rels');

      if (tpl.id === 'monthly-budget') {
        expect(text).toContain('<f>SUM(B2:B6)</f>');
        expect(text).toContain('<f>B2-C2</f>');
      }
      if (tpl.id === 'project-tracker') {
        expect(text).toContain('<f>AVERAGE(E2:E6)</f>');
      }
      if (tpl.id === 'pitch-deck') {
        expect(text).toContain('ppt/slides/slide1.xml');
        expect(text).toContain('ppt/slides/slide2.xml');
        expect(text).toContain('ppt/slides/slide3.xml');
      }
    }

    expect(createTemplateBuffer('unknown-template')).toBeNull();
  });
});

describe('AVS format & file type detection', () => {
  it('maps common Office extensions accurately', () => {
    expect(extensionToAvsFormat('docx')).toBe(AvsFileType.DOCX);
    expect(extensionToAvsFormat('xlsx')).toBe(AvsFileType.XLSX);
    expect(extensionToAvsFormat('pptx')).toBe(AvsFileType.PPTX);
    expect(extensionToAvsFormat('csv')).toBe(AvsFileType.CSV);
    expect(extensionToBinFormat('xlsx')).toBe(AvsFileType.XLSY_BIN);
    expect(extensionToBinFormat('pptx')).toBe(AvsFileType.PPTY_BIN);
    expect(extensionToBinFormat('docx')).toBe(AvsFileType.DOCY_BIN);

    expect(detectDocType('report.DOCX')).toEqual({ type: 'word', extension: 'docx' });
    expect(detectDocType('budget.xlsx')).toEqual({ type: 'excel', extension: 'xlsx' });
    expect(detectDocType('deck.pptx')).toEqual({ type: 'ppt', extension: 'pptx' });
    expect(detectDocType('contract.pdf')).toEqual({ type: 'pdf', extension: 'pdf' });
  });
});

describe('MockSocket in-memory bridge', () => {
  it('connects and routes bidirectional client/server messages', async () => {
    let connected = false;
    const receivedOnServer: unknown[] = [];
    const receivedOnClient: unknown[] = [];

    const socket = new MockSocket((s) => {
      s.server.on('message', (payload) => {
        receivedOnServer.push(payload);
        s.server.emit('message', { type: 'saveLock', saveLock: false });
      });
    });

    socket.on('connect', () => {
      connected = true;
    });
    socket.on('message', (payload) => {
      receivedOnClient.push(payload);
    });

    await new Promise((r) => setTimeout(r, 10));
    expect(connected).toBe(true);

    socket.emit('message', { type: 'isSaveLock' });
    expect(receivedOnServer).toEqual([{ type: 'isSaveLock' }]);
    expect(receivedOnClient).toEqual([{ type: 'saveLock', saveLock: false }]);
  });
});

describe('LocalDocumentServer chunked downloadas & upload protocol', () => {
  it('reassembles PartStart -> Part -> Complete chunks, passes media to x2t, and emits documentOpen ack', async () => {
    vi.useFakeTimers();
    try {
      const convertedOutput = new TextEncoder().encode('CONVERTED_DOCX_BYTES').buffer;
      const convertSpy = vi.spyOn(x2tClient, 'convert').mockResolvedValue({
        id: 'mock-1',
        ok: true,
        data: convertedOutput,
      });

      const savedPayloads: Array<{ bytes: Uint8Array; ext: string; isPrint: boolean }> = [];
      const server = new LocalDocumentServer({
        docKey: 'doc-test-key',
        title: '测试文档.docx',
        fileType: 'docx',
        initialBuffer: new Uint8Array([1, 2, 3]).buffer,
        skipInitialConvert: true,
        callbacks: {
          onSaveConverted: (data, ext, isPrint) => {
            savedPayloads.push({ bytes: new Uint8Array(data), ext, isPrint });
          },
        },
      });

      const ioFactory = server.getIoFactory();
      const clientSocket = ioFactory();
      const wsMessages: Array<Record<string, unknown>> = [];
      clientSocket.on('message', (payload) => {
        wsMessages.push(payload as Record<string, unknown>);
      });

      // 1. Upload an inline image via /upload/<docKey>
      const uploadReq = new Request('http://localhost/upload/doc-test-key', {
        method: 'POST',
        body: new Uint8Array([0x89, 0x50, 0x4e, 0x47]),
      });
      const uploadRes = await server.handleRequest(uploadReq);
      expect(uploadRes).not.toBeNull();
      const uploadJson = (await uploadRes!.json()) as Record<string, string>;
      const uploadedMediaKeys = Object.keys(uploadJson);
      expect(uploadedMediaKeys).toHaveLength(1);
      expect(uploadedMediaKeys[0]).toMatch(/^media\/image-.*\.png$/);

      // 2. Send 3 chunked /downloadas/<docKey> parts: PartStart -> Part -> Complete
      const mkCmdUrl = (savetype: number) =>
        `http://localhost/downloadas/doc-test-key?cmd=${encodeURIComponent(
          JSON.stringify({ c: 'save', savetype, title: '测试文档.docx' }),
        )}`;

      const r1 = await server.handleRequest(
        new Request(mkCmdUrl(AscSaveTypes.PartStart), {
          method: 'POST',
          body: new Uint8Array([10, 20]),
        }),
      );
      expect(await r1!.json()).toMatchObject({ status: 'ok', type: 'save' });
      expect(convertSpy).not.toHaveBeenCalled();

      const r2 = await server.handleRequest(
        new Request(mkCmdUrl(AscSaveTypes.Part), {
          method: 'POST',
          body: new Uint8Array([30, 40]),
        }),
      );
      expect(await r2!.json()).toMatchObject({ status: 'ok', type: 'save' });
      expect(convertSpy).not.toHaveBeenCalled();

      const r3 = await server.handleRequest(
        new Request(mkCmdUrl(AscSaveTypes.Complete), {
          method: 'POST',
          body: new Uint8Array([50, 60]),
        }),
      );
      expect(await r3!.json()).toMatchObject({ status: 'ok', type: 'save' });

      expect(convertSpy).toHaveBeenCalledTimes(1);
      const convertArg = convertSpy.mock.calls[0][0];
      expect(Array.from(new Uint8Array(convertArg.data))).toEqual([10, 20, 30, 40, 50, 60]);
      expect(convertArg.outputExt).toBe('docx');
      expect(convertArg.direction).toBe('from-bin');
      expect(Object.keys(convertArg.media ?? {})).toEqual(uploadedMediaKeys);

      expect(savedPayloads).toHaveLength(1);
      expect(savedPayloads[0].ext).toBe('docx');
      expect(savedPayloads[0].isPrint).toBe(false);
      expect(new TextDecoder().decode(savedPayloads[0].bytes)).toBe('CONVERTED_DOCX_BYTES');

      // 3. Advance timer so WebSocket documentOpen ack arrives
      vi.advanceTimersByTime(100);
      expect(wsMessages).toContainEqual({
        type: 'documentOpen',
        data: {
          type: 'save',
          status: 'ok',
          data: 'data:,',
          filetype: 'docx',
        },
      });

      server.destroy();
    } finally {
      vi.useRealTimers();
    }
  });
});

describe('Chrome Built-in AI capability probe', () => {
  it('gracefully reports unavailable in non-browser Node environment', async () => {
    const report = await probeLocalAiCapabilities();
    expect(report.supported).toBe(false);
    expect(report.availability).toBe('unavailable');
    expect(report.apis.prompt).toBe(false);
  });
});

describe('BYOK OpenAI-compatible AI client (wechat-notify-evo parity)', () => {
  it('resolves Chat Completions, Responses, and /models endpoints accurately', () => {
    expect(resolveAiEndpoint('https://api.openai.com/', true, 'responses')).toBe(
      'https://api.openai.com/v1/responses',
    );
    expect(resolveAiEndpoint('https://api.deepseek.com', false, 'chat_completions')).toBe(
      'https://api.deepseek.com/chat/completions',
    );
    expect(resolveAiEndpoint('https://openrouter.ai/api', true, 'chat_completions')).toBe(
      'https://openrouter.ai/api/v1/chat/completions',
    );
    expect(
      resolveAiEndpoint('https://custom.example.com/v1/chat/completions', true, 'responses'),
    ).toBe('https://custom.example.com/v1/chat/completions');

    expect(resolveModelsEndpoint('https://api.openai.com/v1/responses', true)).toBe(
      'https://api.openai.com/v1/models',
    );
    expect(resolveModelsEndpoint('https://api.deepseek.com', false)).toBe(
      'https://api.deepseek.com/models',
    );
  });

  it('fetches model IDs from /models and streams both Chat Completions and Responses SSE', async () => {
    const makeSseResponse = (chunks: string[]) => {
      const enc = new TextEncoder();
      const stream = new ReadableStream<Uint8Array>({
        start(controller) {
          for (const chunk of chunks) controller.enqueue(enc.encode(chunk));
          controller.close();
        },
      });
      return new Response(stream, {
        status: 200,
        headers: { 'Content-Type': 'text/event-stream; charset=utf-8' },
      });
    };

    const fetchSpy = vi
      .spyOn(globalThis, 'fetch')
      .mockResolvedValueOnce(
        Response.json({ data: [{ id: 'deepseek-chat' }, { id: 'deepseek-reasoner' }] }),
      )
      .mockResolvedValueOnce(
        makeSseResponse([
          'data: {"choices":[{"delta":{"content":"你好，"}}]}\n\n',
          'data: {"choices":[{"delta":{"content":"世界！"}}]}\n\n',
          'data: [DONE]\n\n',
        ]),
      )
      .mockResolvedValueOnce(
        makeSseResponse([
          'data: {"type":"response.output_text.delta","delta":"=SUM("}\n\n',
          'data: {"type":"response.output_text.delta","delta":"A1:A10)"}\n\n',
          'data: [DONE]\n\n',
        ]),
      );

    const deepseekProfile: ByokProviderProfile = {
      kind: 'deepseek',
      baseUrl: 'https://api.deepseek.com',
      apiKey: 'sk-test-key',
      model: 'deepseek-chat',
      apiMode: 'chat_completions',
      appendV1: false,
      remoteModels: [],
    };

    const models = await fetchProviderModels(deepseekProfile);
    expect(models).toEqual(['deepseek-chat', 'deepseek-reasoner']);

    const chatChunks: string[] = [];
    const chatOut = await runByokAiTask({
      profile: deepseekProfile,
      presetId: 'polish',
      input: '原始草稿',
      onChunk: (t) => chatChunks.push(t),
    });
    expect(chatOut).toBe('你好，世界！');
    expect(chatChunks).toEqual(['你好，', '你好，世界！']);

    const openaiProfile: ByokProviderProfile = {
      kind: 'openai',
      baseUrl: 'https://api.openai.com',
      apiKey: 'sk-test-openai',
      model: 'gpt-5-mini',
      apiMode: 'responses',
      appendV1: true,
      remoteModels: [],
    };

    const respOut = await runByokAiTask({
      profile: openaiProfile,
      presetId: 'formula',
      input: '求和 A1 到 A10',
    });
    expect(respOut).toBe('=SUM(A1:A10)');
    expect(fetchSpy).toHaveBeenCalledTimes(3);
  });
});

describe('Workspace store production defaults', () => {
  it('starts cleanly on Home without hardcoded fake demo tabs', async () => {
    const { useWorkspaceStore } = await import('../src/store/useWorkspaceStore');
    const state = useWorkspaceStore.getState();
    expect(state.tabs).toHaveLength(1);
    expect(state.tabs[0].id).toBe('home');
    expect(state.activeTabId).toBe('home');
  });
});
