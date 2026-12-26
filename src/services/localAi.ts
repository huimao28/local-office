/**
 * Chrome Built-in AI (Gemini Nano) 100% On-Device Offline Assistant Service.
 * Works natively on Googlebook, Chromebook Plus, and Desktop Chrome with
 * Built-in AI enabled — strictly zero external network requests.
 */

export type OfflineAiAvailability =
  | 'available'
  | 'downloadable'
  | 'downloading'
  | 'unavailable';

export interface LocalAiCapabilityReport {
  supported: boolean;
  availability: OfflineAiAvailability;
  apis: {
    prompt: boolean;
    summarizer: boolean;
    rewriter: boolean;
    writer: boolean;
  };
  reason: string;
}

export type OfflineAiPresetId = 'polish' | 'summarize' | 'expand' | 'translate' | 'formula';

export interface OfflineAiPreset {
  id: OfflineAiPresetId;
  label: string;
  placeholder: string;
  systemPrompt: string;
}

export const OFFLINE_AI_PRESETS: OfflineAiPreset[] = [
  {
    id: 'polish',
    label: '润色改写',
    placeholder: '粘贴需要润色的段落（可从编辑器复制后粘贴，结果一键回拷）...',
    systemPrompt:
      '你是一名专业的中文与英文办公文档编辑。请将用户提供的文本润色得更清晰、专业、简洁，保留原意，不要添加无关解释，直接输出润色后的内容。',
  },
  {
    id: 'summarize',
    label: '提炼摘要',
    placeholder: '粘贴长段落、会议记录或文档草稿，自动提炼核心要点与行动项...',
    systemPrompt:
      '你是一名高效办公助手。请将用户提供的文档内容提炼为结构化要点（3-5条）及明确行动项，语言精炼。',
  },
  {
    id: 'expand',
    label: '大纲扩写',
    placeholder: '输入几句提纲或 PPT 要点，自动扩写为正式文档段落...',
    systemPrompt:
      '你是一名办公写作助手。请根据用户给出的提纲要点，扩写为逻辑连贯、适合放入 Word 或 PPT 的正式专业表述。',
  },
  {
    id: 'translate',
    label: '中英互译',
    placeholder: '输入中文自动译为地道商务英文，输入英文自动译为流畅中文...',
    systemPrompt:
      '你是一名专业双语翻译。若输入主要为中文，请翻译为自然地道的商务英文；若主要为英文，请翻译为流畅准确的中文。只输出译文。',
  },
  {
    id: 'formula',
    label: 'Excel 公式',
    placeholder: '用自然语言描述计算需求，例如：统计 A2:A50 中大于 1000 且状态为已完成的金额总和...',
    systemPrompt:
      '你是 Excel / ONLYOFFICE 表格公式专家。根据用户描述给出标准的 Excel 公式（以 = 开头），并用 1-2 句简要解释参数含义。',
  },
];

interface PromptSession {
  prompt: (input: string) => Promise<string>;
  promptStreaming?: (input: string) => AsyncIterable<string>;
  destroy?: () => void;
}

interface LanguageModelStatic {
  availability?: (options?: Record<string, unknown>) => Promise<string>;
  capabilities?: () => Promise<{ available?: string }>;
  create: (options?: {
    systemPrompt?: string;
    initialPrompts?: Array<{ role: 'system' | 'user' | 'assistant'; content: string }>;
  }) => Promise<PromptSession>;
}

interface BuiltInAiWindow extends Window {
  LanguageModel?: LanguageModelStatic;
  Summarizer?: unknown;
  Rewriter?: unknown;
  Writer?: unknown;
  ai?: {
    languageModel?: LanguageModelStatic;
    summarizer?: unknown;
    rewriter?: unknown;
    writer?: unknown;
  };
}

function getPromptApi(): LanguageModelStatic | null {
  if (typeof window === 'undefined') return null;
  const w = window as unknown as BuiltInAiWindow;
  return w.LanguageModel ?? w.ai?.languageModel ?? null;
}

function normalizeAvailability(raw: string | undefined): OfflineAiAvailability {
  if (!raw) return 'unavailable';
  const v = raw.toLowerCase();
  if (v === 'available' || v === 'readily') return 'available';
  if (v === 'downloadable' || v === 'after-download') return 'downloadable';
  if (v === 'downloading') return 'downloading';
  return 'unavailable';
}

export async function probeLocalAiCapabilities(): Promise<LocalAiCapabilityReport> {
  if (typeof window === 'undefined') {
    return {
      supported: false,
      availability: 'unavailable',
      apis: { prompt: false, summarizer: false, rewriter: false, writer: false },
      reason: '当前处于非浏览器环境。',
    };
  }

  const w = window as unknown as BuiltInAiWindow;
  const promptApi = getPromptApi();
  const apis = {
    prompt: Boolean(promptApi),
    summarizer: Boolean(w.Summarizer || w.ai?.summarizer),
    rewriter: Boolean(w.Rewriter || w.ai?.rewriter),
    writer: Boolean(w.Writer || w.ai?.writer),
  };

  if (!promptApi) {
    return {
      supported: false,
      availability: 'unavailable',
      apis,
      reason:
        '当前浏览器尚未开启 Chrome Built-in AI（Prompt API / Gemini Nano）。请在 Googlebook / Chromebook Plus / Chrome 桌面版中启用端侧 AI 标志，本功能全程不连接任何云端模型。',
    };
  }

  try {
    let rawStatus: string | undefined;
    if (typeof promptApi.availability === 'function') {
      rawStatus = await promptApi.availability();
    } else if (typeof promptApi.capabilities === 'function') {
      const caps = await promptApi.capabilities();
      rawStatus = caps?.available;
    }

    const availability = normalizeAvailability(rawStatus);
    const reasonMap: Record<OfflineAiAvailability, string> = {
      available: '本机端侧 Gemini Nano 已就绪，可 100% 离线运行写作与公式辅助。',
      downloadable: '设备支持端侧 Gemini Nano，首次调用将由浏览器自动下载本地模型权重。',
      downloading: '浏览器正在后台下载端侧 Gemini Nano 模型权重，请稍候片刻。',
      unavailable: '浏览器检测到 API，但当前硬件或系统策略暂不可用端侧模型。',
    };

    return {
      supported: availability !== 'unavailable',
      availability,
      apis,
      reason: reasonMap[availability],
    };
  } catch (err) {
    return {
      supported: false,
      availability: 'unavailable',
      apis,
      reason: `检测端侧 AI 状态失败：${err instanceof Error ? err.message : String(err)}`,
    };
  }
}

export async function runOfflineAiTask(params: {
  presetId: OfflineAiPresetId;
  input: string;
  onChunk?: (accumulatedText: string) => void;
}): Promise<string> {
  const promptApi = getPromptApi();
  if (!promptApi) {
    throw new Error('当前浏览器未启用 Chrome Built-in AI（Gemini Nano），无法执行端侧推理。');
  }

  const preset =
    OFFLINE_AI_PRESETS.find((p) => p.id === params.presetId) ?? OFFLINE_AI_PRESETS[0];

  const session = await promptApi.create({
    systemPrompt: preset.systemPrompt,
    initialPrompts: [{ role: 'system', content: preset.systemPrompt }],
  });

  try {
    if (typeof session.promptStreaming === 'function') {
      const stream = session.promptStreaming(params.input);
      let full = '';
      for await (const chunk of stream) {
        // Handle both incremental delta chunks and cumulative snapshot chunks across Chrome versions
        full = chunk.startsWith(full) && full.length > 0 ? chunk : full + chunk;
        params.onChunk?.(full);
      }
      return full.trim();
    }

    const result = await session.prompt(params.input);
    params.onChunk?.(result);
    return result.trim();
  } finally {
    session.destroy?.();
  }
}
