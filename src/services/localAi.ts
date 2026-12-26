/**
 * Dual-mode AI Assistant Service for Huimao Docs:
 *  1. Chrome Built-in AI (Gemini Nano) — 100% offline on-device inference.
 *  2. BYOK OpenAI-compatible API — matches wechat-notify-evo's multi-provider design
 *     (OpenAI / DeepSeek / OpenRouter / Custom, Chat Completions & Responses APIs,
 *     auto `/v1` toggle, `/models` discovery, SSE streaming, localStorage-only storage).
 */

export type AiEngineMode = 'builtin' | 'byok';
export type AiProviderKind = 'openai' | 'deepseek' | 'openrouter' | 'custom';
export type AiApiMode = 'chat_completions' | 'responses';

export interface AiProviderPreset {
  kind: AiProviderKind;
  label: string;
  baseUrl: string;
  appendV1: boolean;
  defaultMode: AiApiMode;
  models: string[];
  placeholderBaseUrl: string;
}

export const AI_PROVIDER_PRESETS: AiProviderPreset[] = [
  {
    kind: 'openai',
    label: 'OpenAI',
    baseUrl: 'https://api.openai.com',
    appendV1: true,
    defaultMode: 'responses',
    models: ['gpt-5-mini', 'gpt-4.1-mini'],
    placeholderBaseUrl: 'https://api.openai.com',
  },
  {
    kind: 'deepseek',
    label: 'DeepSeek',
    baseUrl: 'https://api.deepseek.com',
    appendV1: false,
    defaultMode: 'chat_completions',
    models: ['deepseek-chat', 'deepseek-reasoner'],
    placeholderBaseUrl: 'https://api.deepseek.com',
  },
  {
    kind: 'openrouter',
    label: 'OpenRouter',
    baseUrl: 'https://openrouter.ai/api',
    appendV1: true,
    defaultMode: 'chat_completions',
    models: ['openai/gpt-5-mini', 'anthropic/claude-sonnet-4.5'],
    placeholderBaseUrl: 'https://openrouter.ai/api',
  },
  {
    kind: 'custom',
    label: '自定义',
    baseUrl: '',
    appendV1: true,
    defaultMode: 'chat_completions',
    models: [],
    placeholderBaseUrl: 'https://your-api.example.com 或 http://localhost:11434',
  },
];

export interface ByokProviderProfile {
  kind: AiProviderKind;
  baseUrl: string;
  apiKey: string;
  model: string;
  apiMode: AiApiMode;
  appendV1: boolean;
  remoteModels: string[];
}

export interface StoredAiSettings {
  engineMode: AiEngineMode;
  activeProvider: AiProviderKind;
  profiles: Record<AiProviderKind, ByokProviderProfile>;
}

const STORAGE_KEY = 'huimao_docs_ai_settings_v1';
const ENDPOINT_SUFFIXES = ['/chat/completions', '/responses'] as const;

export function createDefaultAiSettings(): StoredAiSettings {
  const profiles = {} as Record<AiProviderKind, ByokProviderProfile>;
  for (const preset of AI_PROVIDER_PRESETS) {
    profiles[preset.kind] = {
      kind: preset.kind,
      baseUrl: preset.baseUrl,
      apiKey: '',
      model: preset.models[0] ?? '',
      apiMode: preset.defaultMode,
      appendV1: preset.appendV1,
      remoteModels: [],
    };
  }
  return {
    engineMode: 'builtin',
    activeProvider: 'deepseek',
    profiles,
  };
}

export function loadAiSettings(): StoredAiSettings {
  const defaults = createDefaultAiSettings();
  if (typeof window === 'undefined' || !window.localStorage) return defaults;
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<StoredAiSettings>;
    const mergedProfiles = { ...defaults.profiles };
    if (parsed.profiles) {
      for (const preset of AI_PROVIDER_PRESETS) {
        const saved = parsed.profiles[preset.kind];
        if (saved && typeof saved === 'object') {
          mergedProfiles[preset.kind] = {
            ...defaults.profiles[preset.kind],
            ...saved,
            kind: preset.kind,
            remoteModels: Array.isArray(saved.remoteModels)
              ? saved.remoteModels.filter((m): m is string => typeof m === 'string')
              : [],
          };
        }
      }
    }
    return {
      engineMode: parsed.engineMode === 'byok' ? 'byok' : 'builtin',
      activeProvider:
        parsed.activeProvider && parsed.activeProvider in mergedProfiles
          ? parsed.activeProvider
          : defaults.activeProvider,
      profiles: mergedProfiles,
    };
  } catch {
    return defaults;
  }
}

export function saveAiSettings(settings: StoredAiSettings): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(settings));
  } catch {
    // Ignore quota/private-mode errors
  }
}

/**
 * Matches wechat-notify-evo's AiEndpointResolver.resolve().
 */
export function resolveAiEndpoint(
  base: string,
  appendV1: boolean,
  mode: AiApiMode,
): string {
  const root = base.trim().replace(/\/+$/, '');
  if (!root) return '';
  if (ENDPOINT_SUFFIXES.some((s) => root.endsWith(s))) {
    return root;
  }
  const versioned = appendV1 && !root.endsWith('/v1') ? `${root}/v1` : root;
  return `${versioned}/${mode === 'responses' ? 'responses' : 'chat/completions'}`;
}

/**
 * Matches wechat-notify-evo's AiEndpointResolver.modelsEndpoint().
 */
export function resolveModelsEndpoint(baseOrEndpoint: string, appendV1: boolean): string {
  let root = baseOrEndpoint.trim().replace(/\/+$/, '');
  if (!root) return '';
  for (const suffix of ENDPOINT_SUFFIXES) {
    if (root.endsWith(suffix)) {
      root = root.slice(0, -suffix.length);
      break;
    }
  }
  if (appendV1 && !root.endsWith('/v1')) {
    root = `${root}/v1`;
  }
  return `${root}/models`;
}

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
        '当前浏览器尚未开启 Chrome Built-in AI（Gemini Nano）。你可切换到上方「自有 API Key」模式接入 DeepSeek / OpenAI / OpenRouter 或自定义兼容端点。',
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
      unavailable: '浏览器检测到 API，但当前硬件暂不可用端侧模型，可切换至「自有 API Key」模式。',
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
    throw new Error('当前浏览器未启用 Chrome Built-in AI（Gemini Nano），可切换到「自有 API Key」模式。');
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

/**
 * Fetches available model IDs from GET /models (OpenAI-compatible), matching wechat-notify-evo.
 */
export async function fetchProviderModels(profile: ByokProviderProfile): Promise<string[]> {
  const url = resolveModelsEndpoint(profile.baseUrl, profile.appendV1);
  if (!url) throw new Error('请先填写有效的 Base URL');

  const headers: Record<string, string> = { Accept: 'application/json' };
  if (profile.apiKey.trim()) {
    headers.Authorization = `Bearer ${profile.apiKey.trim()}`;
  }

  const res = await fetch(url, { method: 'GET', headers });
  if (!res.ok) {
    throw new Error(`拉取模型列表失败（HTTP ${res.status}）`);
  }

  const json = (await res.json()) as { data?: Array<{ id?: string }> };
  if (!Array.isArray(json?.data)) {
    throw new Error('模型列表返回格式无效（缺少 data 数组）');
  }

  const ids = Array.from(
    new Set(
      json.data
        .map((item) => item?.id?.trim())
        .filter((id): id is string => Boolean(id)),
    ),
  );
  return ids;
}

function extractResponsesJsonText(parsed: Record<string, unknown>): string {
  if (typeof parsed.output_text === 'string' && parsed.output_text.trim()) {
    return parsed.output_text;
  }
  const output = parsed.output;
  if (Array.isArray(output)) {
    const parts: string[] = [];
    for (const item of output) {
      const content = (item as { content?: Array<{ text?: string }> })?.content;
      if (Array.isArray(content)) {
        for (const c of content) {
          if (typeof c?.text === 'string' && c.text) parts.push(c.text);
        }
      }
    }
    if (parts.length > 0) return parts.join('\n');
  }
  // Handle response.completed wrapper object
  if (parsed.response && typeof parsed.response === 'object') {
    return extractResponsesJsonText(parsed.response as Record<string, unknown>);
  }
  return '';
}

function extractChatJsonText(parsed: Record<string, unknown>): string {
  const choices = parsed.choices as Array<{ message?: { content?: string } }> | undefined;
  const content = choices?.[0]?.message?.content;
  return typeof content === 'string' ? content : '';
}

function extractSseDelta(payload: string, mode: AiApiMode): { delta: string; completed?: string } {
  try {
    const parsed = JSON.parse(payload) as Record<string, unknown>;
    if (mode === 'responses') {
      if (parsed.type === 'response.output_text.delta' && typeof parsed.delta === 'string') {
        return { delta: parsed.delta };
      }
      if (parsed.type === 'response.completed') {
        return { delta: '', completed: extractResponsesJsonText(parsed) };
      }
      return { delta: '' };
    }

    const choices = parsed.choices as Array<{ delta?: { content?: string } }> | undefined;
    const content = choices?.[0]?.delta?.content;
    return { delta: typeof content === 'string' ? content : '' };
  } catch {
    return { delta: '' };
  }
}

/**
 * Executes a BYOK OpenAI-compatible request (Chat Completions or Responses API)
 * directly from the browser with SSE streaming + non-stream JSON fallback.
 */
export async function runByokAiTask(params: {
  profile: ByokProviderProfile;
  presetId: OfflineAiPresetId;
  input: string;
  onChunk?: (accumulatedText: string) => void;
  signal?: AbortSignal;
}): Promise<string> {
  const { profile, presetId, input, onChunk, signal } = params;
  const endpoint = resolveAiEndpoint(profile.baseUrl, profile.appendV1, profile.apiMode);
  if (!endpoint) throw new Error('端点 Base URL 未配置');
  if (!profile.model.trim()) throw new Error('模型名称未配置');
  if (input.length > 50_000) throw new Error('请求内容超过 50,000 字符上限');

  const preset = OFFLINE_AI_PRESETS.find((p) => p.id === presetId) ?? OFFLINE_AI_PRESETS[0];

  const body =
    profile.apiMode === 'responses'
      ? {
          model: profile.model.trim(),
          stream: true,
          instructions: preset.systemPrompt,
          input: [{ role: 'user', content: input }],
        }
      : {
          model: profile.model.trim(),
          stream: true,
          temperature: 0.2,
          messages: [
            { role: 'system', content: preset.systemPrompt },
            { role: 'user', content: input },
          ],
        };

  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    Accept: 'text/event-stream, application/json',
  };
  if (profile.apiKey.trim()) {
    headers.Authorization = `Bearer ${profile.apiKey.trim()}`;
  }

  let res: Response;
  try {
    res = await fetch(endpoint, {
      method: 'POST',
      headers,
      body: JSON.stringify(body),
      signal,
    });
  } catch (err) {
    if ((err as DOMException)?.name === 'AbortError') {
      throw new Error('已取消生成');
    }
    throw new Error(
      `网络请求失败（若为跨域 CORS 限制，请确认目标端点支持浏览器直连或使用支持 CORS 的兼容网关）：${err instanceof Error ? err.message : String(err)}`,
    );
  }

  if (!res.ok) {
    let detail = '';
    try {
      const errText = await res.text();
      if (errText) detail = ` — ${errText.slice(0, 180)}`;
    } catch {
      // ignore
    }
    throw new Error(`服务返回 HTTP ${res.status}${detail}`);
  }

  const contentType = res.headers.get('content-type') || '';
  if (contentType.includes('text/event-stream') && res.body) {
    const reader = res.body.getReader();
    const decoder = new TextDecoder();
    let buffer = '';
    let accumulated = '';
    let completedFallback = '';

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });

      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() ?? '';

      for (const rawLine of lines) {
        const trimmed = rawLine.trim();
        if (!trimmed.startsWith('data:')) continue;
        const payload = trimmed.slice(5).trim();
        if (!payload || payload === '[DONE]') continue;
        const { delta, completed } = extractSseDelta(payload, profile.apiMode);
        if (delta) {
          accumulated += delta;
          onChunk?.(accumulated);
        } else if (completed) {
          completedFallback = completed;
        }
      }
    }

    const finalText = (accumulated || completedFallback).trim();
    if (!finalText) throw new Error('服务返回空回复');
    if (!accumulated && completedFallback) onChunk?.(finalText);
    return finalText;
  }

  const parsed = (await res.json()) as Record<string, unknown>;
  const text =
    profile.apiMode === 'responses'
      ? extractResponsesJsonText(parsed)
      : extractChatJsonText(parsed);
  if (!text.trim()) throw new Error('服务返回空回复或响应格式无法识别');
  onChunk?.(text.trim());
  return text.trim();
}
