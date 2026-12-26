import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronUp,
  Copy,
  Cpu,
  Eye,
  EyeOff,
  KeyRound,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Square,
  Trash2,
  Wand2,
  X,
} from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import {
  AI_PROVIDER_PRESETS,
  OFFLINE_AI_PRESETS,
  fetchProviderModels,
  loadAiSettings,
  probeLocalAiCapabilities,
  resolveAiEndpoint,
  runByokAiTask,
  runOfflineAiTask,
  saveAiSettings,
  type AiApiMode,
  type AiEngineMode,
  type AiProviderKind,
  type ByokProviderProfile,
  type LocalAiCapabilityReport,
  type OfflineAiPresetId,
  type StoredAiSettings,
} from '@/services/localAi';

export function OfflineAiDrawer() {
  const { aiDrawerOpen, closeAiDrawer, showToast } = useWorkspaceStore();

  const [settings, setSettings] = useState<StoredAiSettings>(() => loadAiSettings());
  const [report, setReport] = useState<LocalAiCapabilityReport | null>(null);
  const [checking, setChecking] = useState(false);
  const [fetchingModels, setFetchingModels] = useState(false);
  const [showKey, setShowKey] = useState(false);
  const [configExpanded, setConfigExpanded] = useState(true);

  const [presetId, setPresetId] = useState<OfflineAiPresetId>('polish');
  const [input, setInput] = useState('');
  const [output, setOutput] = useState('');
  const [running, setRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);

  const abortRef = useRef<AbortController | null>(null);

  const activePreset =
    OFFLINE_AI_PRESETS.find((p) => p.id === presetId) ?? OFFLINE_AI_PRESETS[0];
  const providerPreset =
    AI_PROVIDER_PRESETS.find((p) => p.kind === settings.activeProvider) ?? AI_PROVIDER_PRESETS[0];
  const activeProfile = settings.profiles[settings.activeProvider];

  const resolvedEndpoint = useMemo(
    () => resolveAiEndpoint(activeProfile.baseUrl, activeProfile.appendV1, activeProfile.apiMode),
    [activeProfile.baseUrl, activeProfile.appendV1, activeProfile.apiMode],
  );

  const availableModels = useMemo(() => {
    const merged = [...providerPreset.models, ...activeProfile.remoteModels];
    return Array.from(new Set(merged.filter(Boolean)));
  }, [providerPreset.models, activeProfile.remoteModels]);

  const isLocalEndpoint =
    activeProfile.baseUrl.startsWith('http://localhost') ||
    activeProfile.baseUrl.startsWith('http://127.0.0.1');

  const byokReady = Boolean(
    resolvedEndpoint &&
      activeProfile.model.trim() &&
      (activeProfile.apiKey.trim() || (activeProfile.kind === 'custom' && isLocalEndpoint)),
  );

  const updateSettings = (updater: (prev: StoredAiSettings) => StoredAiSettings) => {
    setSettings((prev) => {
      const next = updater(prev);
      saveAiSettings(next);
      return next;
    });
  };

  const updateActiveProfile = (patch: Partial<ByokProviderProfile>) => {
    updateSettings((prev) => ({
      ...prev,
      profiles: {
        ...prev.profiles,
        [prev.activeProvider]: {
          ...prev.profiles[prev.activeProvider],
          ...patch,
        },
      },
    }));
  };

  const setEngineMode = (mode: AiEngineMode) => {
    setError(null);
    updateSettings((prev) => ({ ...prev, engineMode: mode }));
  };

  const selectProvider = (kind: AiProviderKind) => {
    setError(null);
    updateSettings((prev) => ({ ...prev, activeProvider: kind }));
  };

  const checkCapabilities = async () => {
    setChecking(true);
    try {
      const res = await probeLocalAiCapabilities();
      setReport(res);
    } finally {
      setChecking(false);
    }
  };

  useEffect(() => {
    if (aiDrawerOpen && !report) {
      void checkCapabilities();
    }
  }, [aiDrawerOpen, report]);

  useEffect(() => {
    // Collapse config panel automatically on open if user already configured BYOK
    if (aiDrawerOpen && settings.engineMode === 'byok' && byokReady) {
      setConfigExpanded(false);
    }
  }, [aiDrawerOpen]); // eslint-disable-line react-hooks/exhaustive-deps

  if (!aiDrawerOpen) return null;

  const handleFetchModels = async () => {
    if (fetchingModels) return;
    setFetchingModels(true);
    setError(null);
    try {
      const ids = await fetchProviderModels(activeProfile);
      updateActiveProfile({
        remoteModels: ids,
        model: activeProfile.model.trim() || ids[0] || '',
      });
      showToast(`已拉取 ${ids.length} 个可用模型`);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setFetchingModels(false);
    }
  };

  const handleRun = async () => {
    if (!input.trim() || running) return;
    setRunning(true);
    setError(null);
    setOutput('');

    const controller = new AbortController();
    abortRef.current = controller;

    try {
      if (settings.engineMode === 'builtin') {
        const finalResult = await runOfflineAiTask({
          presetId,
          input: input.trim(),
          onChunk: (text) => setOutput(text),
        });
        setOutput(finalResult);
      } else {
        const finalResult = await runByokAiTask({
          profile: activeProfile,
          presetId,
          input: input.trim(),
          onChunk: (text) => setOutput(text),
          signal: controller.signal,
        });
        setOutput(finalResult);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      abortRef.current = null;
      setRunning(false);
    }
  };

  const handleStop = () => {
    abortRef.current?.abort();
  };

  const handleCopyOutput = async () => {
    if (!output) return;
    try {
      await navigator.clipboard.writeText(output);
      setCopied(true);
      showToast('已复制 AI 结果，可直接 Ctrl+V 粘贴到文档');
      setTimeout(() => setCopied(false), 1800);
    } catch {
      showToast('复制失败，请手动选中结果文本复制');
    }
  };

  const canRun =
    Boolean(input.trim()) &&
    !running &&
    (settings.engineMode === 'builtin' ? Boolean(report?.supported) : byokReady);

  const builtinBadge =
    report?.availability === 'available'
      ? { bg: 'rgba(20, 150, 80, 0.14)', fg: '#148046', label: '端侧就绪 · 100% 离线' }
      : report?.availability === 'downloadable' || report?.availability === 'downloading'
        ? { bg: 'rgba(217, 119, 6, 0.14)', fg: '#B45309', label: '可下载端侧模型' }
        : {
            bg: 'var(--md-surface-container-high)',
            fg: 'var(--md-on-surface-variant)',
            label: '当前设备不支持',
          };

  return (
    <div
      className="fixed inset-0 z-50 flex justify-end bg-black/25 backdrop-blur-[2px]"
      onClick={closeAiDrawer}
    >
      <aside
        className="flex h-full w-full max-w-[440px] flex-col border-l shadow-2xl"
        style={{
          backgroundColor: 'var(--md-surface)',
          borderColor: 'var(--md-outline-variant)',
        }}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div
          className="flex items-center justify-between gap-3 border-b px-5 py-4"
          style={{
            backgroundColor: 'var(--md-surface-container-low)',
            borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
          }}
        >
          <div className="flex items-center gap-2.5">
            <div
              className="grid h-9 w-9 place-items-center rounded-2xl"
              style={{
                backgroundColor: 'var(--md-primary-container)',
                color: 'var(--md-on-primary-container)',
              }}
            >
              <Sparkles className="h-4.5 w-4.5" />
            </div>
            <div>
              <h2 className="text-[15px] font-extrabold tracking-tight">AI 写作与公式助手</h2>
              <p className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                {settings.engineMode === 'builtin'
                  ? '端侧 Built-in AI · Gemini Nano'
                  : `自有 API Key · ${providerPreset.label}`}
              </p>
            </div>
          </div>

          <button
            onClick={closeAiDrawer}
            aria-label="关闭 AI 助手"
            className="m3-spring grid h-8 w-8 cursor-pointer place-items-center rounded-full hover:opacity-80"
            style={{ backgroundColor: 'var(--md-surface-container-high)' }}
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex flex-1 flex-col gap-4 overflow-y-auto p-5">
          {/* Engine Mode Segmented Switch */}
          <div
            className="grid grid-cols-2 gap-1 rounded-full p-1"
            style={{ backgroundColor: 'var(--md-surface-container)' }}
          >
            <button
              onClick={() => setEngineMode('builtin')}
              className="m3-spring flex h-9 cursor-pointer items-center justify-center gap-1.5 rounded-full text-xs font-bold transition-all"
              style={{
                backgroundColor:
                  settings.engineMode === 'builtin'
                    ? 'var(--md-surface-container-lowest)'
                    : 'transparent',
                color:
                  settings.engineMode === 'builtin'
                    ? 'var(--md-primary)'
                    : 'var(--md-on-surface-variant)',
                boxShadow:
                  settings.engineMode === 'builtin' ? '0 1px 3px rgba(15,23,42,0.1)' : 'none',
              }}
            >
              <Cpu className="h-3.5 w-3.5" />
              端侧 Built-in AI
            </button>
            <button
              onClick={() => setEngineMode('byok')}
              className="m3-spring flex h-9 cursor-pointer items-center justify-center gap-1.5 rounded-full text-xs font-bold transition-all"
              style={{
                backgroundColor:
                  settings.engineMode === 'byok'
                    ? 'var(--md-surface-container-lowest)'
                    : 'transparent',
                color:
                  settings.engineMode === 'byok'
                    ? 'var(--md-primary)'
                    : 'var(--md-on-surface-variant)',
                boxShadow:
                  settings.engineMode === 'byok' ? '0 1px 3px rgba(15,23,42,0.1)' : 'none',
              }}
            >
              <KeyRound className="h-3.5 w-3.5" />
              自有 API Key
            </button>
          </div>

          {/* Mode 1: Chrome Built-in AI Status Card */}
          {settings.engineMode === 'builtin' && (
            <div
              className="flex flex-col gap-2 rounded-[20px] border p-3.5"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <Cpu className="h-4 w-4" style={{ color: 'var(--md-primary)' }} />
                  <span className="text-xs font-bold">本机端侧引擎状态</span>
                </div>
                <div className="flex items-center gap-1.5">
                  <span
                    className="rounded-full px-2.5 py-0.5 text-[10.5px] font-bold"
                    style={{ backgroundColor: builtinBadge.bg, color: builtinBadge.fg }}
                  >
                    {checking ? '检测中...' : builtinBadge.label}
                  </span>
                  <button
                    onClick={() => void checkCapabilities()}
                    title="重新检测端侧模型"
                    className="grid h-6 w-6 cursor-pointer place-items-center rounded-full hover:opacity-75"
                    style={{ color: 'var(--md-on-surface-variant)' }}
                  >
                    <RefreshCw className={`h-3.5 w-3.5 ${checking ? 'animate-spin' : ''}`} />
                  </button>
                </div>
              </div>

              <p
                className="text-xs leading-relaxed"
                style={{ color: 'var(--md-on-surface-variant)' }}
              >
                {report?.reason ?? '正在检测浏览器端侧 AI（Gemini Nano）...'}
              </p>

              {report && !report.supported && (
                <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                  <span className="text-[11px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                    Pixelbook Go 等机型推荐直接切换自有 API Key：
                  </span>
                  <button
                    onClick={() => setEngineMode('byok')}
                    className="cursor-pointer rounded-full px-3 py-1 text-[11px] font-bold"
                    style={{
                      backgroundColor: 'var(--md-primary-container)',
                      color: 'var(--md-on-primary-container)',
                    }}
                  >
                    切换到自有 API Key
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Mode 2: BYOK Multi-Provider Config Card (wechat-notify-evo compatible) */}
          {settings.engineMode === 'byok' && (
            <div
              className="flex flex-col gap-3 rounded-[20px] border p-3.5"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 60%, transparent)',
              }}
            >
              {/* Header + Collapse toggle */}
              <div className="flex items-center justify-between gap-2">
                <div className="flex min-w-0 items-center gap-2">
                  <KeyRound className="h-4 w-4 shrink-0" style={{ color: 'var(--md-primary)' }} />
                  <div className="min-w-0">
                    <div className="truncate text-xs font-bold">
                      {providerPreset.label} · {activeProfile.model || '未选模型'}
                    </div>
                    <div
                      className="truncate text-[10.5px]"
                      style={{ color: 'var(--md-on-surface-variant)' }}
                    >
                      {byokReady ? '已就绪（浏览器直连）' : '请填写 Base URL、API Key 与模型'}
                    </div>
                  </div>
                </div>
                <button
                  onClick={() => setConfigExpanded((v) => !v)}
                  className="inline-flex shrink-0 cursor-pointer items-center gap-1 rounded-full px-2.5 py-1 text-[11px] font-semibold"
                  style={{
                    backgroundColor: 'var(--md-surface-container-high)',
                    color: 'var(--md-on-surface-variant)',
                  }}
                >
                  {configExpanded ? '收起' : '配置'}
                  {configExpanded ? (
                    <ChevronUp className="h-3.5 w-3.5" />
                  ) : (
                    <ChevronDown className="h-3.5 w-3.5" />
                  )}
                </button>
              </div>

              {configExpanded && (
                <div className="flex flex-col gap-3 border-t pt-3" style={{ borderColor: 'color-mix(in srgb, var(--md-outline-variant) 45%, transparent)' }}>
                  {/* Provider Presets */}
                  <div className="flex flex-wrap gap-1.5">
                    {AI_PROVIDER_PRESETS.map((p) => {
                      const selected = p.kind === settings.activeProvider;
                      return (
                        <button
                          key={p.kind}
                          onClick={() => selectProvider(p.kind)}
                          className="m3-spring cursor-pointer px-2.5 py-1 text-[11.5px] font-semibold transition-all"
                          style={{
                            borderRadius: selected ? '10px' : '9999px',
                            backgroundColor: selected
                              ? 'var(--md-primary-container)'
                              : 'var(--md-surface-container-high)',
                            color: selected
                              ? 'var(--md-on-primary-container)'
                              : 'var(--md-on-surface-variant)',
                          }}
                        >
                          {p.label}
                        </button>
                      );
                    })}
                  </div>

                  {/* Base URL */}
                  <div className="flex flex-col gap-1">
                    <label className="text-[11px] font-bold" style={{ color: 'var(--md-on-surface-variant)' }}>
                      Base URL
                    </label>
                    <input
                      type="url"
                      value={activeProfile.baseUrl}
                      onChange={(e) => updateActiveProfile({ baseUrl: e.target.value })}
                      placeholder={providerPreset.placeholderBaseUrl}
                      className="h-9 w-full rounded-xl border px-3 text-xs outline-none"
                      style={{
                        backgroundColor: 'var(--md-surface)',
                        borderColor: 'var(--md-outline-variant)',
                      }}
                    />
                    {resolvedEndpoint && (
                      <span
                        className="truncate text-[10.5px]"
                        style={{ color: 'var(--md-on-surface-variant)' }}
                        title={resolvedEndpoint}
                      >
                        实际请求：{resolvedEndpoint}
                      </span>
                    )}
                  </div>

                  {/* API Key */}
                  <div className="flex flex-col gap-1">
                    <div className="flex items-center justify-between">
                      <label className="text-[11px] font-bold" style={{ color: 'var(--md-on-surface-variant)' }}>
                        API Key {activeProfile.kind === 'custom' && isLocalEndpoint ? '（本地服务可留空）' : ''}
                      </label>
                      {activeProfile.apiKey && (
                        <button
                          onClick={() => {
                            updateActiveProfile({ apiKey: '' });
                            showToast('已清除当前服务的本地 API Key');
                          }}
                          className="inline-flex cursor-pointer items-center gap-1 text-[10.5px] opacity-75 hover:opacity-100"
                          style={{ color: 'var(--md-on-surface-variant)' }}
                        >
                          <Trash2 className="h-3 w-3" />
                          清除 Key
                        </button>
                      )}
                    </div>
                    <div
                      className="flex h-9 items-center gap-1.5 rounded-xl border px-3"
                      style={{
                        backgroundColor: 'var(--md-surface)',
                        borderColor: 'var(--md-outline-variant)',
                      }}
                    >
                      <input
                        type={showKey ? 'text' : 'password'}
                        value={activeProfile.apiKey}
                        onChange={(e) => updateActiveProfile({ apiKey: e.target.value })}
                        placeholder="sk-..."
                        autoComplete="off"
                        className="w-full bg-transparent text-xs outline-none"
                      />
                      <button
                        type="button"
                        onClick={() => setShowKey((v) => !v)}
                        aria-label={showKey ? '隐藏 API Key' : '显示 API Key'}
                        className="cursor-pointer opacity-70 hover:opacity-100"
                      >
                        {showKey ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
                      </button>
                    </div>
                  </div>

                  {/* API Mode & appendV1 */}
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="inline-flex items-center gap-1 rounded-full p-0.5" style={{ backgroundColor: 'var(--md-surface-container)' }}>
                      {(
                        [
                          ['chat_completions', 'Chat Completions'],
                          ['responses', 'Responses'],
                        ] as Array<[AiApiMode, string]>
                      ).map(([modeKey, label]) => (
                        <button
                          key={modeKey}
                          onClick={() => updateActiveProfile({ apiMode: modeKey })}
                          className="cursor-pointer rounded-full px-2.5 py-1 text-[10.5px] font-semibold"
                          style={{
                            backgroundColor:
                              activeProfile.apiMode === modeKey
                                ? 'var(--md-surface-container-lowest)'
                                : 'transparent',
                            color:
                              activeProfile.apiMode === modeKey
                                ? 'var(--md-primary)'
                                : 'var(--md-on-surface-variant)',
                          }}
                        >
                          {label}
                        </button>
                      ))}
                    </div>

                    <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] font-medium select-none">
                      <input
                        type="checkbox"
                        checked={activeProfile.appendV1}
                        onChange={(e) => updateActiveProfile({ appendV1: e.target.checked })}
                      />
                      自动追加 /v1
                    </label>
                  </div>

                  {/* Model Input + Fetch Models */}
                  <div className="flex flex-col gap-1.5">
                    <div className="flex items-center justify-between">
                      <label className="text-[11px] font-bold" style={{ color: 'var(--md-on-surface-variant)' }}>
                        模型 ID
                      </label>
                      <button
                        onClick={() => void handleFetchModels()}
                        disabled={fetchingModels || !activeProfile.baseUrl.trim()}
                        className="inline-flex cursor-pointer items-center gap-1 text-[11px] font-bold disabled:opacity-50"
                        style={{ color: 'var(--md-primary)' }}
                      >
                        <RefreshCw className={`h-3 w-3 ${fetchingModels ? 'animate-spin' : ''}`} />
                        拉取模型列表
                      </button>
                    </div>
                    <input
                      type="text"
                      list="huimao-ai-models"
                      value={activeProfile.model}
                      onChange={(e) => updateActiveProfile({ model: e.target.value })}
                      placeholder="例如 deepseek-chat / gpt-5-mini"
                      className="h-9 w-full rounded-xl border px-3 text-xs outline-none"
                      style={{
                        backgroundColor: 'var(--md-surface)',
                        borderColor: 'var(--md-outline-variant)',
                      }}
                    />
                    <datalist id="huimao-ai-models">
                      {availableModels.map((m) => (
                        <option key={m} value={m} />
                      ))}
                    </datalist>

                    {availableModels.length > 0 && (
                      <div className="flex max-h-20 flex-wrap gap-1 overflow-y-auto pt-0.5">
                        {availableModels.slice(0, 12).map((m) => (
                          <button
                            key={m}
                            onClick={() => updateActiveProfile({ model: m })}
                            className="cursor-pointer rounded-full px-2 py-0.5 text-[10.5px] font-medium"
                            style={{
                              backgroundColor:
                                activeProfile.model === m
                                  ? 'var(--md-primary-container)'
                                  : 'var(--md-surface-container-high)',
                              color:
                                activeProfile.model === m
                                  ? 'var(--md-on-primary-container)'
                                  : 'var(--md-on-surface-variant)',
                            }}
                          >
                            {m}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Scenario Preset Pills */}
          <div>
            <div className="mb-2 text-xs font-bold" style={{ color: 'var(--md-on-surface-variant)' }}>
              选择办公场景
            </div>
            <div className="flex flex-wrap gap-1.5">
              {OFFLINE_AI_PRESETS.map((preset) => {
                const active = preset.id === presetId;
                return (
                  <button
                    key={preset.id}
                    onClick={() => setPresetId(preset.id)}
                    className="m3-spring cursor-pointer px-3 py-1.5 text-xs font-semibold transition-all active:scale-95"
                    style={{
                      borderRadius: active ? '12px' : '9999px',
                      backgroundColor: active
                        ? 'var(--md-primary-container)'
                        : 'var(--md-surface-container-high)',
                      color: active
                        ? 'var(--md-on-primary-container)'
                        : 'var(--md-on-surface-variant)',
                    }}
                  >
                    {preset.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Input */}
          <div className="flex flex-col gap-1.5">
            <label className="text-xs font-bold" style={{ color: 'var(--md-on-surface-variant)' }}>
              输入文本或需求
            </label>
            <textarea
              rows={5}
              value={input}
              onChange={(e) => setInput(e.target.value)}
              placeholder={activePreset.placeholder}
              className="w-full resize-y rounded-[18px] border p-3.5 text-[13px] leading-relaxed outline-none"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'var(--md-outline-variant)',
                color: 'var(--md-on-surface)',
              }}
            />
          </div>

          {/* Run / Stop Buttons */}
          <div className="flex items-center gap-2">
            <button
              onClick={() => void handleRun()}
              disabled={!canRun}
              className="m3-spring inline-flex h-11 flex-1 cursor-pointer items-center justify-center gap-2 rounded-full px-5 text-[13.5px] font-bold transition-all hover:brightness-105 active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-50"
              style={{
                backgroundColor: 'var(--md-primary)',
                color: 'var(--md-on-primary)',
              }}
            >
              {running ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Wand2 className="h-4 w-4" />
              )}
              {running
                ? settings.engineMode === 'builtin'
                  ? '端侧推理中...'
                  : '流式生成中...'
                : `${settings.engineMode === 'builtin' ? '离线执行' : '开始生成'} · ${activePreset.label}`}
            </button>

            {running && settings.engineMode === 'byok' && (
              <button
                onClick={handleStop}
                title="停止生成"
                className="m3-spring grid h-11 w-11 shrink-0 cursor-pointer place-items-center rounded-full border"
                style={{
                  backgroundColor: 'var(--md-surface-container-lowest)',
                  borderColor: 'var(--md-outline-variant)',
                  color: 'var(--md-on-surface)',
                }}
              >
                <Square className="h-4 w-4 fill-current" />
              </button>
            )}
          </div>

          {error && (
            <div className="rounded-2xl border border-red-300 bg-red-50 px-3.5 py-2.5 text-xs leading-relaxed text-red-800">
              {error}
            </div>
          )}

          {/* Output */}
          {output && (
            <div
              className="flex flex-col gap-2 rounded-[20px] border p-3.5"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-primary) 35%, var(--md-outline-variant))',
              }}
            >
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold">生成结果</span>
                <button
                  onClick={() => void handleCopyOutput()}
                  className="inline-flex cursor-pointer items-center gap-1 rounded-full px-2.5 py-1 text-[11px] font-bold"
                  style={{
                    backgroundColor: 'var(--md-primary-container)',
                    color: 'var(--md-on-primary-container)',
                  }}
                >
                  {copied ? <Check className="h-3 w-3" /> : <Copy className="h-3 w-3" />}
                  {copied ? '已复制' : '一键复制'}
                </button>
              </div>
              <pre
                className="max-h-64 overflow-y-auto font-sans text-[13px] leading-relaxed whitespace-pre-wrap"
                style={{ color: 'var(--md-on-surface)' }}
              >
                {output}
              </pre>
            </div>
          )}
        </div>

        {/* Privacy Footer */}
        <div
          className="flex items-center gap-2 border-t px-5 py-3 text-[11.5px]"
          style={{
            backgroundColor: 'var(--md-surface-container-low)',
            borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
            color: 'var(--md-on-surface-variant)',
          }}
        >
          <ShieldCheck className="h-4 w-4 shrink-0" style={{ color: 'var(--md-primary)' }} />
          <span>
            {settings.engineMode === 'builtin'
              ? '严格零联网：推理完全由本机浏览器 Gemini Nano 离线完成'
              : 'API Key 仅存本机浏览器，请求直连你填写的端点，绝不经过站点服务器'}
          </span>
        </div>
      </aside>
    </div>
  );
}
