import { useEffect, useState } from 'react';
import {
  Check,
  Copy,
  Cpu,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Wand2,
  X,
} from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import {
  OFFLINE_AI_PRESETS,
  probeLocalAiCapabilities,
  runOfflineAiTask,
  type LocalAiCapabilityReport,
  type OfflineAiPresetId,
} from '@/services/localAi';

export function OfflineAiDrawer() {
  const { aiDrawerOpen, closeAiDrawer, showToast } = useWorkspaceStore();

  const [report, setReport] = useState<LocalAiCapabilityReport | null>(null);
  const [checking, setChecking] = useState(false);
  const [presetId, setPresetId] = useState<OfflineAiPresetId>('polish');
  const [input, setInput] = useState('');
  const [output, setOutput] = useState('');
  const [running, setRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);

  const activePreset =
    OFFLINE_AI_PRESETS.find((p) => p.id === presetId) ?? OFFLINE_AI_PRESETS[0];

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

  if (!aiDrawerOpen) return null;

  const handleRun = async () => {
    if (!input.trim() || running) return;
    setRunning(true);
    setError(null);
    setOutput('');
    try {
      const finalResult = await runOfflineAiTask({
        presetId,
        input: input.trim(),
        onChunk: (text) => setOutput(text),
      });
      setOutput(finalResult);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleCopyOutput = async () => {
    if (!output) return;
    try {
      await navigator.clipboard.writeText(output);
      setCopied(true);
      showToast('已复制端侧 AI 结果，可直接 Ctrl+V 粘贴到文档');
      setTimeout(() => setCopied(false), 1800);
    } catch {
      showToast('复制失败，请手动选中结果文本复制');
    }
  };

  const badgeTone =
    report?.availability === 'available'
      ? { bg: 'rgba(20, 150, 80, 0.14)', fg: '#148046', label: '端侧就绪 · 100% 离线' }
      : report?.availability === 'downloadable' || report?.availability === 'downloading'
        ? { bg: 'rgba(217, 119, 6, 0.14)', fg: '#B45309', label: '可下载端侧模型' }
        : { bg: 'var(--md-surface-container-high)', fg: 'var(--md-on-surface-variant)', label: '未检测到端侧模型' };

  return (
    <div
      className="fixed inset-0 z-50 flex justify-end bg-black/25 backdrop-blur-[2px]"
      onClick={closeAiDrawer}
    >
      <aside
        className="flex h-full w-full max-w-[420px] flex-col border-l shadow-2xl"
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
              <h2 className="text-[15px] font-extrabold tracking-tight">端侧离线 AI 助手</h2>
              <p className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                Chrome Built-in AI · Gemini Nano
              </p>
            </div>
          </div>

          <button
            onClick={closeAiDrawer}
            aria-label="关闭端侧 AI 助手"
            className="m3-spring grid h-8 w-8 cursor-pointer place-items-center rounded-full hover:opacity-80"
            style={{ backgroundColor: 'var(--md-surface-container-high)' }}
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex flex-1 flex-col gap-4 overflow-y-auto p-5">
          {/* Device Capability Status Card */}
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
                <span className="text-xs font-bold">本机推理引擎状态</span>
              </div>
              <div className="flex items-center gap-1.5">
                <span
                  className="rounded-full px-2.5 py-0.5 text-[10.5px] font-bold"
                  style={{ backgroundColor: badgeTone.bg, color: badgeTone.fg }}
                >
                  {checking ? '检测中...' : badgeTone.label}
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

            <p className="text-xs leading-relaxed" style={{ color: 'var(--md-on-surface-variant)' }}>
              {report?.reason ?? '正在检测浏览器端侧 AI（Prompt / Summarizer / Rewriter API）...'}
            </p>

            {report && !report.supported && (
              <div
                className="mt-1 rounded-xl p-2.5 text-[11.5px] leading-relaxed"
                style={{
                  backgroundColor: 'var(--md-surface-container-low)',
                  color: 'var(--md-on-surface-variant)',
                }}
              >
                <strong className="mb-1 block font-bold" style={{ color: 'var(--md-on-surface)' }}>
                  如何在 Googlebook / Chromebook Plus / Chrome 开启：
                </strong>
                1. 地址栏打开 <code>chrome://flags/#prompt-api-for-gemini-nano</code> 设为 Enabled
                <br />
                2. 打开 <code>chrome://flags/#optimization-guide-on-device-model</code> 设为 Enabled BypassPerfRequirement
                <br />
                3. 重启浏览器后点右上角刷新按钮即可离线使用。
              </div>
            )}
          </div>

          {/* Preset Pills */}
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

          {/* Run Button */}
          <button
            onClick={() => void handleRun()}
            disabled={!input.trim() || running || !report?.supported}
            className="m3-spring inline-flex h-11 cursor-pointer items-center justify-center gap-2 rounded-full px-5 text-[13.5px] font-bold transition-all hover:brightness-105 active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-50"
            style={{
              backgroundColor: 'var(--md-primary)',
              color: 'var(--md-on-primary)',
            }}
          >
            {running ? <Loader2 className="h-4 w-4 animate-spin" /> : <Wand2 className="h-4 w-4" />}
            {running ? '本机端侧推理中...' : `离线执行 · ${activePreset.label}`}
          </button>

          {error && (
            <div className="rounded-2xl border border-red-300 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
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
                <span className="text-xs font-bold">端侧生成结果</span>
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
          <span>严格零云端 API：所有推理均由本机浏览器 NPU/GPU 离线完成</span>
        </div>
      </aside>
    </div>
  );
}
