import { useWorkspaceStore } from '@/store/useWorkspaceStore';

export function ToastHost() {
  const toastMessage = useWorkspaceStore((s) => s.toastMessage);
  if (!toastMessage) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="no-print fixed bottom-7 left-1/2 z-[120] max-w-[92vw] -translate-x-1/2 rounded-full px-4 py-2.5 text-[13px] font-semibold shadow-xl"
      style={{
        backgroundColor: 'var(--md-on-surface)',
        color: 'var(--md-surface)',
      }}
    >
      {toastMessage}
    </div>
  );
}
