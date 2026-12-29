import { Keyboard, X } from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

const SHORTCUT_GROUPS = [
  {
    title: '文档与工作区',
    items: [
      ['保存当前文档', 'Ctrl + S'],
      ['另存为本地文件', 'Ctrl + Shift + S'],
      ['打印当前文档', 'Ctrl + P'],
      ['打开快捷键速查', 'Ctrl + /'],
    ],
  },
  {
    title: '常用编辑操作',
    items: [
      ['撤销 / 重做', 'Ctrl + Z / Y'],
      ['查找 / 替换', 'Ctrl + F / H'],
      ['加粗 / 斜体 / 下划线', 'Ctrl + B / I / U'],
      ['全选 / 复制 / 粘贴', 'Ctrl + A / C / V'],
    ],
  },
  {
    title: '表格与演示',
    items: [
      ['Excel 插入求和公式', 'Alt + ='],
      ['Excel 单元格内换行', 'Alt + Enter'],
      ['PowerPoint 从头放映', 'F5'],
      ['PowerPoint 退出放映', 'Esc'],
    ],
  },
] as const;

export function ShortcutsModal() {
  const { shortcutsOpen, closeShortcutsModal } = useWorkspaceStore();

  if (!shortcutsOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 grid place-items-center bg-black/35 p-4 backdrop-blur-[2px]"
      onClick={closeShortcutsModal}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-[640px] overflow-hidden rounded-[24px] border shadow-2xl"
        style={{
          backgroundColor: 'var(--md-surface)',
          borderColor: 'var(--md-outline-variant)',
        }}
      >
        <div
          className="flex items-center justify-between border-b px-5 py-4"
          style={{
            backgroundColor: 'var(--md-surface-container-low)',
            borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
          }}
        >
          <div className="flex items-center gap-2.5">
            <div
              className="grid h-8 w-8 place-items-center rounded-xl"
              style={{
                backgroundColor: 'var(--md-primary-container)',
                color: 'var(--md-on-primary-container)',
              }}
            >
              <Keyboard className="h-4 w-4" />
            </div>
            <div>
              <h2 className="text-[15px] font-extrabold">快捷键速查</h2>
              <p className="text-[11.5px]" style={{ color: 'var(--md-on-surface-variant)' }}>
                macOS 请将 Ctrl 替换为 ⌘ Command
              </p>
            </div>
          </div>

          <button
            onClick={closeShortcutsModal}
            aria-label="关闭快捷键面板"
            className="grid h-8 w-8 cursor-pointer place-items-center rounded-full hover:opacity-80"
            style={{ backgroundColor: 'var(--md-surface-container-high)' }}
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="grid grid-cols-1 gap-4 p-5 sm:grid-cols-2">
          {SHORTCUT_GROUPS.map((group) => (
            <div
              key={group.title}
              className="flex flex-col gap-2 rounded-[18px] border p-3.5"
              style={{
                backgroundColor: 'var(--md-surface-container-lowest)',
                borderColor: 'color-mix(in srgb, var(--md-outline-variant) 55%, transparent)',
              }}
            >
              <h3 className="text-xs font-bold" style={{ color: 'var(--md-primary)' }}>
                {group.title}
              </h3>
              <div className="flex flex-col gap-2">
                {group.items.map(([label, keys]) => (
                  <div key={label} className="flex items-center justify-between gap-2 text-xs">
                    <span style={{ color: 'var(--md-on-surface)' }}>{label}</span>
                    <kbd
                      className="shrink-0 rounded-lg border px-2 py-0.5 font-mono text-[11px] font-semibold"
                      style={{
                        backgroundColor: 'var(--md-surface-container)',
                        borderColor: 'var(--md-outline-variant)',
                        color: 'var(--md-on-surface-variant)',
                      }}
                    >
                      {keys}
                    </kbd>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
