import { useEffect, useState } from 'react';
import { FileUp } from 'lucide-react';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';

/**
 * Global Material 3 Expressive drag-and-drop overlay.
 * Lets users drag any .docx / .xlsx / .pptx / .csv / .pdf directly from OS Files into the browser.
 */
export function DragDropOverlay() {
  const [dragging, setDragging] = useState(false);
  const openPickedFile = useWorkspaceStore((s) => s.openPickedFile);

  useEffect(() => {
    let dragDepth = 0;

    const onDragEnter = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
      dragDepth++;
      setDragging(true);
    };

    const onDragOver = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    };

    const onDragLeave = (e: DragEvent) => {
      if (!e.dataTransfer?.types?.includes('Files')) return;
      e.preventDefault();
      dragDepth = Math.max(0, dragDepth - 1);
      if (dragDepth === 0) setDragging(false);
    };

    const onDrop = async (e: DragEvent) => {
      e.preventDefault();
      dragDepth = 0;
      setDragging(false);

      const items = e.dataTransfer?.items;
      if (items && items.length > 0) {
        for (const item of Array.from(items)) {
          if (item.kind !== 'file') continue;
          const itemWithHandle = item as DataTransferItem & {
            getAsFileSystemHandle?: () => Promise<FileSystemHandle | null>;
          };
          let fileHandle: FileSystemFileHandle | undefined;
          try {
            const h = await itemWithHandle.getAsFileSystemHandle?.();
            if (h && h.kind === 'file') {
              fileHandle = h as FileSystemFileHandle;
            }
          } catch {
            // fallback to plain File
          }
          const file = item.getAsFile();
          if (!file) continue;
          await openPickedFile({
            name: file.name,
            size: file.size,
            lastModified: file.lastModified,
            buffer: await file.arrayBuffer(),
            fileHandle,
          });
        }
        return;
      }

      const files = e.dataTransfer?.files;
      if (!files) return;
      for (const file of Array.from(files)) {
        await openPickedFile({
          name: file.name,
          size: file.size,
          lastModified: file.lastModified,
          buffer: await file.arrayBuffer(),
        });
      }
    };

    window.addEventListener('dragenter', onDragEnter);
    window.addEventListener('dragover', onDragOver);
    window.addEventListener('dragleave', onDragLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onDragEnter);
      window.removeEventListener('dragover', onDragOver);
      window.removeEventListener('dragleave', onDragLeave);
      window.removeEventListener('drop', onDrop);
    };
  }, [openPickedFile]);

  if (!dragging) return null;

  return (
    <div className="no-print fixed inset-0 z-[110] flex items-center justify-center bg-black/35 p-6 backdrop-blur-xs">
      <div
        className="flex w-full max-w-md flex-col items-center gap-3 rounded-[28px] border-2 border-dashed p-10 text-center shadow-2xl"
        style={{
          backgroundColor: 'var(--md-surface-container-lowest)',
          borderColor: 'var(--md-primary)',
        }}
      >
        <div
          className="grid h-16 w-16 place-items-center rounded-[22px]"
          style={{
            backgroundColor: 'var(--md-primary-container)',
            color: 'var(--md-on-primary-container)',
          }}
        >
          <FileUp className="h-8 w-8" />
        </div>
        <h2 className="text-lg font-extrabold">松手即可在本地打开</h2>
        <p className="text-xs leading-relaxed" style={{ color: 'var(--md-on-surface-variant)' }}>
          支持 .docx / .doc / .xlsx / .xls / .csv / .pptx / .ppt / .pdf，所有文件仅在你的设备本地处理，绝不上传服务器。
        </p>
      </div>
    </div>
  );
}
