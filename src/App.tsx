import { useEffect } from 'react';
import { TitleBar } from '@/components/TitleBar';
import { HomeHub } from '@/components/HomeHub';
import { EditorWorkspace } from '@/components/EditorWorkspace';
import { BackstageModal } from '@/components/BackstageModal';
import { DragDropOverlay } from '@/components/DragDropOverlay';
import { OfflineAiDrawer } from '@/components/OfflineAiDrawer';
import { ShortcutsModal } from '@/components/ShortcutsModal';
import { ToastHost } from '@/components/ToastHost';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { registerPwaFileLaunchConsumer } from '@/services/fileSystem';

export function App() {
  const {
    tabs,
    activeTabId,
    bootstrap,
    openPickedFile,
    saveActiveDocument,
    toggleShortcutsModal,
  } = useWorkspaceStore();

  useEffect(() => {
    void bootstrap();
    registerPwaFileLaunchConsumer((picked) => {
      void openPickedFile(picked);
    });
  }, [bootstrap, openPickedFile]);

  // Global keyboard shortcuts: Ctrl+S (save), Ctrl+Shift+S (save as), Ctrl+/ (shortcuts)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void saveActiveDocument(e.shiftKey);
      } else if ((e.ctrlKey || e.metaKey) && e.key === '/') {
        e.preventDefault();
        toggleShortcutsModal();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [saveActiveDocument, toggleShortcutsModal]);

  // Warn before closing tab/window if any local document has uncommitted edits
  useEffect(() => {
    const hasUnsaved = tabs.some((t) => t.dirty);
    if (!hasUnsaved) return;
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [tabs]);

  const activeTab = tabs.find((t) => t.id === activeTabId) ?? tabs[0];

  return (
    <div className="flex min-h-dvh w-full flex-col">
      <TitleBar />
      <main className="flex flex-1 flex-col">
        {activeTab.type === 'home' ? <HomeHub /> : <EditorWorkspace tab={activeTab} />}
      </main>
      <DragDropOverlay />
      <BackstageModal />
      <OfflineAiDrawer />
      <ShortcutsModal />
      <ToastHost />
    </div>
  );
}
