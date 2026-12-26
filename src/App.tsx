import { useEffect } from 'react';
import { TitleBar } from '@/components/TitleBar';
import { HomeHub } from '@/components/HomeHub';
import { EditorWorkspace } from '@/components/EditorWorkspace';
import { BackstageModal } from '@/components/BackstageModal';
import { DragDropOverlay } from '@/components/DragDropOverlay';
import { ToastHost } from '@/components/ToastHost';
import { useWorkspaceStore } from '@/store/useWorkspaceStore';
import { registerPwaFileLaunchConsumer } from '@/services/fileSystem';

export function App() {
  const { tabs, activeTabId, bootstrap, openPickedFile, saveActiveDocument } = useWorkspaceStore();

  useEffect(() => {
    void bootstrap();
    registerPwaFileLaunchConsumer((picked) => {
      void openPickedFile(picked);
    });
  }, [bootstrap, openPickedFile]);

  // Global Ctrl+S / Cmd+S local overwrite save shortcut
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void saveActiveDocument(e.shiftKey);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [saveActiveDocument]);

  const activeTab = tabs.find((t) => t.id === activeTabId) ?? tabs[0];

  return (
    <div className="flex min-h-dvh w-full flex-col">
      <TitleBar />
      <main className="flex flex-1 flex-col">
        {activeTab.type === 'home' ? <HomeHub /> : <EditorWorkspace tab={activeTab} />}
      </main>
      <DragDropOverlay />
      <BackstageModal />
      <ToastHost />
    </div>
  );
}
