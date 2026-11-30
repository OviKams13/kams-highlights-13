/**
 * The two screens and the way between them (phase 7.3). Opening a document adds
 * a browser history entry, so the phone's or browser's Back goes home instead of
 * leaving the app, and Forward returns to the document. The highlights are saved
 * on the device as they are made (phase 8, ./sessions.ts). Files also arrive
 * from the system, and new versions of the app are offered here (phase 9).
 */
import { useCallback, useEffect, useState, useSyncExternalStore } from 'react';
import { DEFAULT_PEN, type MarkStyle } from '@/core/marks';
import { DocxOpenError, openDocx } from '@/docx/open';
import { type Clipboard, openPasted } from '@/docx/paste';
import type { DocModel } from '@/docx/types';
import { receiveExternalFiles } from '@/pwa/externalFiles';
import type { DocumentSummary } from '@/storage/db';
import { Editor } from '@/ui/Editor';
import { Home } from '@/ui/Home';
import type { Marks, MarksState } from '@/ui/marksState';
import { useFileDrop } from '@/ui/useFileDrop';
import { createSessions } from './sessions';
import { UpdatePrompt } from './UpdatePrompt';

const OPEN_ERROR = 'This file could not be opened. In WPS, use "Save as" → .docx, then import it.';
const PASTE_ERROR = 'This text could not be opened. Save it as .docx in WPS, then import it.';
const RECEIVE_ERROR = 'The file did not arrive. Use "Import a .docx" to choose it.';
const RECENT_ERROR = 'This file could not be opened from this device. Import it again.';
const DELETE_ERROR = 'This file could not be deleted from this device.';

/** `history.state` of the entry that shows the editor. */
const EDITOR_ENTRY = { screen: 'editor' };

const isEditorEntry = (state: unknown) =>
  (state as { screen?: string } | null)?.screen === EDITOR_ENTRY.screen;

export function App() {
  const [sessions] = useState(() => createSessions());
  /** The last opened document, with the state it had when it was shown. */
  const [current, setCurrent] = useState<{ doc: DocModel; state: MarksState } | null>(null);
  const [editing, setEditing] = useState(false);
  const [opening, setOpening] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [recent, setRecent] = useState<DocumentSummary[]>([]);
  /** The last pen used, for the next document (memory only). */
  const [pen, setPen] = useState<MarkStyle>(DEFAULT_PEN);

  const doc = current?.doc;
  const showEditor = editing && current !== null;
  const storageAvailable = useSyncExternalStore(sessions.subscribe, sessions.available);
  const saveState = useSyncExternalStore(sessions.subscribe, () => sessions.saveState(doc?.id));

  const show = useCallback(
    async (load: () => Promise<DocModel>, fallbackError: string) => {
      setError(null);
      setOpening(true);
      try {
        const opened = await load();
        const state = await sessions.open(opened);
        setCurrent({ doc: opened, state });
        // A file from the system can replace the one in the editor: one entry only.
        if (!isEditorEntry(window.history.state)) window.history.pushState(EDITOR_ENTRY, '');
        setEditing(true);
      } catch (cause) {
        console.warn(cause);
        setError(cause instanceof DocxOpenError ? cause.message : fallbackError);
        // The message is on Home.
        if (isEditorEntry(window.history.state)) window.history.back();
      } finally {
        setOpening(false);
      }
    },
    [sessions],
  );

  const openFile = useCallback(
    (file: File) => void show(() => openDocx(file, file.name), OPEN_ERROR),
    [show],
  );

  const openPaste = useCallback(
    (clipboard: Clipboard) => void show(() => openPasted(clipboard), PASTE_ERROR),
    [show],
  );

  // A drop is refused in the editor and while a file is opening.
  const dragging = useFileDrop(showEditor || opening ? null : openFile);

  // On Home: the recent files, with everything just done (this also opens the database).
  useEffect(() => {
    if (showEditor) return;
    let stale = false;
    void sessions.list().then((list) => {
      if (!stale) setRecent(list);
    });
    return () => {
      stale = true;
    };
  }, [sessions, showEditor]);

  async function remove(id: string) {
    setError(null);
    try {
      await sessions.remove(id);
      if (doc?.id === id) setCurrent(null); // Forward must not bring it back
    } catch (cause) {
      console.error(cause);
      setError(DELETE_ERROR);
    }
    setRecent(await sessions.list());
  }

  useEffect(() => {
    // After a reload, the browser may still be on an editor entry: no document is open.
    if (isEditorEntry(window.history.state)) window.history.replaceState(null, '');
  }, []);

  // "Open with" and Share. After the effect above, which cleans the history entry.
  useEffect(() => {
    receiveExternalFiles({ onFile: openFile, onFailure: () => setError(RECEIVE_ERROR) });
  }, [openFile]);

  useEffect(() => {
    const onPopState = (event: PopStateEvent) => {
      const toEditor = isEditorEntry(event.state);
      // Forward: show the document as it was left, not as it was first shown.
      if (toEditor) {
        setCurrent(
          (last) => last && { doc: last.doc, state: sessions.state(last.doc.id) ?? last.state },
        );
      }
      setEditing(toEditor);
    };
    window.addEventListener('popstate', onPopState);
    return () => window.removeEventListener('popstate', onPopState);
  }, [sessions]);

  // Leaving the page: write what waits, and warn if highlights could be lost.
  useEffect(() => {
    const flush = () => void sessions.flush();
    const onVisibilityChange = () => {
      if (document.visibilityState === 'hidden') flush();
    };
    const onBeforeUnload = (event: BeforeUnloadEvent) => {
      const unsaved = sessions.hasUnsaved();
      flush();
      if (!unsaved) return;
      event.preventDefault();
      event.returnValue = true; // older browsers
    };
    // `visibilitychange` and `pagehide` are the ones a phone reliably sends.
    document.addEventListener('visibilitychange', onVisibilityChange);
    window.addEventListener('pagehide', flush);
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => {
      document.removeEventListener('visibilitychange', onVisibilityChange);
      window.removeEventListener('pagehide', flush);
      window.removeEventListener('beforeunload', onBeforeUnload);
    };
  }, [sessions]);

  const keep = useCallback(
    (state: MarksState) => {
      if (doc) sessions.update(doc.id, state);
    },
    [sessions, doc],
  );

  return (
    <>
      {showEditor ? (
        <Editor
          key={current.doc.id}
          doc={current.doc}
          initialState={current.state}
          onStateChange={keep}
          onExported={(marks: Marks) => sessions.exported(current.doc.id, marks)}
          onBack={() => window.history.back()}
          saveState={saveState}
          initialPen={pen}
          onPenChange={setPen}
        />
      ) : (
        <Home
          opening={opening}
          error={error}
          dragging={dragging}
          onFile={openFile}
          onPaste={openPaste}
          storageAvailable={storageAvailable}
          recent={recent}
          onOpenRecent={(id) => void show(() => sessions.load(id), RECENT_ERROR)}
          onDelete={(id) => void remove(id)}
        />
      )}
      <UpdatePrompt beforeReload={sessions.flush} />
    </>
  );
}
