/**
 * The two screens and the way between them (phase 7.3). Opening a document adds
 * a browser history entry, so the phone's or browser's Back goes home instead of
 * leaving the app, and Forward returns to the document. The highlights are kept
 * in memory per document until Phase 8 saves them on the device.
 */
import { useCallback, useEffect, useState } from 'react';
import { DocxOpenError, openDocx } from '@/docx/open';
import type { DocModel } from '@/docx/types';
import { Editor } from '@/ui/Editor';
import { Home } from '@/ui/Home';
import type { Marks, MarksState } from '@/ui/marksState';
import { createSessions } from '@/ui/sessions';
import { useFileDrop } from '@/ui/useFileDrop';

const OPEN_ERROR = 'This file could not be opened. In WPS, use "Save as" → .docx, then import it.';

/** `history.state` of the entry that shows the editor. */
const EDITOR_ENTRY = { screen: 'editor' };

const isEditorEntry = (state: unknown) =>
  (state as { screen?: string } | null)?.screen === EDITOR_ENTRY.screen;

export function App() {
  const [sessions] = useState(createSessions);
  /** The last opened document, with the state it had when it was shown. */
  const [current, setCurrent] = useState<{ doc: DocModel; state: MarksState } | null>(null);
  const [editing, setEditing] = useState(false);
  const [opening, setOpening] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const doc = current?.doc;

  const open = useCallback(
    async (file: File) => {
      setError(null);
      setOpening(true);
      try {
        const opened = await openDocx(file, file.name);
        setCurrent({ doc: opened, state: sessions.open(opened) });
        window.history.pushState(EDITOR_ENTRY, '');
        setEditing(true);
      } catch (cause) {
        setError(cause instanceof DocxOpenError ? cause.message : OPEN_ERROR);
      } finally {
        setOpening(false);
      }
    },
    [sessions],
  );

  // A drop is refused in the editor and while a file is opening.
  const dragging = useFileDrop(editing || opening ? null : open);

  useEffect(() => {
    // After a reload, the browser may still be on an editor entry: no document is open.
    if (isEditorEntry(window.history.state)) window.history.replaceState(null, '');
  }, []);

  useEffect(() => {
    const onPopState = (event: PopStateEvent) => {
      const toEditor = isEditorEntry(event.state);
      // Forward: show the document as it was left, not as it was first shown.
      if (toEditor) {
        setCurrent((last) => last && { doc: last.doc, state: sessions.open(last.doc) });
      }
      setEditing(toEditor);
    };
    window.addEventListener('popstate', onPopState);
    return () => window.removeEventListener('popstate', onPopState);
  }, [sessions]);

  // Warn before a reload or a close would lose highlights.
  useEffect(() => {
    const onBeforeUnload = (event: BeforeUnloadEvent) => {
      if (!sessions.hasUnsaved()) return;
      event.preventDefault();
      event.returnValue = true; // older browsers
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [sessions]);

  const keep = useCallback(
    (state: MarksState) => {
      if (doc) sessions.update(doc.id, state);
    },
    [sessions, doc],
  );

  if (editing && current) {
    return (
      <Editor
        key={current.doc.id}
        doc={current.doc}
        initialState={current.state}
        onStateChange={keep}
        onExported={(marks: Marks) => sessions.saved(current.doc.id, marks)}
        onBack={() => window.history.back()}
      />
    );
  }

  return <Home opening={opening} error={error} dragging={dragging} onFile={open} />;
}
