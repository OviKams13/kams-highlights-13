/**
 * Editor screen (a.ui-spec.md §3): toolbar, page and hint. Highlight mode is
 * always on (D-12). Saving is done by the caller, through `onStateChange`.
 *
 * Give it `key={doc.id}`: the marks and the Undo stack belong to one document.
 */
import { useCallback, useEffect, useLayoutEffect, useReducer, useState } from 'react';
import { countMarkedWords } from '@/core/marks';
import { exportDocx } from '@/docx/export';
import type { DocModel } from '@/docx/types';
import type { SaveState } from '@/storage/autosave';
import { deliverFile } from './deliverFile';
import {
  initialMarksState,
  type Marks,
  marksReducer,
  type MarksState,
  type ToggleTarget,
} from './marksState';
import { Page } from './Page';
import { StorageBanner } from './StorageBanner';
import { Toast, type ToastMessage } from './Toast';
import { Toolbar } from './Toolbar';

const APP_NAME = 'Kams Highlights 13';
const CLEAR_QUESTION = 'Remove all highlights from this document?';
/** The hint disappears after this many highlights. */
const HINT_LIMIT = 3;

const DOWNLOAD_ERROR = 'The file could not be created. Your highlights are still here.';

type EditorProps = {
  doc: DocModel;
  /** Where the document was left; without it, the highlights of the file. */
  initialState?: MarksState;
  /** Called with every new state, so the caller can keep it. Must be stable. */
  onStateChange?: (state: MarksState) => void;
  /** The marks that are now in a downloaded or shared file. */
  onExported?: (marks: Marks) => void;
  onBack?: () => void;
  /** Whether the highlights are saved on the device; without it, nothing is shown. */
  saveState?: SaveState;
};

export function Editor({
  doc,
  initialState,
  onStateChange,
  onExported,
  onBack,
  saveState,
}: EditorProps) {
  const [state, dispatch] = useReducer(
    marksReducer,
    doc,
    (opened) => initialState ?? initialMarksState(opened),
  );
  const { marks, history, highlightsMade } = state;
  const [exporting, setExporting] = useState(false);
  const [toast, setToast] = useState<ToastMessage | null>(null);
  const hideToast = useCallback(() => setToast(null), []);

  // Before the next event: leaving the editor right after a tap keeps that tap.
  useLayoutEffect(() => onStateChange?.(state), [state, onStateChange]);

  async function download() {
    setExporting(true);
    const show = (text: string, error?: boolean) =>
      setToast((previous) => ({ id: (previous?.id ?? 0) + 1, text, error }));
    try {
      const file = await exportDocx(doc, marks);
      const delivery = await deliverFile(file);
      if (delivery === 'cancelled') return;
      onExported?.(marks);
      if (delivery === 'downloaded') show(`Downloaded ${file.name}`);
    } catch (error) {
      console.error(error);
      show(DOWNLOAD_ERROR, true);
    } finally {
      setExporting(false);
    }
  }

  // Stable, so that React.memo can skip the paragraphs that did not change.
  const toggle = useCallback(
    (paragraph: ToggleTarget, unit: number) => dispatch({ type: 'toggle', paragraph, unit }),
    [],
  );

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.ctrlKey || event.metaKey) || event.shiftKey || event.altKey) return;
      if (event.key.toLowerCase() !== 'z') return;
      event.preventDefault();
      dispatch({ type: 'undo' });
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  useEffect(() => {
    document.title = `${doc.name} — ${APP_NAME}`;
    return () => {
      document.title = APP_NAME;
    };
  }, [doc.name]);

  return (
    <>
      <Toolbar
        fileName={doc.name}
        wordCount={countMarkedWords(marks)}
        canUndo={history.length > 0}
        canClear={marks.size > 0}
        onUndo={() => dispatch({ type: 'undo' })}
        onClear={() => {
          if (window.confirm(CLEAR_QUESTION)) dispatch({ type: 'clear' });
        }}
        onDownload={exporting ? undefined : download}
        onBack={onBack}
        saveState={saveState}
      />
      {saveState === 'unavailable' && <StorageBanner />}
      <main className="px-1 pt-2 pb-[calc(5rem+env(safe-area-inset-bottom))] md:px-4 md:pt-6 md:pb-8">
        <Page doc={doc} marks={marks} onToggle={toggle} />
        {highlightsMade < HINT_LIMIT && (
          <p className="mx-auto mt-3 max-w-md px-3 text-center text-sm text-muted">
            Tap a word to highlight it. Tap the space between two highlighted words to join them.
          </p>
        )}
      </main>
      <Toast message={toast} onDone={hideToast} />
    </>
  );
}
