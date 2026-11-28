/**
 * Editor screen (a.ui-spec.md §3): toolbar, page and hint. Highlight mode is
 * always on (D-12). Marks live in memory only until Phase 8 saves them.
 *
 * Give it `key={doc.id}`: the marks and the Undo stack belong to one document.
 */
import { useCallback, useEffect, useReducer } from 'react';
import type { DocModel } from '@/docx/types';
import {
  countMarkedWords,
  initialMarksState,
  type Marks,
  marksReducer,
  type ToggleTarget,
} from './marksState';
import { Page } from './Page';
import { Toolbar } from './Toolbar';

const APP_NAME = 'Kams Highlights 13';
const CLEAR_QUESTION = 'Remove all highlights from this document?';
/** The hint disappears after this many highlights. */
const HINT_LIMIT = 3;

type EditorProps = {
  doc: DocModel;
  onBack?: () => void;
  /** Receives the current marks (units per paragraph), ready for `exportDocx`. */
  onDownload?: (marks: Marks) => void;
};

export function Editor({ doc, onBack, onDownload }: EditorProps) {
  const [{ marks, history, highlightsMade }, dispatch] = useReducer(
    marksReducer,
    doc,
    initialMarksState,
  );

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
        onDownload={onDownload && (() => onDownload(marks))}
        onBack={onBack}
      />
      <main className="px-1 pt-2 pb-[calc(5rem+env(safe-area-inset-bottom))] md:px-4 md:pt-6 md:pb-8">
        <Page doc={doc} marks={marks} onToggle={toggle} />
        {highlightsMade < HINT_LIMIT && (
          <p className="mx-auto mt-3 max-w-md px-3 text-center text-sm text-muted">
            Tap a word to highlight it. Tap the space between two highlighted words to join them.
          </p>
        )}
      </main>
    </>
  );
}
