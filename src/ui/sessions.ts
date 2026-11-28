/**
 * The work done since the app was loaded, per document (SHA-256 id), so that
 * going back home loses nothing (phase 7.3). Memory only: a reload or closing
 * the tab forgets it, until Phase 8 saves it on the device.
 */
import { initialMarksState, type Marks, type MarksState } from './marksState';
import type { DocModel } from '@/docx/types';

type Session = {
  state: MarksState;
  /** The marks that exist in a file: the imported one, or the last downloaded one. */
  saved: Marks;
};

/** Same units in the same paragraphs (units are normalized, so sorted). */
export function sameMarks(a: Marks, b: Marks): boolean {
  if (a.size !== b.size) return false;
  for (const [index, units] of a) {
    const other = b.get(index);
    if (!other || other.length !== units.length || units.some((unit, i) => unit !== other[i])) {
      return false;
    }
  }
  return true;
}

export type Sessions = ReturnType<typeof createSessions>;

export function createSessions() {
  const sessions = new Map<string, Session>();

  return {
    /** Where the document was left, or its state as freshly imported. */
    open(doc: Pick<DocModel, 'id' | 'paragraphs'>): MarksState {
      let session = sessions.get(doc.id);
      if (!session) {
        const state = initialMarksState(doc);
        session = { state, saved: state.marks };
        sessions.set(doc.id, session);
      }
      return session.state;
    },
    update(id: string, state: MarksState): void {
      const session = sessions.get(id);
      if (session) session.state = state;
    },
    /** `marks` are now in a downloaded or shared file. */
    saved(id: string, marks: Marks): void {
      const session = sessions.get(id);
      if (session) session.saved = marks;
    },
    /** True when some highlights exist only in memory. */
    hasUnsaved(): boolean {
      return Array.from(sessions.values()).some(
        ({ state, saved }) => !sameMarks(state.marks, saved),
      );
    },
  };
}
