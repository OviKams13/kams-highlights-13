/**
 * Marks of the open document (ERD "UI state"): unit → style per paragraph, and
 * the Undo stack (D-16). A pure reducer, so React can call it twice.
 *
 * V2 (phase 11.5): a tap carries the pen (colour and B/U/I), and a step of the
 * Undo stack keeps the styles before and after, so Undo brings back the exact
 * previous styles, not only "on/off".
 */
import { type MarkStyle, sameStyledUnits, type StyledUnits, tapUnit } from '@/core/marks';
import { joinableFromGaps } from '@/core/units';
import { readDocumentMarks } from '@/docx/read-marks';
import type { DocModel, ParagraphModel } from '@/docx/types';

/** Shared by every paragraph without marks, so `React.memo` sees the same object. */
export const NO_UNITS: StyledUnits = new Map();

/** Undo stack size (ERD "UI state"). */
export const HISTORY_LIMIT = 200;

export type Marks = ReadonlyMap<number, StyledUnits>;

/** One paragraph before and after a change. */
export type Change = {
  paragraphIndex: number;
  before: StyledUnits;
  after: StyledUnits;
};

/** What one Undo reverts: one tap (one change), or a "Clear all" (one per paragraph). */
export type Step = readonly Change[];

export type MarksState = {
  marks: Marks;
  history: readonly Step[];
  /** Taps that added a mark since the document was opened (hides the hint). */
  highlightsMade: number;
};

export type ToggleTarget = Pick<ParagraphModel, 'index' | 'words' | 'gaps'>;

export type MarksAction =
  | { type: 'toggle'; paragraph: ToggleTarget; unit: number; pen: MarkStyle }
  | { type: 'undo' }
  | { type: 'clear' };

/** The state of a freshly opened document: the marks already in the file (D-08, 11.3). */
export function initialMarksState(doc: Pick<DocModel, 'paragraphs'>): MarksState {
  const marks = new Map<number, StyledUnits>();
  for (const [index, { units }] of readDocumentMarks(doc)) marks.set(index, units);
  return { marks, history: [], highlightsMade: 0 };
}

function withUnits(
  marks: Map<number, StyledUnits>,
  paragraphIndex: number,
  units: StyledUnits,
): void {
  if (units.size > 0) marks.set(paragraphIndex, units);
  else marks.delete(paragraphIndex);
}

function push(history: readonly Step[], step: Step): Step[] {
  return [...history, step].slice(-HISTORY_LIMIT);
}

/** True when the tap gave the unit a property it did not have. */
function added(before: StyledUnits, after: StyledUnits, unit: number): boolean {
  const was = before.get(unit);
  const now = after.get(unit);
  if (!now) return false;
  if (!was) return true;
  return (
    (now.highlightColor !== null && now.highlightColor !== was.highlightColor) ||
    (now.bold && !was.bold) ||
    (now.underline && !was.underline) ||
    (now.italic && !was.italic)
  );
}

export function marksReducer(state: MarksState, action: MarksAction): MarksState {
  switch (action.type) {
    case 'toggle': {
      const { index, words, gaps } = action.paragraph;
      const before = state.marks.get(index) ?? NO_UNITS;
      const after = tapUnit(before, action.unit, action.pen, words.length, joinableFromGaps(gaps));
      // A tap that changes nothing (hand-off: "did the set change?") is not recorded.
      if (sameStyledUnits(before, after)) return state;
      const marks = new Map(state.marks);
      withUnits(marks, index, after);
      return {
        marks,
        history: push(state.history, [{ paragraphIndex: index, before, after }]),
        highlightsMade: state.highlightsMade + (added(before, after, action.unit) ? 1 : 0),
      };
    }
    case 'undo': {
      const step = state.history.at(-1);
      if (!step) return state;
      const marks = new Map(state.marks);
      for (const { paragraphIndex, before } of step) withUnits(marks, paragraphIndex, before);
      return { ...state, marks, history: state.history.slice(0, -1) };
    }
    case 'clear': {
      if (state.marks.size === 0) return state;
      const step = Array.from(state.marks, ([paragraphIndex, before]) => ({
        paragraphIndex,
        before,
        after: NO_UNITS,
      }));
      return { ...state, marks: new Map(), history: push(state.history, step) };
    }
  }
}
