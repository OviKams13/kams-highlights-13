/**
 * Highlights of the open document (ERD "UI state"): marked units per paragraph
 * and the Undo stack (D-16). A pure reducer, so React can call it twice.
 */
import { joinableFromGaps, toggleMark } from '@/core/units';
import { readDocumentMarks } from '@/docx/read-marks';
import type { DocModel, ParagraphModel } from '@/docx/types';

/** Shared by every paragraph without marks, so `React.memo` sees the same array. */
export const NO_UNITS: readonly number[] = [];

/** Undo stack size (ERD "UI state"). */
export const HISTORY_LIMIT = 200;

export type Marks = ReadonlyMap<number, readonly number[]>;

/** One paragraph before and after a change. */
export type Change = {
  paragraphIndex: number;
  before: readonly number[];
  after: readonly number[];
};

/** What one Undo reverts: one tap (one change), or a "Clear all" (one per paragraph). */
export type Step = readonly Change[];

export type MarksState = {
  marks: Marks;
  history: readonly Step[];
  /** Taps that added a highlight since the document was opened (hides the hint). */
  highlightsMade: number;
};

export type ToggleTarget = Pick<ParagraphModel, 'index' | 'words' | 'gaps'>;

export type MarksAction =
  { type: 'toggle'; paragraph: ToggleTarget; unit: number } | { type: 'undo' } | { type: 'clear' };

/** The state of a freshly opened document: the darkYellow already in the file (D-08). */
export function initialMarksState(doc: Pick<DocModel, 'paragraphs'>): MarksState {
  const marks = new Map<number, readonly number[]>();
  for (const [index, { units }] of readDocumentMarks(doc)) marks.set(index, units);
  return { marks, history: [], highlightsMade: 0 };
}

/** Highlighted words: the even units (D-16 counter). */
export function countMarkedWords(marks: Marks): number {
  let count = 0;
  for (const units of marks.values()) {
    for (const unit of units) if (unit % 2 === 0) count += 1;
  }
  return count;
}

function withUnits(
  marks: Map<number, readonly number[]>,
  paragraphIndex: number,
  units: readonly number[],
): void {
  if (units.length > 0) marks.set(paragraphIndex, units);
  else marks.delete(paragraphIndex);
}

function push(history: readonly Step[], step: Step): Step[] {
  return [...history, step].slice(-HISTORY_LIMIT);
}

export function marksReducer(state: MarksState, action: MarksAction): MarksState {
  switch (action.type) {
    case 'toggle': {
      const { index, words, gaps } = action.paragraph;
      const before = state.marks.get(index) ?? NO_UNITS;
      const after = toggleMark(before, action.unit, words.length, joinableFromGaps(gaps));
      // A tap that changes nothing (hand-off: "did the set change?") is not recorded.
      if (after.length === before.length && after.every((unit, i) => unit === before[i])) {
        return state;
      }
      const marks = new Map(state.marks);
      withUnits(marks, index, after);
      return {
        marks,
        history: push(state.history, [{ paragraphIndex: index, before, after }]),
        highlightsMade: state.highlightsMade + (after.includes(action.unit) ? 1 : 0),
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
