/**
 * A paragraph cut for rendering: the text before the first word, then every
 * word and gap in order, then the text after the last word. Each segment is
 * further cut where the run formatting changes (a word can cover two runs).
 */
import type { HighlightColor, StyledUnits } from '@/core/marks';
import type { ParagraphModel, RunView } from '@/docx/types';

/** Text with one run formatting. */
export type Piece = { start: number; text: string; run?: RunView };

export type Segment = {
  /** Word i = 2i, gap i = 2i + 1; null for the text outside the words (not tappable). */
  unit: number | null;
  start: number;
  end: number;
  pieces: Piece[];
};

type Source = Pick<ParagraphModel, 'text' | 'words' | 'gaps' | 'runs'>;

export function segmentParagraph({ text, words, gaps, runs }: Source): Segment[] {
  const segments: Segment[] = [];
  /** First run that can still overlap: segments are visited left to right. */
  let first = 0;

  const add = (unit: number | null, start: number, end: number) => {
    if (end <= start) return;
    while (first < runs.length && runs[first]!.end <= start) first += 1;
    const pieces: Piece[] = [];
    for (let i = first; i < runs.length && runs[i]!.start < end; i += 1) {
      const run = runs[i]!;
      const from = Math.max(start, run.start);
      pieces.push({ start: from, text: text.slice(from, Math.min(end, run.end)), run });
    }
    if (pieces.length === 0) pieces.push({ start, text: text.slice(start, end) });
    segments.push({ unit, start, end, pieces });
  };

  add(null, 0, words[0]?.start ?? text.length);
  words.forEach((word, i) => {
    add(2 * i, word.start, word.end);
    const gap = gaps[i];
    if (gap) add(2 * i + 1, gap.start, gap.end);
  });
  const last = words.at(-1);
  if (last) add(null, last.end, text.length);
  return segments;
}

/**
 * Consecutive units with the same highlight colour form one group, drawn as one
 * `<mark>` of that colour (hand-off §1.1). Every other segment is a group of its
 * own, with `color: null` (bold, italic or underline alone are not a `<mark>`).
 */
export type Group = { color: HighlightColor | null; segments: Segment[] };

export function groupByMark(segments: readonly Segment[], marks: StyledUnits): Group[] {
  const groups: Group[] = [];
  for (const segment of segments) {
    const color = (segment.unit !== null && marks.get(segment.unit)?.highlightColor) || null;
    const last = groups.at(-1);
    if (color && last?.color === color) last.segments.push(segment);
    else groups.push({ color, segments: [segment] });
  }
  return groups;
}
