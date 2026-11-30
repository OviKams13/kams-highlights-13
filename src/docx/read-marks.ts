/**
 * Existing formatting → marks (phase 4.5, D-07, D-08; V2: phase 11.3).
 *
 * A character's mark is what its run's *direct* w:rPr says (that is what WPS
 * writes, and what the writer changes):
 * - `w:highlight` with any colour (`darkYellow`, `red`, `yellow`, `black`, …;
 *   `none` means no highlight);
 * - `w:b`, `w:i` when on (`<w:b/>`, not `<w:b w:val="0"/>`);
 * - `w:u` with any value but `none`.
 * Formatting that comes from a style (a bold heading, a hyperlink's underline)
 * is not a mark: it stays in the file and is shown through the run views.
 *
 * Words and gaps are then marked by `styledUnitsFromChars` (a word takes a
 * property when one of its characters has it; a gap only what all its
 * characters and both its words share).
 */
import {
  type MarkStyle,
  NO_STYLE,
  rangesFromStyledUnits,
  type StyledRange,
  styledUnitsFromChars,
} from '@/core/marks';
import type { CharRef, ParagraphModel } from './types';
import { onOff, wAttr, wChild } from './xml';

/** The mark written in a direct w:rPr (NO_STYLE when it has none). */
export function directStyle(rPr: Element | undefined): MarkStyle {
  if (!rPr) return NO_STYLE;
  const highlight = wAttr(wChild(rPr, 'highlight'), 'val');
  const u = wChild(rPr, 'u');
  return {
    highlightColor: highlight && highlight !== 'none' ? highlight : null,
    bold: onOff(wChild(rPr, 'b')) === true,
    underline: u !== undefined && (wAttr(u, 'val') ?? 'single') !== 'none',
    italic: onOff(wChild(rPr, 'i')) === true,
  };
}

/** The mark of a w:r, from its direct w:rPr. */
export function runMark(run: Element): MarkStyle {
  return directStyle(wChild(run, 'rPr'));
}

/** The mark of every character of a flattened paragraph (one style object per run). */
export function charMarks(charMap: readonly CharRef[]): MarkStyle[] {
  const cache = new Map<Element, MarkStyle>();
  return charMap.map(({ run }) => {
    let style = cache.get(run);
    if (!style) {
      style = runMark(run);
      cache.set(run, style);
    }
    return style;
  });
}

export type ParagraphMarks = {
  /** Marked units (word i = 2i, gap i = 2i + 1) → style, normalized. */
  units: Map<number, MarkStyle>;
  /** The canonical ranges of those units: whole words and joined gaps only. */
  ranges: StyledRange[];
};

/** The marks of one paragraph, read from its runs. */
export function readParagraphMarks(
  paragraph: Pick<ParagraphModel, 'charMap' | 'words' | 'gaps'>,
): ParagraphMarks {
  const styles = charMarks(paragraph.charMap);
  const units = styledUnitsFromChars((offset) => styles[offset], paragraph.words, paragraph.gaps);
  return { units, ranges: rangesFromStyledUnits(units, paragraph.words, paragraph.gaps) };
}

/**
 * The initial marks of a document (ERD A.2 "initial rows"): one entry per
 * paragraph that has at least one mark, keyed by paragraphIndex.
 */
export function readDocumentMarks(doc: {
  paragraphs: readonly Pick<ParagraphModel, 'index' | 'charMap' | 'words' | 'gaps'>[];
}): Map<number, ParagraphMarks> {
  const out = new Map<number, ParagraphMarks>();
  for (const paragraph of doc.paragraphs) {
    const marks = readParagraphMarks(paragraph);
    if (marks.units.size > 0) out.set(paragraph.index, marks);
  }
  return out;
}
