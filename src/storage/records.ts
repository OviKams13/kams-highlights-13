/**
 * Between the open document and its database rows: pure functions.
 * Marks are stored as styled character ranges (D-07, phase 11) and used as units.
 */
import {
  countHighlightedWords,
  rangesFromStyledUnits,
  type StyledRange,
  type StyledUnits,
  styledUnitsFromRanges,
} from '@/core/marks';
import { TOKENIZER_VERSION } from '@/core/tokenize';
import { DOCX_MIME } from '@/docx/export';
import { readDocumentMarks } from '@/docx/read-marks';
import type { DocModel, ParagraphModel } from '@/docx/types';
import type { DocumentRow, RangesByParagraph } from './db';

export const PREVIEW_LENGTH = 120;

/** What the conversions need to know about a paragraph. */
export type Tokenized = Pick<ParagraphModel, 'words' | 'gaps'>;

type Units = ReadonlyMap<number, StyledUnits>;

const NO_MARKS: StyledUnits = new Map();

/** The first characters of the text, on one line. */
export function previewText(paragraphs: readonly Pick<ParagraphModel, 'text'>[]): string {
  let text = '';
  for (const paragraph of paragraphs) {
    const line = paragraph.text.replace(/\s+/g, ' ').trim();
    if (line) text += text ? ` ${line}` : line;
    if (text.length >= PREVIEW_LENGTH) break;
  }
  // Never half of a surrogate pair (an emoji, some rare characters).
  return text
    .slice(0, PREVIEW_LENGTH)
    .replace(/[\uD800-\uDBFF]$/, '')
    .trimEnd();
}

/** The rows of a file imported for the first time (ERD A.1 and A.2). */
export function newDocumentRecord(
  doc: DocModel,
  now = Date.now(),
): { row: DocumentRow; ranges: Map<number, StyledRange[]> } {
  const marks = readDocumentMarks(doc);
  const units = new Map(Array.from(marks, ([index, paragraph]) => [index, paragraph.units]));
  const row: DocumentRow = {
    id: doc.id,
    name: doc.name,
    size: doc.size,
    file: new Blob([new Uint8Array(doc.bytes)], { type: DOCX_MIME }),
    tokenizerVersion: TOKENIZER_VERSION,
    paragraphCount: doc.paragraphs.filter(({ words }) => words.length > 0).length,
    wordCount: doc.paragraphs.reduce((total, { words }) => total + words.length, 0),
    markedWordCount: countHighlightedWords(units),
    preview: previewText(doc.paragraphs),
    importedAt: now,
    updatedAt: now,
    lastOpenedAt: now,
    ...(doc.origin && { origin: doc.origin }),
  };
  const ranges = new Map(Array.from(marks, ([index, paragraph]) => [index, paragraph.ranges]));
  return { row, ranges };
}

/** Stored ranges → marks per paragraph. Rows that mark no word are dropped. */
export function unitsFromStored(
  paragraphs: readonly Tokenized[],
  ranges: RangesByParagraph,
): Map<number, StyledUnits> {
  const marks = new Map<number, StyledUnits>();
  for (const [index, paragraphRanges] of [...ranges].sort((a, b) => a[0] - b[0])) {
    const paragraph = paragraphs[index];
    if (!paragraph) continue;
    const units = styledUnitsFromRanges(paragraphRanges, paragraph.words, paragraph.gaps);
    if (units.size > 0) marks.set(index, units);
  }
  return marks;
}

/** Marks → ranges for the paragraphs to write; no ranges means "delete the row". */
export function rangesToStore(
  paragraphs: readonly Tokenized[],
  marks: Units,
  indices: Iterable<number>,
): Map<number, StyledRange[]> {
  const out = new Map<number, StyledRange[]>();
  for (const index of indices) {
    const paragraph = paragraphs[index];
    if (!paragraph) continue;
    const units = marks.get(index) ?? NO_MARKS;
    out.set(index, rangesFromStyledUnits(units, paragraph.words, paragraph.gaps));
  }
  return out;
}
