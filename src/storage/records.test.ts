import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { tokenize } from '@/core/tokenize';
import { joinableFromGaps, normalizeMarks } from '@/core/units';
import { PREVIEW_LENGTH, previewText, rangesToStore, unitsFromStored } from './records';

const paragraphs = (...texts: string[]) => texts.map((text) => tokenize(text, []));
const lines = (...texts: string[]) => texts.map((text) => ({ text }));

describe('preview', () => {
  it('puts the first paragraphs on one line', () => {
    expect(previewText(lines('  Hello\t world ', '', 'again\n!'))).toBe('Hello world again !');
  });

  it('stops at 120 characters, never inside a surrogate pair', () => {
    expect(previewText(lines('a'.repeat(500)))).toHaveLength(PREVIEW_LENGTH);
    const cut = previewText(lines(`${'a'.repeat(PREVIEW_LENGTH - 1)}😀`));
    expect(cut).toBe('a'.repeat(PREVIEW_LENGTH - 1));
  });

  it('is empty for a document without text', () => {
    expect(previewText(lines('', '   '))).toBe('');
  });
});

describe('units ↔ stored ranges', () => {
  const doc = paragraphs('one two three', '', 'four five');

  it('writes ranges, and no range for a paragraph without highlight', () => {
    const marks = new Map([[0, [0, 1, 2]]]);
    expect([...rangesToStore(doc, marks, [0, 2])]).toEqual([
      [0, [[0, 7]]],
      [2, []],
    ]);
  });

  it('reads them back in document order', () => {
    const stored = new Map([
      [2, [[0, 4] as [number, number]]],
      [0, [[4, 7] as [number, number]]],
    ]);
    expect([...unitsFromStored(doc, stored)]).toEqual([
      [0, [2]],
      [2, [0]],
    ]);
  });

  it('ignores a row without a paragraph or without a word', () => {
    const stored = new Map<number, [number, number][]>([
      [1, [[0, 4]]],
      [9, [[0, 4]]],
    ]);
    expect(unitsFromStored(doc, stored).size).toBe(0);
    expect(rangesToStore(doc, new Map(), [9]).size).toBe(0);
  });

  it('gives back exactly what was highlighted', () => {
    const [paragraph] = paragraphs('a bb, ccc — dddd');
    fc.assert(
      fc.property(fc.uniqueArray(fc.integer({ min: 0, max: 6 })), (units) => {
        const valid = normalizeMarks(
          units,
          paragraph!.words.length,
          joinableFromGaps(paragraph!.gaps),
        );
        const stored = rangesToStore([paragraph!], new Map([[0, valid]]), [0]);
        expect(unitsFromStored([paragraph!], stored).get(0) ?? []).toEqual(valid);
      }),
    );
  });
});
