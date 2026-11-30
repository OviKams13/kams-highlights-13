import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { type MarkStyle, markStyle, normalizeStyled } from '@/core/marks';
import { styled, styledRanges } from '@/core/testing';
import { tokenize } from '@/core/tokenize';
import { joinableFromGaps } from '@/core/units';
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

describe('marks ↔ stored ranges', () => {
  const doc = paragraphs('one two three', '', 'four five');

  it('writes ranges, and no range for a paragraph without marks', () => {
    const marks = new Map([[0, styled([0, 1, 2])]]);
    expect([...rangesToStore(doc, marks, [0, 2])]).toEqual([
      [0, styledRanges([[0, 7]])],
      [2, []],
    ]);
  });

  it('keeps the style of each unit, merging neighbours of the same style', () => {
    const red = markStyle({ highlightColor: 'red', bold: true });
    const marks = new Map([
      [
        0,
        new Map<number, MarkStyle>([
          [0, red],
          [1, red],
          [2, red],
          [4, markStyle({ italic: true })],
        ]),
      ],
    ]);
    expect(rangesToStore(doc, marks, [0]).get(0)).toEqual([
      { start: 0, end: 7, style: red },
      { start: 8, end: 13, style: markStyle({ italic: true }) },
    ]);
  });

  it('reads them back in document order', () => {
    const stored = new Map([
      [2, styledRanges([[0, 4]])],
      [0, styledRanges([[4, 7]])],
    ]);
    expect([...unitsFromStored(doc, stored)]).toEqual([
      [0, styled([2])],
      [2, styled([0])],
    ]);
  });

  it('ignores a row without a paragraph or without a word', () => {
    const stored = new Map([
      [1, styledRanges([[0, 4]])],
      [9, styledRanges([[0, 4]])],
    ]);
    expect(unitsFromStored(doc, stored).size).toBe(0);
    expect(rangesToStore(doc, new Map(), [9]).size).toBe(0);
  });

  it('gives back exactly what was marked, styles included', () => {
    const [paragraph] = paragraphs('a bb, ccc — dddd');
    const style = fc.record({
      highlightColor: fc.constantFrom(null, 'darkYellow', 'red', 'yellow'),
      bold: fc.boolean(),
      underline: fc.boolean(),
      italic: fc.boolean(),
    });
    fc.assert(
      fc.property(fc.array(fc.tuple(fc.integer({ min: 0, max: 6 }), style)), (entries) => {
        const valid = normalizeStyled(
          entries,
          paragraph!.words.length,
          joinableFromGaps(paragraph!.gaps),
        );
        const stored = rangesToStore([paragraph!], new Map([[0, valid]]), [0]);
        expect(unitsFromStored([paragraph!], stored).get(0) ?? new Map()).toEqual(valid);
      }),
    );
  });
});
