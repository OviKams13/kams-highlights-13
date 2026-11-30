import { describe, expect, it } from 'vitest';
import { markStyle } from '@/core/marks';
import { DY, styled, styledRanges, unitsOf } from '@/core/testing';
import { tokenize } from '@/core/tokenize';
import { flattenParagraph } from './paragraphs';
import { charMarks, directStyle, readDocumentMarks, readParagraphMarks } from './read-marks';
import { firstParagraph } from './testing';
import { wChild } from './xml';

const plain = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const withRPr = (text: string, rPr: string) =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const hl = (text: string, colour = 'darkYellow') =>
  withRPr(text, `<w:sz w:val="32"/><w:highlight w:val="${colour}"/><w:lang w:val="en-US"/>`);

/** Flattens + tokenizes one paragraph built from run XML. */
function paragraph(runs: string) {
  const flat = flattenParagraph(firstParagraph(`<w:p>${runs}</w:p>`));
  return { ...flat, ...tokenize(flat.text, flat.hardBreaks) };
}

const RED = markStyle({ highlightColor: 'red' });
const YELLOW = markStyle({ highlightColor: 'yellow' });
const BOLD = markStyle({ bold: true });

describe('directStyle (phase 11.3)', () => {
  const rPrOf = (rPr: string) =>
    wChild(wChild(firstParagraph(`<w:p>${withRPr('x', rPr)}</w:p>`), 'r'), 'rPr');

  it('reads any highlight colour, bold, italic and underline from the direct rPr', () => {
    expect(directStyle(rPrOf('<w:highlight w:val="black"/>'))).toEqual(
      markStyle({ highlightColor: 'black' }),
    );
    expect(directStyle(rPrOf('<w:b/><w:i/><w:u w:val="double"/>'))).toEqual(
      markStyle({ bold: true, italic: true, underline: true }),
    );
    expect(directStyle(undefined)).toEqual(markStyle());
  });

  it('treats explicit "off" values as no mark', () => {
    expect(
      directStyle(
        rPrOf('<w:b w:val="0"/><w:i w:val="false"/><w:u w:val="none"/><w:highlight w:val="none"/>'),
      ),
    ).toEqual(markStyle());
  });

  it('ignores bCs / iCs (complex script) and the paragraph mark', () => {
    expect(directStyle(rPrOf('<w:bCs/><w:iCs/>'))).toEqual(markStyle());
  });
});

describe('charMarks', () => {
  it('gives each character the mark of its run, any colour', () => {
    const p = paragraph(plain('a ') + hl('bc') + hl('d', 'yellow') + withRPr('e', '<w:b/>'));
    expect(charMarks(p.charMap)).toEqual([markStyle(), markStyle(), DY, DY, YELLOW, BOLD]);
  });
});

describe('readParagraphMarks', () => {
  it('reads whole words and joined gaps, like the prototype', () => {
    const p = paragraph(hl("I'm") + plain(' a ') + hl('Software Engineering') + plain(' graduate'));
    expect(readParagraphMarks(p)).toEqual({
      units: styled([0, 4, 5, 6]),
      ranges: styledRanges([
        [0, 3],
        [6, 26],
      ]),
    });
  });

  it('reads a word split over two highlighted runs as one mark', () => {
    const p = paragraph(plain('the ') + hl('Engin') + hl('eering') + plain(' team'));
    expect(unitsOf(readParagraphMarks(p).units)).toEqual([2]);
  });

  it('rounds a partial highlight up to the whole word (decision 2026-11-27)', () => {
    const p = paragraph(plain('from ') + hl('Cyprus') + plain("'s campus"));
    expect(readParagraphMarks(p)).toEqual({ units: styled([2]), ranges: styledRanges([[5, 13]]) });
  });

  it('drops a WPS trailing-space highlight', () => {
    const p = paragraph(hl('word ') + plain('next'));
    expect(readParagraphMarks(p)).toEqual({ units: styled([0]), ranges: styledRanges([[0, 4]]) });
  });

  it('never joins over a tab or a line break', () => {
    const p = paragraph(
      hl('one') + '<w:r><w:rPr><w:highlight w:val="darkYellow"/></w:rPr><w:tab/></w:r>' + hl('two'),
    );
    expect(p.text).toBe('one\ttwo');
    expect(unitsOf(readParagraphMarks(p).units)).toEqual([0, 2]);
  });

  it('V2: reads every highlight colour as a mark, and joins only the same colour', () => {
    const p = paragraph(hl('urgent', 'yellow') + plain(' ') + hl('deadline matters'));
    expect(readParagraphMarks(p).units).toEqual(
      new Map([
        [0, YELLOW],
        [2, DY],
        [3, DY],
        [4, DY],
      ]),
    );
    const q = paragraph(hl('red', 'red') + hl(' ', 'red') + hl('black', 'black'));
    expect(readParagraphMarks(q).units).toEqual(
      new Map([
        [0, RED],
        [2, markStyle({ highlightColor: 'black' })],
      ]),
    );
  });

  it('gives a word the colour that covers most of it', () => {
    const p = paragraph(hl('yellow', 'yellow') + hl('darkYellow'));
    expect(readParagraphMarks(p).units).toEqual(styled([0]));
  });

  it('reads bold, underline and italic per run; a word takes them when one character has them', () => {
    const p = paragraph(
      withRPr('very', '<w:b/>') +
        withRPr(' ', '<w:b/>') +
        withRPr('impor', '<w:b/><w:i/><w:highlight w:val="red"/>') +
        withRPr('tant', '<w:highlight w:val="red"/><w:u w:val="single"/>') +
        plain(' thing'),
    );
    expect(readParagraphMarks(p).units).toEqual(
      new Map([
        [0, BOLD],
        [1, BOLD],
        [2, markStyle({ highlightColor: 'red', bold: true, italic: true, underline: true })],
      ]),
    );
  });

  it('a gap keeps only what all its characters and both its words share', () => {
    // Both words Dark Yellow + bold, the space Dark Yellow only: joined in Dark Yellow.
    const both = markStyle({ highlightColor: 'darkYellow', bold: true });
    const p = paragraph(
      withRPr('Cyprus', `<w:b/>${'<w:highlight w:val="darkYellow"/>'}`) +
        hl(' ') +
        withRPr('International', `<w:b/>${'<w:highlight w:val="darkYellow"/>'}`),
    );
    expect(readParagraphMarks(p).units).toEqual(
      new Map([
        [0, both],
        [1, DY],
        [2, both],
      ]),
    );
    expect(readParagraphMarks(p).ranges).toEqual([
      { start: 0, end: 6, style: both },
      { start: 6, end: 7, style: DY },
      { start: 7, end: 20, style: both },
    ]);
  });

  it('formatting from a style is not a mark', () => {
    const p = paragraph(withRPr('linked', '<w:rStyle w:val="Hyperlink"/>') + plain(' text'));
    expect(readParagraphMarks(p).units.size).toBe(0);
  });
});

describe('readDocumentMarks', () => {
  it('keeps only the paragraphs that have marks, keyed by paragraphIndex', () => {
    const paragraphs = [
      paragraph(plain('none here')),
      paragraph(''),
      paragraph(hl('yes') + plain(' no')),
    ].map((p, index) => ({ ...p, index }));
    const marks = readDocumentMarks({ paragraphs });
    expect([...marks.keys()]).toEqual([2]);
    expect(marks.get(2)).toEqual({ units: styled([0]), ranges: styledRanges([[0, 3]]) });
  });
});
