import { describe, expect, it } from 'vitest';
import { type MarkStyle, markStyle } from '@/core/marks';
import { DY as DY_STYLE, styledRanges } from '@/core/testing';
import { tokenize } from '@/core/tokenize';
import { flattenParagraph } from './paragraphs';
import { readParagraphMarks } from './read-marks';
import { firstParagraph } from './testing';
import { applyMarks } from './write';
import { W, wAttr, wChild } from './xml';

const DY = '<w:highlight w:val="darkYellow"/>';
const run = (text: string, rPr = '', attrs = '') =>
  `<w:r${attrs}>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** Applies `ranges` (all with `style`, Dark Yellow by default) to a one-paragraph body. */
function apply(content: string, ranges: [number, number][], style: MarkStyle = DY_STYLE): Element {
  const p = firstParagraph(`<w:p>${content}</w:p>`);
  applyMarks(p, styledRanges(ranges, style));
  return p;
}

const runsOf = (p: Element) => Array.from(p.getElementsByTagNameNS(W, 'r'));
/** [text, highlight] of each run. */
const view = (p: Element) =>
  runsOf(p).map((r) => [
    r.textContent,
    wAttr(wChild(wChild(r, 'rPr'), 'highlight'), 'val') ?? null,
  ]);
const rPrNames = (r: Element) => Array.from(wChild(r, 'rPr')?.children ?? [], (c) => c.nodeName);
const serialize = (node: Node) => new XMLSerializer().serializeToString(node);

/** [text, mark as "colour B U I"] of each run, read from the raw rPr. */
const marksView = (p: Element) =>
  runsOf(p).map((r) => {
    const rPr = wChild(r, 'rPr');
    const flag = (local: string, letter: string) => {
      const el = wChild(rPr, local);
      if (!el) return '';
      const val = wAttr(el, 'val');
      return val === undefined || !['0', 'false', 'off', 'none'].includes(val) ? ` ${letter}` : '';
    };
    const colour = wAttr(wChild(rPr, 'highlight'), 'val') ?? '';
    return [r.textContent, `${colour}${flag('b', 'B')}${flag('u', 'U')}${flag('i', 'I')}`.trim()];
  });

describe('applyMarks: splitting runs', () => {
  it('splits a run at the range boundaries', () => {
    const p = apply(run(' from Cyprus International University, '), [[6, 26]]);
    expect(view(p)).toEqual([
      [' from ', null],
      ['Cyprus International', 'darkYellow'],
      [' University, ', null],
    ]);
  });

  it('gives every piece a deep copy of the rPr and the attributes of the run', () => {
    const rPr =
      '<w:rFonts w:ascii="Times New Roman"/><w:sz w:val="32"/><w:lang w:val="en-US"/>' +
      '<w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:noFill/></w14:textFill>';
    const p = firstParagraph(`<w:p>${run('one two three', rPr, ' w:rsidR="00AA"')}</w:p>`);
    const original = serialize(wChild(runsOf(p)[0], 'rPr')!);
    applyMarks(p, styledRanges([[4, 7]]));

    const runs = runsOf(p);
    expect(runs).toHaveLength(3);
    for (const r of runs) {
      expect(wAttr(r, 'rsidR')).toBe('00AA');
      const copy = wChild(r, 'rPr')!.cloneNode(true) as Element;
      wChild(copy, 'highlight')?.remove();
      expect(serialize(copy)).toBe(original);
    }
  });

  it('keeps the text and adds xml:space="preserve" only where a piece needs it', () => {
    const p = apply(run('one two three'), [[4, 7]]);
    expect(flattenParagraph(p).text).toBe('one two three');
    const texts = Array.from(p.getElementsByTagNameNS(W, 't'));
    expect(texts.map((t) => [t.textContent, t.getAttribute('xml:space')])).toEqual([
      ['one ', 'preserve'],
      ['two', null],
      [' three', 'preserve'],
    ]);
  });

  it('merges adjacent content with the same state into one run', () => {
    const p = apply('<w:r><w:t>ab </w:t><w:t>cd</w:t><w:tab/><w:t>ef</w:t></w:r>', [[0, 5]]);
    expect(view(p)).toEqual([
      ['ab cd', 'darkYellow'],
      ['ef', null],
    ]);
    expect(Array.from(runsOf(p)[1]!.children, (c) => c.localName)).toEqual(['tab', 't']);
  });

  it('splits around tab, br and noBreakHyphen according to their own state', () => {
    const content = '<w:r><w:t>a</w:t><w:noBreakHyphen/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>';
    const p = apply(content, [[0, 3]]);
    expect(runsOf(p).map((r) => Array.from(r.children, (c) => c.localName))).toEqual([
      ['rPr', 't', 'noBreakHyphen', 't'],
      ['br', 't'],
    ]);
  });

  it('keeps content without characters with the piece before it, or with the first one', () => {
    const content =
      '<w:r><w:lastRenderedPageBreak/><w:t>high</w:t><w:softHyphen/><w:t>light on</w:t></w:r>';
    const p = apply(content, [[0, 9]]);
    expect(runsOf(p).map((r) => Array.from(r.children, (c) => c.localName))).toEqual([
      ['rPr', 'lastRenderedPageBreak', 't', 'softHyphen', 't'],
      ['t'],
    ]);
    expect(view(p)).toEqual([
      ['highlight', 'darkYellow'],
      [' on', null],
    ]);
  });

  it('splits runs inside a hyperlink in place', () => {
    const p = apply(`<w:hyperlink>${run('our website')}</w:hyperlink>${run(' now')}`, [[0, 3]]);
    const link = wChild(p, 'hyperlink')!;
    expect(runsOf(link).map((r) => r.textContent)).toEqual(['our', ' website']);
    expect(flattenParagraph(p).text).toBe('our website now');
  });
});

describe('applyMarks: highlight values', () => {
  it('removes darkYellow, and the rPr that only held it', () => {
    const p = apply(run('word', DY), []);
    expect(view(p)).toEqual([['word', null]]);
    expect(wChild(runsOf(p)[0], 'rPr')).toBeUndefined();
  });

  it('V2: removes another colour outside the marks too, and replaces it on wanted pieces', () => {
    // Every colour is a mark since phase 11: a colour that stays is in the marks.
    const p = apply(run('very urgent task', '<w:highlight w:val="yellow"/>'), [[5, 11]]);
    expect(view(p)).toEqual([
      ['very ', null],
      ['urgent', 'darkYellow'],
      [' task', null],
    ]);
  });

  it('leaves a colour that is in the marks as it is', () => {
    const p = firstParagraph(`<w:p>${run('very urgent', '<w:highlight w:val="yellow"/>')}</w:p>`);
    const before = serialize(p);
    applyMarks(p, styledRanges([[0, 11]], markStyle({ highlightColor: 'yellow' })));
    expect(serialize(p)).toBe(before);
  });

  it('writes Red as w:val="red"', () => {
    const p = apply(run('word'), [[0, 4]], markStyle({ highlightColor: 'red' }));
    expect(view(p)).toEqual([['word', 'red']]);
  });

  it('inserts w:highlight in schema order: after sz/szCs, before u, shd, lang and w14:*', () => {
    const rPr =
      '<w:color w:val="000000"/><w:sz w:val="32"/><w:szCs w:val="32"/><w:u w:val="single"/>' +
      '<w:shd w:val="clear"/><w:vertAlign w:val="baseline"/><w:lang w:val="en-US"/>';
    const p = apply(
      run('word', rPr),
      [[0, 4]],
      markStyle({ highlightColor: 'darkYellow', underline: true }),
    );
    expect(rPrNames(runsOf(p)[0]!)).toEqual([
      'w:color',
      'w:sz',
      'w:szCs',
      'w:highlight',
      'w:u',
      'w:shd',
      'w:vertAlign',
      'w:lang',
    ]);
  });

  it.each([
    ['<w:lang w:val="en-US"/>', ['w:highlight', 'w:lang']],
    ['<w:eastAsianLayout w:id="1"/>', ['w:highlight', 'w:eastAsianLayout']],
    [
      '<w14:ligatures xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/>',
      ['w:highlight', 'w14:ligatures'],
    ],
    ['<w:b/>', ['w:b', 'w:highlight']],
  ])('inserts w:highlight correctly next to %s', (rPr, expected) => {
    const bold = rPr === '<w:b/>';
    const p = apply(run('word', rPr), [[0, 4]], markStyle({ highlightColor: 'darkYellow', bold }));
    expect(rPrNames(runsOf(p)[0]!)).toEqual(expected);
  });

  it('creates the rPr as the first child when the run has none', () => {
    const p = apply(run('word'), [[0, 4]]);
    const r = runsOf(p)[0]!;
    expect(r.firstElementChild?.localName).toBe('rPr');
    expect(view(p)).toEqual([['word', 'darkYellow']]);
  });

  it('only touches the direct rPr, not a tracked rPrChange', () => {
    const rPr = `<w:b/>${DY}<w:rPrChange w:id="1"><w:rPr>${DY}</w:rPr></w:rPrChange>`;
    const p = apply(run('word', rPr), [[0, 4]], markStyle({ bold: true }));
    expect(rPrNames(runsOf(p)[0]!)).toEqual(['w:b', 'w:rPrChange']);
    expect(p.getElementsByTagNameNS(W, 'highlight')).toHaveLength(1);
  });

  it('leaves a run that is already right, and a run without text, byte identical', () => {
    const content =
      run('marked', DY) +
      run(' plain ', '<w:b/>') +
      `<w:r><w:rPr>${DY}</w:rPr><w:fldChar w:fldCharType="begin"/></w:r>`;
    const p = firstParagraph(`<w:p><w:pPr><w:rPr>${DY}</w:rPr></w:pPr>${content}</w:p>`);
    const before = serialize(p);
    applyMarks(p, [
      ...styledRanges([[0, 6]]),
      ...styledRanges([[6, 13]], markStyle({ bold: true })),
    ]);
    expect(serialize(p)).toBe(before);
  });

  it('uses the prefix of the document', () => {
    const xml = new DOMParser().parseFromString(
      `<x:document xmlns:x="${W}"><x:body><x:p><x:r><x:t>one two</x:t></x:r></x:p></x:body></x:document>`,
      'application/xml',
    );
    const p = xml.getElementsByTagNameNS(W, 'p')[0]!;
    applyMarks(p, styledRanges([[0, 3]], markStyle({ highlightColor: 'red', bold: true })));
    expect(serialize(p)).toContain('<x:rPr><x:b/><x:highlight x:val="red"/></x:rPr>');
  });
});

describe('applyMarks: bold, underline, italic (phase 11.2)', () => {
  const ALL = markStyle({ highlightColor: 'red', bold: true, underline: true, italic: true });

  it('writes w:b, w:i, w:highlight and w:u in schema order', () => {
    const rPr =
      '<w:rFonts w:ascii="Times New Roman"/><w:color w:val="111111"/><w:sz w:val="32"/>' +
      '<w:szCs w:val="32"/><w:shd w:val="clear"/><w:lang w:val="en-US"/>';
    const p = apply(run('word', rPr), [[0, 4]], ALL);
    expect(rPrNames(runsOf(p)[0]!)).toEqual([
      'w:rFonts',
      'w:b',
      'w:i',
      'w:color',
      'w:sz',
      'w:szCs',
      'w:highlight',
      'w:u',
      'w:shd',
      'w:lang',
    ]);
    expect(serialize(runsOf(p)[0]!)).toContain('<w:u w:val="single"/>');
  });

  it('inserts w:b and w:i before bCs and iCs, which stay', () => {
    const p = apply(run('word', '<w:bCs/><w:iCs/>'), [[0, 4]], ALL);
    expect(rPrNames(runsOf(p)[0]!)).toEqual(['w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:highlight', 'w:u']);
  });

  it('splits a run where only bold, underline or italic changes', () => {
    const p = firstParagraph(`<w:p>${run('one two three four')}</w:p>`);
    applyMarks(p, [
      { start: 0, end: 3, style: markStyle({ bold: true }) },
      { start: 4, end: 7, style: markStyle({ underline: true, italic: true }) },
      { start: 8, end: 13, style: ALL },
    ]);
    expect(marksView(p)).toEqual([
      ['one', 'B'],
      [' ', ''],
      ['two', 'U I'],
      [' ', ''],
      ['three', 'red B U I'],
      [' four', ''],
    ]);
    expect(flattenParagraph(p).text).toBe('one two three four');
  });

  it('removes bold, underline and italic that are on, and the rPr left empty', () => {
    const p = apply(run('word', '<w:b/><w:i w:val="1"/><w:u w:val="double"/>'), []);
    expect(marksView(p)).toEqual([['word', '']]);
    expect(wChild(runsOf(p)[0], 'rPr')).toBeUndefined();
  });

  it('keeps an explicit "off" when the property is not wanted', () => {
    const rPr =
      '<w:b w:val="0"/><w:i w:val="false"/><w:highlight w:val="none"/><w:u w:val="none"/>';
    const p = firstParagraph(`<w:p>${run('word', rPr)}</w:p>`);
    const before = serialize(p);
    applyMarks(p, []);
    expect(serialize(p)).toBe(before);
  });

  it('turns an explicit "off" on when the property is wanted', () => {
    const rPr =
      '<w:b w:val="0"/><w:i w:val="false"/><w:highlight w:val="none"/><w:u w:val="none"/>';
    const p = apply(run('word', rPr), [[0, 4]], ALL);
    expect(rPrNames(runsOf(p)[0]!)).toEqual(['w:b', 'w:i', 'w:highlight', 'w:u']);
    expect(marksView(p)).toEqual([['word', 'red B U I']]);
  });

  it('keeps an underline of another kind (double, wave) when underline is wanted', () => {
    const p = firstParagraph(`<w:p>${run('word', '<w:u w:val="wave" w:color="FF0000"/>')}</w:p>`);
    const before = serialize(p);
    applyMarks(p, styledRanges([[0, 4]], markStyle({ underline: true })));
    expect(serialize(p)).toBe(before);
  });

  it('removes only the properties that are not wanted', () => {
    const p = apply(
      run('word', `<w:b/>${DY}<w:u w:val="single"/>`),
      [[0, 4]],
      markStyle({ bold: true }),
    );
    expect(marksView(p)).toEqual([['word', 'B']]);
  });

  it('reads back with exactly the marks it was given', () => {
    const p = firstParagraph(
      `<w:p>${run('alpha beta', '<w:b/>')}${run(' gamma delta', '<w:highlight w:val="yellow"/><w:i/>')}</w:p>`,
    );
    const wanted = [
      { start: 0, end: 5, style: markStyle({ highlightColor: 'red' }) },
      { start: 6, end: 16, style: markStyle({ underline: true, bold: true }) },
    ];
    applyMarks(p, wanted);
    const flat = flattenParagraph(p);
    const tokens = tokenize(flat.text, flat.hardBreaks);
    expect(readParagraphMarks({ charMap: flat.charMap, ...tokens }).ranges).toEqual(wanted);
  });
});
