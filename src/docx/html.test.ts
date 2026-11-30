import { describe, expect, it } from 'vitest';
import { markStyle } from '@/core/marks';
import type { PastedBlock, PastedParagraph } from './create';
import { backgroundHighlight, msoHighlight, parseColor } from './css';
import { parseHtml, parsePlainText } from './html';

const paragraphs = (html: string) => parseHtml(html).blocks as PastedParagraph[];
const textOf = (block: PastedParagraph) => block.runs.map(({ text }) => text).join('');
const texts = (html: string) => paragraphs(html).map(textOf);
/** The runs of the only paragraph, as [text, mark]. */
const marked = (html: string) => paragraphs(html)[0]!.runs.map(({ text, mark }) => [text, mark]);

const plain = markStyle();
const yellow = markStyle({ highlightColor: 'yellow' });
const olive = markStyle({ highlightColor: 'darkYellow' });

describe('highlight colours', () => {
  it.each([
    ['olive', 'darkYellow'],
    ['darkyellow', 'darkYellow'],
    ['#808000', 'darkYellow'],
    ['yellow', 'yellow'],
    ['lime', 'green'],
    ['green', 'darkGreen'],
    ['aqua', 'cyan'],
    ['silver', 'lightGray'],
    ['red', 'red'],
    ['none', null],
    ['white', null],
  ])('reads mso-highlight:%s as %s', (value, colour) => {
    expect(msoHighlight(value)).toBe(colour);
  });

  it.each([
    ['#808000', 'darkYellow'],
    ['rgb(127, 127, 0)', 'darkYellow'],
    ['#ff0000', 'red'],
    ['#ffffff', undefined],
    ['rgb(244, 244, 244)', undefined],
    ['rgb(13, 17, 23)', undefined],
    ['#000000', 'black'],
  ])('reads a background of %s as %s', (value, colour) => {
    expect(backgroundHighlight(parseColor(value)!)).toBe(colour);
  });

  it('ignores transparent colours', () => {
    expect(parseColor('transparent')).toBeUndefined();
    expect(parseColor('rgba(255, 0, 0, 0)')).toBeUndefined();
  });
});

describe('marks', () => {
  it('reads the background of a span and mso-highlight', () => {
    const html =
      `<p><span style='background:olive;mso-highlight:olive'>one</span> ` +
      `<span style="background-color: rgb(255, 255, 0)">two</span> <mark>three</mark></p>`;
    expect(marked(html)).toEqual([
      ['one', olive],
      [' ', plain],
      ['two', yellow],
      [' ', plain],
      ['three', yellow],
    ]);
  });

  it('keeps the highlight of a parent, and ignores the background of a block', () => {
    expect(marked('<p><span style="background:yellow"><span>in</span></span></p>')).toEqual([
      ['in', yellow],
    ]);
    expect(marked('<div style="background:yellow">box</div>')).toEqual([['box', plain]]);
  });

  it('reads bold, italic and underline from tags and from CSS', () => {
    const html =
      '<p><b>a</b><i>b</i><u>c</u><span style="font-weight:700">d</span>' +
      '<span style="font-style:italic">e</span>' +
      '<span style="text-decoration-line: underline">f</span>' +
      '<span style="text-underline:single">g</span></p>';
    expect(marked(html).map(([text, mark]) => [text, mark])).toEqual([
      ['a', markStyle({ bold: true })],
      ['b', markStyle({ italic: true })],
      ['c', markStyle({ underline: true })],
      ['d', markStyle({ bold: true })],
      ['e', markStyle({ italic: true })],
      ['fg', markStyle({ underline: true })],
    ]);
  });

  it('lets CSS cancel what a tag means, and does not mark a link or a heading', () => {
    expect(marked('<b style="font-weight:normal"><p>docs</p></b>')).toEqual([['docs', plain]]);
    expect(marked('<p><a href="#" style="text-decoration:underline">link</a></p>')).toEqual([
      ['link', plain],
    ]);
    const [heading] = paragraphs('<h2 style="font-weight:bold">Title</h2>');
    expect(heading).toMatchObject({ heading: 2, runs: [{ text: 'Title', mark: plain }] });
  });

  it('reads the classes of a <style> block', () => {
    const html =
      '<html><head><style><!-- p.MsoNormal, li.MsoNormal {font-size:16.0pt;' +
      'font-family:"Times New Roman";} .strong {font-weight:bold} --></style></head>' +
      '<body><p class="MsoNormal"><span class="strong">Big</span></p></body></html>';
    expect(paragraphs(html)[0]!.runs).toEqual([
      { text: 'Big', font: 'Times New Roman', sizePt: 16, mark: markStyle({ bold: true }) },
    ]);
  });
});

describe('text formatting', () => {
  it('keeps the font, the size in points and a readable colour', () => {
    const html =
      '<p><span style="font-family: sans-serif, \'Arial\'; font-size: 20px; color: #1f4e79">a</span>' +
      '<span style="color: rgb(236, 236, 236); font-size: 1.2em">b</span></p>';
    expect(paragraphs(html)[0]!.runs).toEqual([
      { text: 'a', font: 'Arial', sizePt: 15, color: '1F4E79', mark: plain },
      { text: 'b', mark: plain },
    ]);
  });

  it('keeps the alignment', () => {
    expect(paragraphs('<p align="center">a</p><div style="text-align:justify">b</div>')).toEqual([
      expect.objectContaining({ align: 'center' }),
      expect.objectContaining({ align: 'justify' }),
    ]);
  });
});

describe('white space and paragraphs', () => {
  it('collapses source white space like a browser', () => {
    expect(texts('<p>\n  Hello\r\n   <span> big </span>\n world </p>\n<p>Next</p>')).toEqual([
      'Hello big world',
      'Next',
    ]);
  });

  it('keeps the empty paragraphs of the source, not those around the text', () => {
    const html =
      '<p><o:p>&nbsp;</o:p></p><p>a</p><p><o:p>&nbsp;</o:p></p><div><br></div><div></div><p>b</p><br>';
    expect(texts(html)).toEqual(['a', '', '', 'b']);
  });

  it('turns <br> into a line break, except at the end of a block', () => {
    expect(texts('<div>one <br> two<br></div>')).toEqual(['one\ntwo']);
  });

  it('keeps pre-wrap spaces and line breaks, and Word tabs', () => {
    expect(texts('<p style="white-space: pre-wrap">a  b\r\n  c</p>')).toEqual(['a  b\n  c']);
    expect(texts("<p>Name<span style='mso-tab-count:1'>&nbsp;&nbsp; </span>Kam</p>")).toEqual([
      'Name\tKam',
    ]);
  });

  it('turns padding non-breaking spaces into spaces and keeps a single one', () => {
    expect(texts('<p>a&nbsp; &nbsp;b c&nbsp;:</p>')).toEqual(['a   b c :']);
  });

  it('leaves out scripts, styles, pictures and hidden text', () => {
    const html =
      '<!--StartFragment--><script>x()</script><style>p{}</style><p>seen<img src="x" alt="no">' +
      '<span style="display:none">hidden</span></p><!--EndFragment-->';
    expect(texts(html)).toEqual(['seen']);
  });
});

describe('lists', () => {
  it('reads <ul> and <ol>, nested, with a <p> inside an item', () => {
    const content = parseHtml(
      '<ul><li><p>dot</p><ol start="3" type="a"><li>letter</li></ol></li><li>last</li></ul>',
    );
    expect(content.blocks).toEqual([
      expect.objectContaining({ list: { numId: 1, ilvl: 0 } }),
      expect.objectContaining({ list: { numId: 2, ilvl: 1 } }),
      expect.objectContaining({ list: { numId: 1, ilvl: 0 } }),
    ]);
    expect(content.lists.map(({ levels }) => [...levels])).toEqual([
      [[0, { format: 'bullet', start: 1 }]],
      [[1, { format: 'lowerLetter', start: 3 }]],
    ]);
  });

  it('reads the list paragraphs of Word and WPS and drops the written marker', () => {
    const item = (list: string, marker: string, text: string) =>
      `<p class="MsoListParagraph" style="mso-list:${list}"><![if !supportLists]>` +
      `<span style="mso-list:Ignore">${marker}<span>&nbsp;&nbsp; </span></span><![endif]>${text}</p>`;
    const content = parseHtml(
      item('l0 level1 lfo1', '·', 'dot') +
        item('l1 level1 lfo2', '2.', 'two') +
        item('l1 level2 lfo2', 'o', 'sub'),
    );
    expect(content.blocks.map((block) => textOf(block as PastedParagraph))).toEqual([
      'dot',
      'two',
      'sub',
    ]);
    expect(content.lists.map(({ levels }) => [...levels])).toEqual([
      [[0, { format: 'bullet', start: 1 }]],
      [
        [0, { format: 'decimal', start: 2 }],
        [1, { format: 'bullet', start: 1 }],
      ],
    ]);
  });
});

describe('tables', () => {
  it('reads rows, spans and the text of the cells', () => {
    const blocks = parseHtml(
      '<p>before</p><table><thead><tr><th colspan="2">Head</th></tr></thead>' +
        '<tbody><tr><td rowspan="9"><p>a</p></td><td></td></tr><tr><td><b>c</b></td></tr></tbody></table>',
    ).blocks;
    const table = blocks[1] as Extract<PastedBlock, { kind: 'table' }>;
    expect(table.rows.map((row) => row.map((c) => [c.colSpan, c.rowSpan]))).toEqual([
      [[2, 1]],
      [
        [1, 2],
        [1, 1],
      ],
      [[1, 1]],
    ]);
    expect(table.rows[1]![1]!.blocks).toEqual([]);
  });
});

describe('plain text (12.3)', () => {
  it('makes one paragraph per line, with no mark', () => {
    const content = parsePlainText('\r\none\r\n\r\n\ttwo  three\nfour\n\n');
    expect(content.blocks.map((block) => textOf(block as PastedParagraph))).toEqual([
      'one',
      '',
      '\ttwo  three',
      'four',
    ]);
    expect((content.blocks[0] as PastedParagraph).runs[0]!.mark).toEqual(plain);
  });
});
