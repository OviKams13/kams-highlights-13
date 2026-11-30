import { describe, expect, it } from 'vitest';
import { HIGHLIGHT_HEX, markStyle, type StyledUnits } from '@/core/marks';
import { msoHighlight } from '@/docx/css';
import type { DocumentMarks } from '@/docx/export';
import { openDocx } from '@/docx/open';
import { openPasted } from '@/docx/paste';
import { documentXml, makeDocx } from '@/docx/testing';
import { W } from '@/docx/xml';
import { clipboardContent, MSO_HIGHLIGHT } from './clipboardContent';
import { initialMarksState } from './marksState';

const run = (text: string, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string, pPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const item = (text: string, numId: number, ilvl = 0) =>
  p(run(text), `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`);
const cell = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;

const level = (ilvl: number, format: string, start = 1) =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="${start}"/><w:numFmt w:val="${format}"/>` +
  `<w:lvlText w:val="%${ilvl + 1}."/></w:lvl>`;
const NUMBERING =
  `<w:numbering xmlns:w="${W}">` +
  `<w:abstractNum w:abstractNumId="0">${level(0, 'bullet')}${level(1, 'bullet')}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="1">${level(0, 'decimal')}${level(1, 'lowerLetter')}</w:abstractNum>` +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
  '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
  '</w:numbering>';
const STYLES =
  `<w:styles xmlns:w="${W}">` +
  '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 1"/>' +
  '<w:rPr><w:b/></w:rPr></w:style></w:styles>';

async function open(body: string) {
  const bytes = await makeDocx({
    'word/document.xml': documentXml(body),
    'word/styles.xml': STYLES,
    'word/numbering.xml': NUMBERING,
  });
  return openDocx(bytes, 'answer.docx');
}

/** The clipboard content of a document with the marks it opens with, or `marks`. */
async function copy(body: string, marks?: DocumentMarks) {
  const doc = await open(body);
  const content = clipboardContent(doc, marks ?? initialMarksState(doc).marks);
  const page = new DOMParser().parseFromString(content.html, 'text/html');
  return { ...content, doc, page };
}

/** The `style` of the span whose text is `text`. */
function styleOf(page: Document, text: string): string {
  const span = Array.from(page.querySelectorAll('span')).find((s) => s.textContent === text);
  if (!span) throw new Error(`no span “${text}”`);
  return span.getAttribute('style') ?? '';
}

const units = (...entries: [number, Parameters<typeof markStyle>[0]][]): StyledUnits =>
  new Map(entries.map(([unit, style]) => [unit, markStyle(style)]));

describe('MSO_HIGHLIGHT', () => {
  it('names every highlight colour so that the paste reader finds it again', () => {
    for (const color of Object.keys(HIGHLIGHT_HEX)) {
      const name = MSO_HIGHLIGHT[color]!;
      expect(msoHighlight(name)).toBe(color === 'white' ? null : color);
    }
  });
});

describe('clipboardContent: marks', () => {
  it('writes a highlight as background-color and mso-highlight', async () => {
    const { page } = await copy(
      p(run('Very pleased today')),
      new Map([[0, units([2, { highlightColor: 'darkYellow' }], [4, { highlightColor: 'red' }])]]),
    );
    expect(styleOf(page, 'pleased')).toBe('background-color:#808000;mso-highlight:olive');
    expect(styleOf(page, 'today')).toBe('background-color:#ff0000;mso-highlight:red');
    expect(styleOf(page, 'Very ')).toBe('');
  });

  it('writes bold, underline and italic', async () => {
    const { page } = await copy(
      p(run('one two three')),
      new Map([[0, units([0, { bold: true }], [2, { underline: true }], [4, { italic: true }])]]),
    );
    expect(styleOf(page, 'one')).toBe('font-weight:bold');
    expect(styleOf(page, 'two')).toBe('text-decoration:underline');
    expect(styleOf(page, 'three')).toBe('font-style:italic');
  });

  it('puts a joined gap in one span with its two words', async () => {
    const dark = { highlightColor: 'darkYellow' };
    const { page } = await copy(
      p(run('real estate platform')),
      new Map([[0, units([0, dark], [1, dark], [2, dark])]]),
    );
    expect(styleOf(page, 'real estate')).toContain('mso-highlight:olive');
    expect(styleOf(page, ' platform')).toBe('');
  });

  it('uses the marks of the editor, not those of the file', async () => {
    const body = p(run('old', '<w:highlight w:val="yellow"/><w:b/>') + run(' new'));
    const { html, page } = await copy(body, new Map([[0, units([2, { highlightColor: 'red' }])]]));
    expect(html).not.toContain('mso-highlight:yellow');
    expect(html).not.toContain('font-weight:bold');
    expect(styleOf(page, 'new')).toContain('mso-highlight:red');
  });

  it('leaves the open document as it was', async () => {
    const doc = await open(p(run('one two')));
    const before = new XMLSerializer().serializeToString(doc.xml);
    clipboardContent(doc, new Map([[0, units([0, { bold: true }])]]));
    expect(new XMLSerializer().serializeToString(doc.xml)).toBe(before);
  });
});

describe('clipboardContent: the document', () => {
  it('keeps font, size, text colour, alignment and indentation', async () => {
    const rPr = '<w:rFonts w:ascii="Times New Roman"/><w:color w:val="1F4E79"/><w:sz w:val="32"/>';
    const { page } = await copy(
      p(run('text', rPr), '<w:ind w:left="720" w:firstLine="360"/><w:jc w:val="both"/>'),
    );
    expect(styleOf(page, 'text')).toBe(
      "font-family:'Times New Roman';font-size:16pt;color:#1F4E79",
    );
    expect(page.querySelector('p')!.getAttribute('style')).toBe(
      'margin:0;margin-left:36pt;text-indent:18pt;text-align:justify',
    );
  });

  it('writes headings, and says when a part of one is not bold', async () => {
    const heading = '<w:pStyle w:val="2"/>';
    const { page } = await copy(
      p(run('Title '), heading) + p(run('light', '<w:b w:val="0"/>'), heading),
    );
    const [first, second] = Array.from(page.querySelectorAll('h1 span'));
    expect(first!.getAttribute('style')).toBe('font-weight:bold');
    expect(second!.getAttribute('style')).toBe('font-weight:normal');
  });

  it('escapes the text', async () => {
    const { page, html } = await copy(p(run('a &lt;b&gt; &amp; "c"')));
    expect(page.body.textContent).toBe('a <b> & "c"');
    expect(html).not.toContain('<b>');
  });

  it('keeps series of spaces, tabs, line breaks and empty paragraphs', async () => {
    const { page, text } = await copy(
      p(run('  a   b') + '<w:r><w:tab/><w:t>c</w:t><w:br/><w:t>d</w:t></w:r>') +
        p('') +
        p(run('e')),
    );
    const [first, empty] = Array.from(page.querySelectorAll('p'));
    expect(first!.textContent).toBe('  a   b\tcd');
    expect(first!.querySelector('br')).not.toBeNull();
    expect(first!.querySelector('[style^="mso-tab-count"]')).not.toBeNull();
    expect(empty!.textContent).toBe(' ');
    expect(text).toBe('  a   b\tc\nd\n\ne');
  });

  it('nests lists and carries the numbering across other paragraphs', async () => {
    const { page, text } = await copy(
      item('one', 2) +
        item('sub', 2, 1) +
        item('two', 2) +
        p(run('between')) +
        item('three', 2) +
        item('dot', 1),
    );
    const lists = Array.from(page.body.children, (element) => element.localName);
    expect(lists).toEqual(['ol', 'p', 'ol', 'ul']);
    const [first, nested, second] = Array.from(page.querySelectorAll('ol'));
    expect(first!.children).toHaveLength(2);
    expect(first!.getAttribute('start')).toBe('1');
    expect(nested!.parentElement!.textContent).toBe('onesub');
    expect(nested!.getAttribute('type')).toBe('a');
    expect(second!.getAttribute('start')).toBe('3');
    expect(text).toBe('1.\tone\na.\tsub\n2.\ttwo\nbetween\n3.\tthree\n•\tdot');
  });

  it('writes tables with merged cells', async () => {
    const table =
      '<w:tbl>' +
      `<w:tr>${cell(p(run('wide')), '<w:gridSpan w:val="2"/>')}</w:tr>` +
      `<w:tr>${cell(p(run('tall')), '<w:vMerge w:val="restart"/>')}${cell(p(run('b')))}</w:tr>` +
      `<w:tr>${cell(p(''), '<w:vMerge/>')}${cell(p(run('c')))}</w:tr>` +
      '</w:tbl>';
    const { page, text } = await copy(table);
    const cells = Array.from(page.querySelectorAll('td'));
    expect(cells.map((td) => td.textContent)).toEqual(['wide', 'tall', 'b', 'c']);
    expect(cells[0]!.getAttribute('colspan')).toBe('2');
    expect(cells[1]!.getAttribute('rowspan')).toBe('2');
    expect(text).toBe('wide\ntall\tb\nc');
  });

  it('is read back by the paste reader with the same text and marks', async () => {
    const dark = { highlightColor: 'darkYellow' };
    const marks: DocumentMarks = new Map([
      [0, units([0, dark], [1, dark], [2, { ...dark, bold: true }])],
      [1, units([0, { highlightColor: 'red', underline: true, italic: true }])],
      [2, units([0, { highlightColor: 'green' }])],
    ]);
    const body = p(run('real estate platform')) + item('second line', 1) + p(run('third'));
    const { html, text, doc } = await copy(body, marks);

    const pasted = await openPasted({ html, text });
    expect(pasted.paragraphs.map((q) => q.text)).toEqual(doc.paragraphs.map((q) => q.text));
    expect(initialMarksState(pasted).marks).toEqual(marks);
    expect(pasted.paragraphs[1]!.props.list?.kind).toBe('bullet');
  });
});
