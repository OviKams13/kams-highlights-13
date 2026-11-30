import { cleanup, render } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import { DEFAULT_PEN } from '@/core/marks';
import { openDocx } from '@/docx/open';
import { documentXml, makeDocx } from '@/docx/testing';
import { CHUNK_SIZE, Page } from './Page';

afterEach(cleanup);

const STYLES =
  '<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="32"/></w:rPr></w:rPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 1"/><w:rPr><w:sz w:val="44"/></w:rPr></w:style>' +
  '</w:styles>';

const NUMBERING =
  '<?xml version="1.0" encoding="UTF-8"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
  '<w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';

const p = (text: string, pPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${text ? `<w:r><w:t>${text}</w:t></w:r>` : ''}</w:p>`;
const tc = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;

async function renderPage(body: string) {
  const bytes = await makeDocx({
    'word/document.xml': documentXml(body),
    'word/styles.xml': STYLES,
    'word/numbering.xml': NUMBERING,
  });
  const doc = await openDocx(bytes, 'a.docx');
  const view = render(<Page doc={doc} marks={new Map()} pen={DEFAULT_PEN} onToggle={() => {}} />);
  const paragraphs = () =>
    Array.from(view.container.querySelectorAll<HTMLElement>('.doc-paragraph'));
  return { ...view, paragraphs };
}

describe('Page', () => {
  it('draws headings, alignment, indentation and the document font', async () => {
    const { paragraphs } = await renderPage(
      p('Title', '<w:pStyle w:val="2"/><w:jc w:val="center"/>') +
        p('Body', '<w:ind w:left="400" w:firstLine="200"/>'),
    );
    const [title, body] = paragraphs();
    expect(title!.tagName).toBe('H1');
    expect(title!.style.textAlign).toBe('center');
    expect(title!.style.fontSize).toBe('calc(22 * var(--doc-scale))');
    expect(body!.tagName).toBe('P');
    // jsdom may drop the quotes when it reads the value back.
    expect(body!.style.fontFamily.replaceAll('"', '')).toBe('Times New Roman, Times, serif');
    expect(body!.style.fontSize).toBe('calc(16 * var(--doc-scale))');
    expect(body!.style.marginLeft).toBe('calc(20 * var(--doc-scale))');
    expect(body!.style.textIndent).toBe('calc(10 * var(--doc-scale))');
  });

  it('draws list markers in the hanging indent, outside the tappable text', async () => {
    const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const { paragraphs, container } = await renderPage(
      p('first', numbered) + p('second', numbered),
    );
    const markers = Array.from(container.querySelectorAll<HTMLElement>('.doc-marker'));
    expect(markers.map((marker) => marker.textContent)).toEqual(['1.', '2.']);
    expect(markers[0]!.style.minWidth).toBe('calc(21 * var(--doc-scale))');
    expect(markers[0]!.getAttribute('role')).toBeNull();
    expect(paragraphs()[0]!.style.textIndent).toBe('calc(-21 * var(--doc-scale))');
  });

  it('groups the blocks in chunks, in document order', async () => {
    const body = Array.from({ length: CHUNK_SIZE + 1 }, (_, i) => p(`n${i}`)).join('');
    const { container, paragraphs } = await renderPage(body);
    expect(container.querySelectorAll('.doc-chunk')).toHaveLength(2);
    expect(paragraphs().map((element) => element.textContent)).toEqual(
      Array.from({ length: CHUNK_SIZE + 1 }, (_, i) => `n${i}`),
    );
  });

  it('keeps an empty paragraph as an empty line', async () => {
    const { paragraphs } = await renderPage(p('') + p('after'));
    expect(paragraphs()[0]!.querySelector('br')).not.toBeNull();
  });

  it('draws tables with merged cells and nested tables, in a box that can scroll', async () => {
    const nested = `<w:tbl><w:tr>${tc(p('inner'))}</w:tr></w:tbl>`;
    const { container } = await renderPage(
      '<w:tbl>' +
        `<w:tr>${tc(p('wide'), '<w:gridSpan w:val="2"/>')}${tc(p('tall'), '<w:vMerge w:val="restart"/>')}</w:tr>` +
        `<w:tr>${tc(p('a'))}${tc(nested + p(''))}${tc(p(''), '<w:vMerge/>')}</w:tr>` +
        '</w:tbl>',
    );
    const table = container.querySelector('.doc-table-scroll > table')!;
    const rows = Array.from((table as HTMLTableElement).rows);
    expect(Array.from(rows[0]!.cells, (cell) => [cell.colSpan, cell.rowSpan])).toEqual([
      [2, 1],
      [1, 2],
    ]);
    expect(rows[1]!.cells).toHaveLength(2);
    expect(rows[1]!.cells[1]!.querySelector('table')!.textContent).toBe('inner');
    expect(container.querySelectorAll('[role="button"]').length).toBeGreaterThan(0);
  });
});
