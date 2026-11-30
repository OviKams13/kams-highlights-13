import { describe, expect, it } from 'vitest';
import { markStyle } from '@/core/marks';
import { docMarks, styled } from '@/core/testing';
import { DOCX_MIME, exportDocx, exportFileName, serializeDocument, writeMarks } from './export';
import { openDocx } from './open';
import { readDocumentMarks } from './read-marks';
import { documentXml, makeDocx, parseBody } from './testing';
import { W } from './xml';

const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const BODY = '<w:p><w:r><w:t>one two three</w:t></w:r></w:p><w:p/>';

const open = async (name = 'answer.docx') =>
  openDocx(await makeDocx({ 'word/document.xml': documentXml(BODY) }), name);

describe('exportFileName', () => {
  it('is <name><suffix>.docx', () => {
    expect(exportFileName('answer.docx')).toBe('answer_highlighted.docx');
    expect(exportFileName('My answer.v2.DOCX', ' (marked)')).toBe('My answer.v2 (marked).docx');
    expect(exportFileName('answer', '')).toBe('answer.docx');
  });
});

describe('serializeDocument', () => {
  const xml = parseBody('<w:p/>');

  it('writes standalone="yes" and keeps the line break of the source', () => {
    for (const lineBreak of ['\r\n', '\n', '']) {
      const out = serializeDocument(xml, `${DECLARATION}${lineBreak}<w:document/>`);
      expect(out.startsWith(`${DECLARATION}${lineBreak}<w:document `)).toBe(true);
      expect(out.match(/<\?xml /g)).toHaveLength(1);
    }
  });

  it('adds the declaration when the source has none', () => {
    expect(serializeDocument(xml, '<w:document/>').startsWith(`${DECLARATION}\r\n<`)).toBe(true);
  });
});

describe('exportDocx', () => {
  it('returns a named .docx Blob', async () => {
    const file = await exportDocx(await open(), new Map(), '_x');
    expect(file).toBeInstanceOf(Blob);
    expect(file.name).toBe('answer_x.docx');
    expect(file.type).toBe(DOCX_MIME);
  });

  it('does not change the open model, so it can export again', async () => {
    const doc = await open();
    const before = new XMLSerializer().serializeToString(doc.xml);
    const bytes = new Uint8Array(doc.bytes);

    const marked = await openDocx(await exportDocx(doc, docMarks([0, [2]])), 'a.docx');
    const other = await openDocx(await exportDocx(doc, docMarks([0, [0, 1, 2]])), 'b.docx');

    expect(new XMLSerializer().serializeToString(doc.xml)).toBe(before);
    expect(doc.bytes).toEqual(bytes);
    expect(readDocumentMarks(marked).get(0)?.units).toEqual(styled([2]));
    expect(readDocumentMarks(other).get(0)?.units).toEqual(styled([0, 1, 2]));
  });

  it('writes the style of each mark (phase 11.2)', async () => {
    const red = markStyle({ highlightColor: 'red', bold: true });
    const under = markStyle({ underline: true, italic: true });
    const marks = new Map([
      [
        0,
        new Map([
          [0, red],
          [2, under],
          [4, red],
        ]),
      ],
    ]);
    const reopened = await openDocx(await exportDocx(await open(), marks), 'c.docx');
    expect(readDocumentMarks(reopened).get(0)?.units).toEqual(marks.get(0));
  });

  it('changes nothing when the marks are those of the file, bold labels included', async () => {
    const r = (text: string, rPr = '') =>
      `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
    const body =
      `<w:p>${r('Name:', '<w:b/>')}${r(' John ')}${r('(see notes)', '<w:i/>')}</w:p>` +
      `<w:p>${r('Very important.', '<w:b/><w:u w:val="single"/>')}</w:p>` +
      `<w:p>${r('* * *', '<w:b/><w:highlight w:val="yellow"/>')}</w:p>`;
    const doc = await openDocx(
      await makeDocx({ 'word/document.xml': documentXml(body) }),
      'a.docx',
    );
    const marks = new Map(Array.from(readDocumentMarks(doc), ([i, m]) => [i, m.units]));
    const source = new XMLSerializer().serializeToString(doc.xml);
    expect(new XMLSerializer().serializeToString(writeMarks(doc, marks))).toBe(
      // Only the highlight of a paragraph without words goes (the V1 rule).
      source.replace('<w:highlight w:val="yellow"/>', ''),
    );
  });

  it('keeps its own copy of the input bytes', async () => {
    const input = await makeDocx({ 'word/document.xml': documentXml(BODY) });
    const doc = await openDocx(input, 'answer.docx');
    input.fill(0);
    const out = await openDocx(await exportDocx(doc, new Map()), 'a.docx');
    expect(out.paragraphs[0]?.text).toBe('one two three');
  });

  it('ignores marks for paragraphs and units that do not exist', async () => {
    const doc = await open();
    const xml = writeMarks(doc, docMarks([0, [99]], [1, [0]], [7, [0]]));
    expect(xml.getElementsByTagNameNS(W, 'highlight')).toHaveLength(0);
  });
});
