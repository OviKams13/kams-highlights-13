import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { markStyle, type StyledUnits } from '@/core/marks';
import { initialMarksState, marksReducer } from '@/ui/marksState';
import { exportDocx } from './export';
import { openDocx } from './open';
import { openPasted, pastedName, readClipboard } from './paste';
import { readDocumentMarks } from './read-marks';
import type { DocModel } from './types';

const NOW = new Date(2026, 10, 30, 14, 5);
const open = (html: string, text = '') => openPasted({ html, text }, NOW);

const HTML =
  '<h1>Profile</h1>' +
  '<p style="text-align:center"><span style="background:olive;mso-highlight:olive">Software engineer</span>' +
  ' in <b>Nicosia</b>, <u>2026</u></p>' +
  '<ol><li>first</li></ol><ul><li><mark>second</mark></li></ul>' +
  '<table><tr><td rowspan="2" colspan="2">wide</td><td>a</td></tr><tr><td>b</td></tr>' +
  '<tr><td>c</td></tr></table><table><tr><td><table><tr><td>deep</td></tr></table></td></tr></table>';

const marksOf = (doc: DocModel) =>
  new Map<number, StyledUnits>(
    Array.from(readDocumentMarks(doc), ([index, { units }]) => [index, units]),
  );

const part = async (bytes: Uint8Array, path: string) =>
  (await JSZip.loadAsync(bytes)).file(path)?.async('string');

const bytesOf = async (file: Blob) => new Uint8Array(await file.arrayBuffer());

describe('readClipboard', () => {
  it('uses the HTML, and the plain text when the HTML is missing or empty', () => {
    const first = (html: string, text: string) => JSON.stringify(readClipboard({ html, text }));
    expect(first('<p>rich</p>', 'bare')).toContain('rich');
    expect(first('', 'bare')).toContain('bare');
    expect(first('<img src="a.png">', 'bare')).toContain('bare');
  });

  it('gives nothing when there is no text', () => {
    expect(readClipboard({ html: '<p>&nbsp;</p>', text: ' \n ' })).toBeUndefined();
  });
});

describe('openPasted', () => {
  it('refuses an empty clipboard with a message', async () => {
    await expect(open('', '')).rejects.toMatchObject({
      code: 'empty-paste',
      message: expect.stringContaining('no text to paste'),
    });
  });

  it('opens the HTML with its text, marks, headings, lists and tables', async () => {
    const doc = await open(HTML);
    expect(doc.origin).toBe('paste');
    expect(doc.name).toBe('Pasted text 2026-11-30 14.05.docx');
    expect(doc.paragraphs.map(({ text }) => text).filter(Boolean)).toEqual([
      'Profile',
      'Software engineer in Nicosia, 2026',
      'first',
      'second',
      'wide',
      'a',
      'b',
      'c',
      'deep',
    ]);
    expect(doc.paragraphs[0]!.props.headingLevel).toBe(1);
    expect(doc.paragraphs[1]!.props.alignment).toBe('center');
    expect(doc.paragraphs[2]!.props.list?.text).toBe('1.');
    expect(doc.paragraphs[3]!.props.list?.text).toBe('•');
    expect(doc.blocks.map(({ kind }) => kind).filter((kind) => kind === 'table')).toHaveLength(2);

    const dark = markStyle({ highlightColor: 'darkYellow' });
    const marks = marksOf(doc);
    expect([...marks.get(1)!]).toEqual([
      [0, dark],
      [1, dark],
      [2, dark],
      [6, markStyle({ bold: true })],
      [8, markStyle({ underline: true })],
    ]);
    expect([...marks.keys()]).toEqual([1, 3]);
  });

  it('makes the merged cells of the table', async () => {
    const doc = await open(HTML);
    const table = doc.blocks.find((block) => block.kind === 'table')!;
    expect(
      table.kind === 'table' &&
        table.rows.map(({ cells }) => cells.map((c) => [c.gridSpan, c.vMerge])),
    ).toEqual([
      [
        [2, 'restart'],
        [1, undefined],
      ],
      [
        [2, 'continue'],
        [1, undefined],
      ],
      [
        [1, undefined],
        [1, undefined],
        [1, undefined],
      ],
    ]);
  });

  it('survives characters that XML cannot hold', async () => {
    const doc = await open('', 'a\u0000b\u0007 <c> & "d" 😀\ud800');
    expect(doc.paragraphs[0]!.text).toBe('ab <c> & "d" 😀');
  });

  it('gives the same fingerprint to the same content', async () => {
    const a = await openPasted({ html: HTML, text: '' }, NOW);
    const b = await openPasted({ html: HTML, text: '' }, new Date(2027, 0, 1));
    expect(a.id).toBe(b.id);
    expect(pastedName(new Date(2027, 0, 1))).toBe('Pasted text 2027-01-01 00.00.docx');
  });

  it('writes a package with only the parts it needs', async () => {
    const list = await open('<ul><li>a</li></ul>');
    const text = await open('', 'a');
    expect(Object.keys(text.zip.files)).toEqual([
      '[Content_Types].xml',
      '_rels/.rels',
      'word/document.xml',
      'word/_rels/document.xml.rels',
      'word/styles.xml',
    ]);
    expect(Object.keys(list.zip.files)).toContain('word/numbering.xml');
    expect(await list.zip.file('[Content_Types].xml')!.async('string')).toContain('numbering');
  });
});

describe('download of pasted text (12.4)', () => {
  /** Opens, taps a word with a Red pen, downloads, and opens the download. */
  async function edit(doc: DocModel, paragraphIndex: number, unit: number) {
    const state = marksReducer(initialMarksState(doc), {
      type: 'toggle',
      paragraph: doc.paragraphs[paragraphIndex]!,
      unit,
      pen: markStyle({ highlightColor: 'red' }),
    });
    const file = await exportDocx(doc, state.marks);
    return { state, file, again: await openDocx(file, file.name) };
  }

  it('is named after the paste and reads back with the same text and marks', async () => {
    const doc = await open(HTML);
    const { state, file, again } = await edit(doc, 2, 0);
    expect(file.name).toBe('Pasted text 2026-11-30 14.05_highlighted.docx');
    expect(again.paragraphs.map(({ text }) => text)).toEqual(
      doc.paragraphs.map(({ text }) => text),
    );
    expect(marksOf(again)).toEqual(state.marks);
  });

  it('builds a new package instead of splicing the stored one', async () => {
    const doc = await open('<p>one two</p>');
    // A part that only the stored package has: a splice would copy it.
    doc.zip.file('word/extra.xml', '<a/>');
    const spliced = new Uint8Array(await doc.zip.generateAsync({ type: 'uint8array' }));
    const tampered = { ...doc, bytes: spliced };

    const fresh = await bytesOf(await exportDocx(tampered, marksOf(doc)));
    expect(await part(fresh, 'word/extra.xml')).toBeUndefined();
    const kept = await bytesOf(await exportDocx({ ...tampered, origin: undefined }, marksOf(doc)));
    expect(await part(kept, 'word/extra.xml')).toBe('<a/>');
  });

  it('joins the runs that no longer differ', async () => {
    const doc = await open('<p><b>one</b> two three</p>');
    // Remove the only mark: one run is left.
    const { marks } = marksReducer(initialMarksState(doc), { type: 'clear' });
    const xml = await part(await bytesOf(await exportDocx(doc, marks)), 'word/document.xml');
    expect(xml!.match(/<w:r>/g)).toHaveLength(1);
    expect(xml).toContain('one two three</w:t>');
    expect(xml).not.toContain('<w:b/>');
  });

  it('gives the stored bytes again when nothing changed', async () => {
    const doc = await open(HTML);
    const out = await bytesOf(await exportDocx(doc, marksOf(doc)));
    expect(await part(out, 'word/numbering.xml')).toBe(await part(doc.bytes, 'word/numbering.xml'));
    const again = await openDocx(out, 'again.docx');
    expect(marksOf(again)).toEqual(marksOf(doc));
  });
});
