import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { type CharRange, markStyle, type StyledRange } from '@/core/marks';
import { styledRanges } from '@/core/testing';
import {
  type Database,
  deleteDocument,
  type DocumentRow,
  getDocument,
  importDocument,
  listDocuments,
  openDatabase,
  saveParagraphs,
} from './db';
import { freshIndexedDB } from './testing';

let db: Database;

beforeEach(async () => {
  freshIndexedDB();
  db = (await openDatabase())!;
});

afterEach(() => {
  db.close();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const row = (id: string, changes: Partial<DocumentRow> = {}): DocumentRow => ({
  id,
  name: `${id}.docx`,
  size: 3,
  file: new Blob(['abc']),
  tokenizerVersion: 1,
  paragraphCount: 2,
  wordCount: 6,
  markedWordCount: 2,
  preview: 'Hello',
  importedAt: 100,
  updatedAt: 100,
  lastOpenedAt: 100,
  ...changes,
});

/** Dark Yellow ranges per paragraph. */
const ranges = (...entries: [number, CharRange[]][]) =>
  new Map(entries.map(([index, plain]) => [index, styledRanges(plain)]));
/** The row the database holds for Dark Yellow ranges (V1 field + V2 field). */
const markRow = (
  documentId: string,
  paragraphIndex: number,
  plain: CharRange[],
  updatedAt: number,
) => ({
  documentId,
  paragraphIndex,
  ranges: plain,
  styled: styledRanges(plain),
  updatedAt,
});
const storedMarks = () => db.getAll('marks');

describe('schema (8.1)', () => {
  it('is kh13 version 1 with the stores, keys and indexes of the ERD', () => {
    expect([db.name, db.version]).toEqual(['kh13', 1]);
    expect([...db.objectStoreNames]).toEqual(['documents', 'marks', 'settings']);
    const tx = db.transaction(['documents', 'marks', 'settings']);
    const documents = tx.objectStore('documents');
    const marks = tx.objectStore('marks');
    expect(documents.keyPath).toBe('id');
    expect([...documents.indexNames]).toEqual(['by-lastOpenedAt']);
    expect(marks.keyPath).toEqual(['documentId', 'paragraphIndex']);
    expect([...marks.indexNames]).toEqual(['by-document']);
    expect(tx.objectStore('settings').keyPath).toBeNull();
  });

  it('keeps the data when it is opened again', async () => {
    await importDocument(db, row('a'), ranges());
    db.close();
    db = (await openDatabase())!;
    expect(await getDocument(db, 'a')).toBeDefined();
  });
});

describe('import (8.2)', () => {
  it('stores a new file with the highlights it already contains', async () => {
    const found = await importDocument(db, row('a'), ranges([0, [[0, 5]]], [3, [[2, 4]]]));

    expect([...found]).toEqual([...ranges([0, [[0, 5]]], [3, [[2, 4]]])]);
    expect(await (await getDocument(db, 'a'))!.file.text()).toBe('abc');
    expect(await storedMarks()).toEqual([
      markRow('a', 0, [[0, 5]], 100),
      markRow('a', 3, [[2, 4]], 100),
    ]);
  });

  it('V2: stores the style of each range; `ranges` keeps only the highlighted ones', async () => {
    const bold = markStyle({ bold: true });
    const red = markStyle({ highlightColor: 'red', underline: true });
    const styled: StyledRange[] = [
      { start: 0, end: 3, style: bold },
      { start: 4, end: 7, style: red },
    ];
    const found = await importDocument(db, row('a'), new Map([[0, styled]]));
    expect(found.get(0)).toEqual(styled);
    expect(await storedMarks()).toEqual([
      { documentId: 'a', paragraphIndex: 0, ranges: [[4, 7]], styled, updatedAt: 100 },
    ]);
    // Read back from the database.
    expect((await importDocument(db, row('a'), new Map())).get(0)).toEqual(styled);
  });

  it('reads a row written by V1 (no `styled`) as Dark Yellow', async () => {
    await importDocument(db, row('a'), ranges());
    await db.put('marks', { documentId: 'a', paragraphIndex: 2, ranges: [[0, 5]], updatedAt: 1 });
    const found = await importDocument(db, row('a'), ranges());
    expect([...found]).toEqual([...ranges([2, [[0, 5]]])]);
  });

  it('gives a known file its stored highlights, and updates its name and date', async () => {
    await importDocument(db, row('a'), ranges([0, [[0, 5]]]));
    await saveParagraphs(db, 'a', ranges([0, []], [1, [[0, 2]]]), 1, 200);

    const again = row('a', { name: 'renamed.docx', lastOpenedAt: 300, markedWordCount: 9 });
    const found = await importDocument(db, again, ranges([0, [[0, 5]]]));

    expect([...found]).toEqual([...ranges([1, [[0, 2]]])]);
    expect(await getDocument(db, 'a')).toMatchObject({
      name: 'renamed.docx',
      lastOpenedAt: 300,
      updatedAt: 200,
      importedAt: 100,
      markedWordCount: 1,
    });
  });

  it('does not bring back the highlights of a file that was cleared', async () => {
    await importDocument(db, row('a'), ranges([0, [[0, 5]]]));
    await saveParagraphs(db, 'a', ranges([0, []]), 0);
    expect((await importDocument(db, row('a'), ranges([0, [[0, 5]]]))).size).toBe(0);
  });
});

describe('saving (8.3)', () => {
  beforeEach(async () => {
    await importDocument(db, row('a'), ranges([0, [[0, 5]]], [1, [[0, 2]]]));
    await importDocument(db, row('b'), ranges([0, [[1, 2]]]));
  });

  it('writes the paragraphs, deletes the empty ones and updates the document', async () => {
    await saveParagraphs(db, 'a', ranges([0, []], [1, [[3, 6]]], [2, [[0, 1]]]), 2, 500);

    expect(await db.getAllFromIndex('marks', 'by-document', 'a')).toEqual([
      markRow('a', 1, [[3, 6]], 500),
      markRow('a', 2, [[0, 1]], 500),
    ]);
    expect(await getDocument(db, 'a')).toMatchObject({
      markedWordCount: 2,
      updatedAt: 500,
      lastOpenedAt: 500,
      importedAt: 100,
    });
    expect(await db.getAllFromIndex('marks', 'by-document', 'b')).toHaveLength(1);
  });

  it('refuses to write marks for a document that is no longer stored', async () => {
    await deleteDocument(db, 'a');
    await expect(saveParagraphs(db, 'a', ranges([0, [[0, 1]]]), 1)).rejects.toThrow(
      'no longer stored',
    );
    expect(await db.getAllFromIndex('marks', 'by-document', 'a')).toEqual([]);
  });
});

describe('recent files (8.4)', () => {
  it('lists them without the file, the last opened first', async () => {
    await importDocument(db, row('old', { lastOpenedAt: 1 }), ranges());
    await importDocument(db, row('new', { lastOpenedAt: 3 }), ranges());
    await importDocument(db, row('middle', { lastOpenedAt: 2 }), ranges());

    const list = await listDocuments(db);
    expect(list.map(({ id }) => id)).toEqual(['new', 'middle', 'old']);
    expect(list[0]).not.toHaveProperty('file');

    await saveParagraphs(db, 'old', ranges(), 0, 10);
    expect((await listDocuments(db)).map(({ id }) => id)).toEqual(['old', 'new', 'middle']);
  });

  it('deletes a document with all its marks, and nothing else', async () => {
    await importDocument(db, row('a'), ranges([0, [[0, 5]]], [7, [[0, 2]]]));
    await importDocument(db, row('b'), ranges([0, [[1, 2]]]));

    await deleteDocument(db, 'a');

    expect((await listDocuments(db)).map(({ id }) => id)).toEqual(['b']);
    expect((await storedMarks()).map(({ documentId }) => documentId)).toEqual(['b']);
  });
});

describe('IndexedDB unavailable (8.5)', () => {
  it('gives null when the browser has no IndexedDB', async () => {
    vi.stubGlobal('indexedDB', undefined);
    expect(await openDatabase()).toBeNull();
  });

  it.each([
    [
      'throws',
      () => {
        throw new DOMException('denied', 'SecurityError');
      },
    ],
    ['is refused', () => Promise.reject(new DOMException('private', 'InvalidStateError'))],
  ])('gives null when opening %s', async (_, open) => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    vi.spyOn(indexedDB, 'open').mockImplementation(open as never);
    expect(await openDatabase()).toBeNull();
  });

  it('gives null when the browser never answers', async () => {
    // A connection that stays open blocks the deletion, which blocks the next open.
    await new Promise((resolve) => (indexedDB.open('busy', 1).onsuccess = resolve));
    indexedDB.deleteDatabase('busy');
    expect(await openDatabase('busy', 20)).toBeNull();
  });
});
