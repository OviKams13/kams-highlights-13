/**
 * The IndexedDB database of the app (phase 8.1, ERD Part A): imported files,
 * their highlights as character ranges per paragraph, and settings.
 *
 * Every write that touches two stores is one transaction: all or nothing.
 */
import { type DBSchema, type IDBPDatabase, openDB } from 'idb';
import {
  type CharRange,
  darkYellowRanges,
  highlightedRanges,
  type StyledRange,
} from '@/core/marks';

export const DB_NAME = 'kh13';
export const DB_VERSION = 1;
/** Some browsers never answer the open request: do not wait for ever. */
const OPEN_TIMEOUT_MS = 4000;

/** ERD A.1 `documents`. */
export type DocumentRow = {
  /** SHA-256 of the file bytes, lowercase hex. */
  id: string;
  name: string;
  size: number;
  /** The original bytes, never modified: needed to export again. */
  file: Blob;
  /** 'paste' (phase 12): `file` was made by the app. Absent for an imported file. */
  origin?: 'paste';
  tokenizerVersion: number;
  /** Paragraphs with at least one word. */
  paragraphCount: number;
  wordCount: number;
  markedWordCount: number;
  /** The first ~120 characters of text. */
  preview: string;
  importedAt: number;
  /** Last change to the marks. */
  updatedAt: number;
  lastOpenedAt: number;
};

/** A row of the recent-files list: everything but the file. */
export type DocumentSummary = Omit<DocumentRow, 'file'>;

/** ERD A.2 `marks`: one row per paragraph with at least one mark. */
export type MarkRow = {
  documentId: string;
  paragraphIndex: number;
  /**
   * The highlighted characters, plain: the V1 form, which V1 reads as Dark
   * Yellow. Still written, so that a tab of the old version that is still open
   * reads something sensible.
   */
  ranges: CharRange[];
  /** V2 (phase 11): the marked characters with their style. Absent from V1 rows. */
  styled?: StyledRange[];
  updatedAt: number;
};

/** The marks of a document: styled character ranges per paragraph index. */
export type RangesByParagraph = ReadonlyMap<number, readonly StyledRange[]>;

/** The styled ranges of a row: a V1 row only had Dark Yellow. */
export function rowRanges(row: Pick<MarkRow, 'ranges' | 'styled'>): StyledRange[] {
  return row.styled ?? darkYellowRanges(row.ranges);
}

function markRow(
  documentId: string,
  paragraphIndex: number,
  ranges: readonly StyledRange[],
  updatedAt: number,
): MarkRow {
  return {
    documentId,
    paragraphIndex,
    ranges: highlightedRanges(ranges),
    styled: ranges.map(({ start, end, style }) => ({ start, end, style: { ...style } })),
    updatedAt,
  };
}

interface Schema extends DBSchema {
  documents: {
    key: string;
    value: DocumentRow;
    indexes: { 'by-lastOpenedAt': number };
  };
  marks: {
    key: [documentId: string, paragraphIndex: number];
    value: MarkRow;
    indexes: { 'by-document': string };
  };
  /** ERD A.3, key → value. Created in v1; nothing is stored in it yet. */
  settings: {
    key: 'filenameSuffix' | 'lastDocumentId';
    value: string | null;
  };
}

export type Database = IDBPDatabase<Schema>;

function createStores(db: Database): void {
  const documents = db.createObjectStore('documents', { keyPath: 'id' });
  documents.createIndex('by-lastOpenedAt', 'lastOpenedAt');
  const marks = db.createObjectStore('marks', { keyPath: ['documentId', 'paragraphIndex'] });
  marks.createIndex('by-document', 'documentId');
  db.createObjectStore('settings');
}

/**
 * Opens the database, creating it on the first visit.
 *
 * @returns null when the browser cannot store anything: no IndexedDB, a refused
 *   open (some private windows), or no answer in time (phase 8.5).
 */
export async function openDatabase(
  name = DB_NAME,
  timeoutMs = OPEN_TIMEOUT_MS,
): Promise<Database | null> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    if (!globalThis.indexedDB) return null;
    let late = false;
    const opening = openDB<Schema>(name, DB_VERSION, {
      upgrade: createStores,
      // A newer version of the app, in another tab, wants to upgrade: let it.
      blocking: (_current, _blocked, event) => (event.target as IDBDatabase).close(),
    });
    const timeout = new Promise<null>((resolve) => {
      timer = setTimeout(() => {
        late = true;
        resolve(null);
      }, timeoutMs);
    });
    // An answer that comes too late is closed, so it holds nothing open.
    void opening.then(
      (db) => late && db.close(),
      () => {},
    );
    return await Promise.race([opening, timeout]);
  } catch (error) {
    console.warn('IndexedDB is unavailable', error);
    return null;
  } finally {
    clearTimeout(timer);
  }
}

const toRangeMap = (rows: readonly MarkRow[]) =>
  new Map<number, StyledRange[]>(rows.map((row) => [row.paragraphIndex, rowRanges(row)]));

/**
 * Import (phase 8.2, D-08/D-09). A known file keeps its stored highlights; only
 * its name and `lastOpenedAt` change. A new file is stored with the highlights
 * it already contains.
 *
 * @returns the highlights to show.
 */
export async function importDocument(
  db: Database,
  row: DocumentRow,
  fileRanges: RangesByParagraph,
): Promise<RangesByParagraph> {
  const tx = db.transaction(['documents', 'marks'], 'readwrite');
  const documents = tx.objectStore('documents');
  const marks = tx.objectStore('marks');
  const known = await documents.get(row.id);

  if (known) {
    const [rows] = await Promise.all([
      marks.index('by-document').getAll(row.id),
      documents.put({ ...known, name: row.name, lastOpenedAt: row.lastOpenedAt }),
      tx.done,
    ]);
    return toRangeMap(rows);
  }

  await Promise.all([
    documents.add(row),
    ...Array.from(fileRanges, ([paragraphIndex, ranges]) =>
      marks.put(markRow(row.id, paragraphIndex, ranges, row.importedAt)),
    ),
    tx.done,
  ]);
  return fileRanges;
}

/**
 * Writes the highlights of some paragraphs (phase 8.3). A paragraph with no
 * range left loses its row. The document row gets the new counter and dates.
 *
 * @throws when the document is no longer stored (deleted in another tab):
 *   no orphan mark is written.
 */
export async function saveParagraphs(
  db: Database,
  documentId: string,
  paragraphs: RangesByParagraph,
  markedWordCount: number,
  now = Date.now(),
): Promise<void> {
  const tx = db.transaction(['documents', 'marks'], 'readwrite');
  const documents = tx.objectStore('documents');
  const marks = tx.objectStore('marks');
  const row = await documents.get(documentId);
  if (!row) {
    await tx.done;
    throw new Error('This document is no longer stored on the device.');
  }
  await Promise.all([
    ...Array.from(paragraphs, ([paragraphIndex, ranges]) =>
      ranges.length > 0
        ? marks.put(markRow(documentId, paragraphIndex, ranges, now))
        : marks.delete([documentId, paragraphIndex]),
    ),
    documents.put({ ...row, markedWordCount, updatedAt: now, lastOpenedAt: now }),
    tx.done,
  ]);
}

/** The stored file and its details, or undefined. */
export function getDocument(db: Database, id: string): Promise<DocumentRow | undefined> {
  return db.get('documents', id);
}

/** The recent files, the last opened first (phase 8.4). */
export async function listDocuments(db: Database): Promise<DocumentSummary[]> {
  const rows = await db.getAllFromIndex('documents', 'by-lastOpenedAt');
  return rows.reverse().map((row) => {
    const summary: Partial<DocumentRow> = { ...row };
    delete summary.file;
    return summary as DocumentSummary;
  });
}

/** Removes a document and all its marks, in one transaction (ERD "Relations"). */
export async function deleteDocument(db: Database, id: string): Promise<void> {
  const tx = db.transaction(['documents', 'marks'], 'readwrite');
  const marks = tx.objectStore('marks');
  const keys = await marks.index('by-document').getAllKeys(id);
  await Promise.all([
    ...keys.map((key) => marks.delete(key)),
    tx.objectStore('documents').delete(id),
    tx.done,
  ]);
}
