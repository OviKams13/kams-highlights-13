import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DEFAULT_PEN, type MarkStyle, markStyle } from '@/core/marks';
import { docMarks, styledRanges } from '@/core/testing';
import { openDocx } from '@/docx/open';
import { documentXml, makeDocx } from '@/docx/testing';
import { type Database, openDatabase, saveParagraphs } from '@/storage/db';
import { freshIndexedDB, useNodeBlob } from '@/storage/testing';
import { initialMarksState, marksReducer, type MarksState } from '@/ui/marksState';
import { changedParagraphs, createSessions, sameMarks } from './sessions';

const DARK = '<w:rPr><w:highlight w:val="darkYellow"/></w:rPr>';
/** Two paragraphs: "alpha beta" with "alpha" highlighted, then "gamma delta". */
const BODY = `<w:p><w:r>${DARK}<w:t>alpha</w:t></w:r><w:r><w:t xml:space="preserve"> beta</w:t></w:r></w:p><w:p><w:r><w:t>gamma delta</w:t></w:r></w:p>`;

const openFile = async (name = 'answer.docx') =>
  openDocx(await makeDocx({ 'word/document.xml': documentXml(BODY) }), name);

let db: Database;

beforeEach(async () => {
  freshIndexedDB();
  useNodeBlob();
  db = (await openDatabase())!;
});

afterEach(() => {
  db.close();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

type Doc = Awaited<ReturnType<typeof openFile>>;

const tap = (
  state: MarksState,
  doc: Doc,
  paragraph: number,
  unit: number,
  pen: MarkStyle = DEFAULT_PEN,
) => marksReducer(state, { type: 'toggle', paragraph: doc.paragraphs[paragraph]!, unit, pen });

const rows = async () =>
  (await db.getAll('marks')).map(({ paragraphIndex, ranges }) => [paragraphIndex, ranges]);

const marks = docMarks;

/** A device that stores nothing (private window). */
const nothing = () => Promise.resolve(null);

describe('comparing marks', () => {
  it('compares them by their content', () => {
    expect(sameMarks(marks([0, [0, 2]]), marks([0, [0, 2]]))).toBe(true);
    expect(sameMarks(marks([0, [0, 2]]), marks([0, [0, 1, 2]]))).toBe(false);
    expect(sameMarks(marks([0, [0]]), marks([0, [2]]))).toBe(false);
    expect(sameMarks(marks([0, [0]]), marks())).toBe(false);
    expect(changedParagraphs(marks([0, [0]], [1, [2]]), marks([1, [2]], [4, [0]]))).toEqual([0, 4]);
  });

  it('V2: the same units with another style are a change', () => {
    const red = new Map([[0, new Map([[0, markStyle({ highlightColor: 'red' })]])]]);
    expect(sameMarks(marks([0, [0]]), red)).toBe(false);
    expect(changedParagraphs(marks([0, [0]]), red)).toEqual([0]);
  });
});

describe('saving styles (phase 11)', () => {
  it('saves a change of style and reads it back after a reload', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    const pen = markStyle({ highlightColor: 'red', bold: true });
    // "alpha" is Dark Yellow: the red pen replaces the colour and adds bold.
    const state = tap(await sessions.open(doc), doc, 0, 0, pen);
    sessions.update(doc.id, state);
    await sessions.flush();
    expect(await rows()).toEqual([[0, [[0, 5]]]]);
    expect((await db.getAll('marks'))[0]!.styled).toEqual([{ start: 0, end: 5, style: pen }]);
    expect((await sessions.list())[0]!.markedWordCount).toBe(1);

    const reloaded = await createSessions().open(await openFile());
    expect(reloaded.marks).toEqual(new Map([[0, new Map([[0, pen]])]]));
  });
});

describe('saving on the device', () => {
  it('stores a new file with its details and highlights (8.2)', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    const state = await sessions.open(doc);

    expect(state.marks).toEqual(marks([0, [0]]));
    expect(await rows()).toEqual([[0, [[0, 5]]]]);
    const [stored] = await sessions.list();
    expect(stored).toMatchObject({
      id: doc.id,
      name: 'answer.docx',
      size: doc.size,
      tokenizerVersion: 1,
      paragraphCount: 2,
      wordCount: 4,
      markedWordCount: 1,
      preview: 'alpha beta gamma delta',
    });
  });

  it('saves each change and finds it again after a reload (8.3)', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    let state = await sessions.open(doc);

    state = tap(state, doc, 1, 0);
    sessions.update(doc.id, state);
    expect(sessions.saveState(doc.id)).toBe('saving');
    expect(sessions.hasUnsaved()).toBe(true);
    await vi.waitFor(() => expect(sessions.saveState(doc.id)).toBe('saved'));
    expect(sessions.hasUnsaved()).toBe(false);
    expect(await rows()).toEqual([
      [0, [[0, 5]]],
      [1, [[0, 5]]],
    ]);

    sessions.update(doc.id, tap(state, doc, 0, 0)); // paragraph 0 becomes empty
    await sessions.flush();
    expect(await rows()).toEqual([[1, [[0, 5]]]]);
    expect((await sessions.list())[0]!.markedWordCount).toBe(1);

    const reloaded = await createSessions().open(await openFile());
    expect(reloaded).toEqual({ marks: marks([1, [0]]), history: [], highlightsMade: 0 });
  });

  it('opens a recent file from the device', async () => {
    const doc = await openFile('kept.docx');
    await createSessions().open(doc);

    const loaded = await createSessions().load(doc.id);
    expect([loaded.id, loaded.name]).toEqual([doc.id, 'kept.docx']);
    expect(initialMarksState(loaded).marks).toEqual(marks([0, [0]]));
    await expect(createSessions().load('unknown')).rejects.toThrow('no longer stored');
  });

  it('keeps the Undo history while the page is open', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    const changed = tap(await sessions.open(doc), doc, 1, 0);
    sessions.update(doc.id, changed);

    expect(await sessions.open(doc)).toBe(changed);
  });

  it('takes the stored highlights when they were changed elsewhere', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    await sessions.open(doc);
    await saveParagraphs(db, doc.id, new Map([[1, styledRanges([[6, 11]])]]), 2); // another tab

    const state = await sessions.open(doc);
    expect(state.marks).toEqual(marks([0, [0]], [1, [2]]));
    expect(state.history).toEqual([]);
  });

  it('keeps the work that could not be written, and writes it later', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {});
    let connection!: Database;
    const sessions = createSessions(async () => (connection = (await openDatabase())!));
    const doc = await openFile();
    const changed = tap(await sessions.open(doc), doc, 1, 0);
    const transaction = vi.spyOn(connection, 'transaction').mockImplementation(() => {
      throw new DOMException('full', 'QuotaExceededError');
    });

    sessions.update(doc.id, changed);
    await sessions.flush();
    expect(sessions.saveState(doc.id)).toBe('unavailable');
    expect(sessions.hasUnsaved()).toBe(true);

    // Importing it again while writing still fails: nothing is lost.
    expect(await sessions.open(doc)).toBe(changed);
    expect(sessions.saveState(doc.id)).toBe('unavailable');

    transaction.mockRestore();
    expect(await sessions.open(doc)).toBe(changed);
    await sessions.flush();
    expect(sessions.saveState(doc.id)).toBe('saved');
    expect(await rows()).toEqual([
      [0, [[0, 5]]],
      [1, [[0, 5]]],
    ]);
  });

  it('deletes a file and forgets it, even with a change that waits', async () => {
    const sessions = createSessions();
    const doc = await openFile();
    sessions.update(doc.id, tap(await sessions.open(doc), doc, 1, 0));

    await sessions.remove(doc.id);

    expect(await sessions.list()).toEqual([]);
    expect(await rows()).toEqual([]);
    expect(sessions.state(doc.id)).toBeUndefined();
    expect(sessions.hasUnsaved()).toBe(false);
    // Imported again: only the highlights of the file.
    expect((await sessions.open(doc)).marks).toEqual(marks([0, [0]]));
  });
});

describe('without storage (8.5)', () => {
  it('says so, and keeps the work in memory', async () => {
    const sessions = createSessions(nothing);
    const listener = vi.fn();
    sessions.subscribe(listener);
    expect(sessions.available()).toBe(true); // not known yet

    const doc = await openFile();
    const changed = tap(await sessions.open(doc), doc, 1, 0);
    expect(sessions.available()).toBe(false);
    expect(listener).toHaveBeenCalled();
    expect(sessions.saveState(doc.id)).toBe('unavailable');
    expect(await sessions.list()).toEqual([]);

    sessions.update(doc.id, changed);
    expect(await sessions.open(doc)).toBe(changed);
  });

  it('knows when highlights exist only in memory', async () => {
    const sessions = createSessions(nothing);
    const doc = await openFile();
    const first = await sessions.open(doc);
    expect(sessions.hasUnsaved()).toBe(false);

    const changed = tap(first, doc, 1, 0);
    sessions.update(doc.id, changed);
    expect(sessions.hasUnsaved()).toBe(true);

    // Undone: the same highlights as the file again.
    sessions.update(doc.id, marksReducer(changed, { type: 'undo' }));
    expect(sessions.hasUnsaved()).toBe(false);

    sessions.update(doc.id, changed);
    sessions.exported(doc.id, changed.marks);
    expect(sessions.hasUnsaved()).toBe(false);
  });
});

describe('persistent storage (9.1)', () => {
  it('is asked for once, when a document is stored', async () => {
    const keep = vi.fn(async () => false);
    const sessions = createSessions(undefined, keep);
    await sessions.list();
    expect(keep).not.toHaveBeenCalled();

    const doc = await openFile();
    await sessions.open(doc);
    await sessions.open(doc);
    expect(keep).toHaveBeenCalledOnce();
  });

  it('is not asked for when nothing can be stored', async () => {
    const keep = vi.fn(async () => true);
    const sessions = createSessions(nothing, keep);
    await sessions.open(await openFile());
    expect(keep).not.toHaveBeenCalled();
  });

  it('does not delay the document while the browser has not answered', async () => {
    const sessions = createSessions(undefined, () => new Promise<boolean>(() => {}));
    expect((await sessions.open(await openFile())).marks).toEqual(marks([0, [0]]));
  });
});
