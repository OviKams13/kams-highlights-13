/**
 * The documents opened since the app was loaded (SHA-256 id), and their saving
 * on the device (phase 8.2–8.5).
 *
 * IndexedDB holds the highlights. Memory adds the Undo history, and keeps the
 * work when the device cannot store it (private window, full disk): the app then
 * behaves as in Phase 7.
 */
import { countMarkedWords } from '@/core/marks';
import { openDocx } from '@/docx/open';
import type { DocModel } from '@/docx/types';
import { type Autosave, createAutosave, type SaveState } from '@/storage/autosave';
import {
  type Database,
  deleteDocument,
  type DocumentSummary,
  getDocument,
  importDocument,
  listDocuments,
  openDatabase,
  saveParagraphs,
} from '@/storage/db';
import { requestPersistence } from '@/storage/persist';
import {
  newDocumentRecord,
  rangesToStore,
  type Tokenized,
  unitsFromStored,
} from '@/storage/records';
import { initialMarksState, type Marks, type MarksState } from '@/ui/marksState';

type Session = {
  paragraphs: readonly Tokenized[];
  state: MarksState;
  /** The marks when the document was first shown, or in the last downloaded file. */
  saved: Marks;
  /** Undefined when this document could not be stored on the device. */
  autosave?: Autosave;
};

const sameUnits = (a: readonly number[] = [], b: readonly number[] = []) =>
  a.length === b.length && a.every((unit, i) => unit === b[i]);

/** The paragraphs whose highlights differ. */
export function changedParagraphs(a: Marks, b: Marks): number[] {
  const indices = new Set([...a.keys(), ...b.keys()]);
  return [...indices].filter((index) => !sameUnits(a.get(index), b.get(index)));
}

/** Same units in the same paragraphs (units are normalized, so sorted). */
export function sameMarks(a: Marks, b: Marks): boolean {
  return changedParagraphs(a, b).length === 0;
}

export type Sessions = ReturnType<typeof createSessions>;

export function createSessions(
  openStorage: () => Promise<Database | null> = openDatabase,
  keepStorage: () => Promise<boolean> = requestPersistence,
) {
  const sessions = new Map<string, Session>();
  const listeners = new Set<() => void>();
  let database: Promise<Database | null> | undefined;
  let persistence: Promise<boolean> | undefined;
  /** False once the database is known to be unusable. */
  let available = true;

  const emit = () => listeners.forEach((listener) => listener());

  /** Opened once, on first use. */
  function connect(): Promise<Database | null> {
    database ??= openStorage().then((db) => {
      available = db !== null;
      emit();
      return db;
    });
    return database;
  }

  const flush = async () => {
    await Promise.all(Array.from(sessions.values(), ({ autosave }) => autosave?.flush()));
  };

  function autosaveFor(db: Database, id: string, session: Session): Autosave {
    return createAutosave(async (indices) => {
      const { paragraphs, state } = session;
      await saveParagraphs(
        db,
        id,
        rangesToStore(paragraphs, state.marks, indices),
        countMarkedWords(state.marks),
      );
    }, emit);
  }

  /** Stores the file if it is new; returns its stored highlights, if storing works. */
  async function store(db: Database, doc: DocModel): Promise<Marks | undefined> {
    try {
      const { row, ranges } = newDocumentRecord(doc);
      return unitsFromStored(doc.paragraphs, await importDocument(db, row, ranges));
    } catch (error) {
      console.error(error);
      return undefined;
    }
  }

  return {
    /** For `useSyncExternalStore`: called when `available` or a save state changes. */
    subscribe(listener: () => void): () => void {
      listeners.add(listener);
      return () => void listeners.delete(listener);
    },
    connect,
    available: () => available,

    saveState(id: string | undefined): SaveState {
      const session = id === undefined ? undefined : sessions.get(id);
      if (!session) return 'saved';
      return session.autosave?.state() ?? 'unavailable';
    },

    /**
     * The state to show for an opened file: its stored highlights, or those of
     * the file the first time (8.2). Work of this page that is newer than the
     * stored one is kept, and saved.
     */
    async open(doc: DocModel): Promise<MarksState> {
      const db = await connect();
      let session = sessions.get(doc.id);
      await session?.autosave?.flush();
      const stored = db ? await store(db, doc) : undefined;
      // Once, when there is something to protect. Not awaited: Firefox asks the user.
      if (stored) persistence ??= keepStorage();

      if (!session) {
        const state = stored
          ? { marks: stored, history: [], highlightsMade: 0 }
          : initialMarksState(doc);
        const paragraphs = doc.paragraphs.map(({ words, gaps }) => ({ words, gaps }));
        session = { paragraphs, state, saved: state.marks };
        sessions.set(doc.id, session);
      } else if (stored && !sameMarks(stored, session.state.marks)) {
        const memoryIsNewer = session.autosave
          ? !session.autosave.idle()
          : !sameMarks(session.state.marks, session.saved);
        // Otherwise it was changed elsewhere (another tab): its Undo history is stale.
        if (!memoryIsNewer) session.state = { marks: stored, history: [], highlightsMade: 0 };
      }

      if (db && stored) {
        session.autosave ??= autosaveFor(db, doc.id, session);
        for (const index of changedParagraphs(stored, session.state.marks)) {
          session.autosave.change(index);
        }
      } else {
        session.autosave = undefined;
      }
      emit();
      return session.state;
    },

    /** The current state of an opened document. */
    state: (id: string): MarksState | undefined => sessions.get(id)?.state,

    /** The editor's new state: the changed paragraphs are saved (8.3). */
    update(id: string, state: MarksState): void {
      const session = sessions.get(id);
      if (!session) return;
      const previous = session.state.marks;
      session.state = state;
      if (previous === state.marks) return;
      for (const index of changedParagraphs(previous, state.marks)) {
        session.autosave?.change(index);
      }
    },

    /** `marks` are now in a downloaded or shared file. */
    exported(id: string, marks: Marks): void {
      const session = sessions.get(id);
      if (session) session.saved = marks;
    },

    /** Writes everything that waits. */
    flush,

    /** True when leaving the page now could lose highlights. */
    hasUnsaved(): boolean {
      return Array.from(sessions.values()).some(({ autosave, state, saved }) =>
        autosave && autosave.state() !== 'unavailable'
          ? !autosave.idle()
          : !sameMarks(state.marks, saved),
      );
    },

    /** The recent files, the last opened first; empty without storage (8.4). */
    async list(): Promise<DocumentSummary[]> {
      const db = await connect();
      if (!db) return [];
      try {
        await flush();
        return await listDocuments(db);
      } catch (error) {
        console.error(error);
        return [];
      }
    },

    /** Reads a recent file again from the device. */
    async load(id: string): Promise<DocModel> {
      const db = await connect();
      const row = db && (await getDocument(db, id));
      if (!row) throw new Error('This document is no longer stored on the device.');
      return openDocx(row.file, row.name);
    },

    /** Deletes a file and its highlights from the device, and forgets it. */
    async remove(id: string): Promise<void> {
      const db = await connect();
      if (!db) return;
      // No write of this document may arrive after the deletion.
      await sessions.get(id)?.autosave?.flush();
      await deleteDocument(db, id);
      sessions.delete(id);
      emit();
    },
  };
}
