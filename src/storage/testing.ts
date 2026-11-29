/**
 * Test helpers for storage (used by *.test.ts only; never imported by app code).
 * Importing this file installs fake-indexeddb as the IndexedDB of the test.
 */
import 'fake-indexeddb/auto';
import { IDBFactory } from 'fake-indexeddb';
import { vi } from 'vitest';

/** An empty device. Undone by `vi.unstubAllGlobals()`. */
export function freshIndexedDB(): void {
  vi.stubGlobal('indexedDB', new IDBFactory());
}

/** The part of Node used here (src has no Node types). */
type NodeProcess = { getBuiltinModule(id: 'node:buffer'): { Blob: typeof Blob } };

/**
 * Under jsdom only. fake-indexeddb copies values with Node's `structuredClone`,
 * which cannot copy a jsdom Blob (a browser copies its own). This puts Node's
 * Blob back.
 */
export function useNodeBlob(): void {
  const { process } = globalThis as unknown as { process: NodeProcess };
  vi.stubGlobal('Blob', process.getBuiltinModule('node:buffer').Blob);
}
