/** Test helpers for src/pwa (used by tests only; never imported by app code). */

/** A Cache Storage in memory: only what ./share.ts uses. */
export function fakeCacheStorage(entries = new Map<string, Response>()): CacheStorage {
  const cache = {
    put: async (key: string, response: Response) => void entries.set(key, response),
    match: async (key: string) => entries.get(key)?.clone(),
    delete: async (key: string) => entries.delete(key),
  };
  return { open: async () => cache } as unknown as CacheStorage;
}
