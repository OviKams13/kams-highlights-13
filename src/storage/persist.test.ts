import { afterEach, describe, expect, it, vi } from 'vitest';
import { requestPersistence } from './persist';

afterEach(() => vi.restoreAllMocks());

describe('asking to keep the storage', () => {
  it('asks the browser and gives its answer', async () => {
    for (const answer of [true, false]) {
      const persist = vi.fn(async () => answer);
      expect(await requestPersistence({ persisted: async () => false, persist })).toBe(answer);
      expect(persist).toHaveBeenCalledOnce();
    }
  });

  it('does not ask again once granted', async () => {
    const persist = vi.fn(async () => true);
    expect(await requestPersistence({ persisted: async () => true, persist })).toBe(true);
    expect(persist).not.toHaveBeenCalled();
  });

  it('is false, without failing, when the browser cannot or will not', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    expect(await requestPersistence(undefined)).toBe(false);
    expect(await requestPersistence({})).toBe(false);
    const persist = () => Promise.reject(new Error('no'));
    expect(await requestPersistence({ persist })).toBe(false);
  });
});
