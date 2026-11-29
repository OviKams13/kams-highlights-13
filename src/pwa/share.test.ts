import { afterEach, describe, expect, it, vi } from 'vitest';
import { receiveShare, SHARE_ACTION, SHARE_FIELD, takeSharedFile } from './share';
import { fakeCacheStorage } from './testing';

afterEach(() => vi.restoreAllMocks());

function post(...fields: [string, string | File][]) {
  const body = new FormData();
  for (const [name, value] of fields) body.append(name, value);
  return new Request(`https://app.test${SHARE_ACTION}`, { method: 'POST', body });
}

const file = (content: string, name: string) => new File([content], name);

function expectRedirect(response: Response) {
  expect(response.status).toBe(303);
  expect(response.headers.get('location')).toBe('https://app.test/?share-target');
}

describe('a file shared to the app', () => {
  it('goes from the POST to the page with its name and bytes', async () => {
    const storage = fakeCacheStorage();
    const name = 'réponse – CV 100%.docx';
    expectRedirect(await receiveShare(post([SHARE_FIELD, file('bytes', name)]), storage));

    const shared = await takeSharedFile(storage);
    expect(shared?.name).toBe(name);
    expect(await shared?.text()).toBe('bytes');
  });

  it('is taken only once', async () => {
    const storage = fakeCacheStorage();
    await receiveShare(post([SHARE_FIELD, file('bytes', 'a.docx')]), storage);
    await takeSharedFile(storage);
    expect(await takeSharedFile(storage)).toBeNull();
  });

  it('is the first one when several are sent', async () => {
    const storage = fakeCacheStorage();
    const request = post(
      [SHARE_FIELD, file('1', 'first.docx')],
      [SHARE_FIELD, file('2', 'second.docx')],
    );
    await receiveShare(request, storage);
    expect((await takeSharedFile(storage))?.name).toBe('first.docx');
  });

  it('never leaves an earlier file behind when a share has no file', async () => {
    const storage = fakeCacheStorage();
    await receiveShare(post([SHARE_FIELD, file('old', 'old.docx')]), storage);
    expectRedirect(await receiveShare(post([SHARE_FIELD, 'just text']), storage));
    expect(await takeSharedFile(storage)).toBeNull();
  });

  it('still opens the app when the file cannot be kept', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => {});
    const full = { open: () => Promise.reject(new Error('full')) } as unknown as CacheStorage;
    expectRedirect(await receiveShare(post([SHARE_FIELD, file('x', 'a.docx')]), full));
  });
});
