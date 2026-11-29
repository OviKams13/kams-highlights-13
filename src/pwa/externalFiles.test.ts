// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { receiveExternalFiles } from './externalFiles';
import { fakeCacheStorage } from './testing';

type Consumer = (params: { files?: { getFile(): Promise<File> }[] }) => void;

beforeEach(() => window.history.replaceState(null, '', '/'));
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const receiver = () => ({ onFile: vi.fn(), onFailure: vi.fn() });

function stubLaunchQueue() {
  const queue: { consumer?: Consumer } = {};
  vi.stubGlobal('launchQueue', {
    setConsumer: (consumer: Consumer) => (queue.consumer = consumer),
  });
  return queue;
}

/** A shared file waiting in the cache (with jsdom's Blob, as the page would get it). */
function stubSharedFile() {
  const response = {
    headers: new Headers({ 'x-file-name': 'shared%20answer.docx' }),
    blob: async () => new Blob(['bytes']),
    clone: () => response,
  } as unknown as Response;
  vi.stubGlobal('caches', fakeCacheStorage(new Map([['/shared-file', response]])));
}

describe('without any system support', () => {
  it('does nothing: the import button remains', () => {
    const calls = receiver();
    receiveExternalFiles(calls);
    expect(calls.onFile).not.toHaveBeenCalled();
    expect(calls.onFailure).not.toHaveBeenCalled();
  });
});

describe('"Open with" (file_handlers)', () => {
  it('delivers the first file of the launch', async () => {
    const queue = stubLaunchQueue();
    const calls = receiver();
    receiveExternalFiles(calls);
    const file = new File(['x'], 'a.docx');
    queue.consumer!({ files: [{ getFile: async () => file }, { getFile: vi.fn() }] });
    await vi.waitFor(() => expect(calls.onFile).toHaveBeenCalledExactlyOnceWith(file));
  });

  it('ignores an ordinary launch', () => {
    const queue = stubLaunchQueue();
    const calls = receiver();
    receiveExternalFiles(calls);
    queue.consumer!({ files: [] });
    queue.consumer!({});
    expect(calls.onFile).not.toHaveBeenCalled();
    expect(calls.onFailure).not.toHaveBeenCalled();
  });

  it('reports a file that cannot be read', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    const queue = stubLaunchQueue();
    const calls = receiver();
    receiveExternalFiles(calls);
    queue.consumer!({ files: [{ getFile: () => Promise.reject(new Error('refused')) }] });
    await vi.waitFor(() => expect(calls.onFailure).toHaveBeenCalledOnce());
    expect(calls.onFile).not.toHaveBeenCalled();
  });
});

describe('Share (share_target)', () => {
  it('delivers the shared file once and cleans the address', async () => {
    window.history.replaceState(null, '', '/?share-target');
    stubSharedFile();
    const calls = receiver();
    receiveExternalFiles(calls);
    receiveExternalFiles(calls); // React runs effects twice in development
    expect(window.location.search).toBe('');
    await vi.waitFor(() => expect(calls.onFile).toHaveBeenCalledOnce());
    expect(calls.onFile.mock.calls[0]![0].name).toBe('shared answer.docx');
    expect(calls.onFailure).not.toHaveBeenCalled();
  });

  it('reports a share without a file', async () => {
    window.history.replaceState(null, '', '/?share-target');
    vi.stubGlobal('caches', fakeCacheStorage());
    const calls = receiver();
    receiveExternalFiles(calls);
    await vi.waitFor(() => expect(calls.onFailure).toHaveBeenCalledOnce());
  });

  it('reports a browser without Cache Storage', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    window.history.replaceState(null, '', '/?share-target');
    vi.stubGlobal('caches', undefined);
    const calls = receiver();
    receiveExternalFiles(calls);
    await vi.waitFor(() => expect(calls.onFailure).toHaveBeenCalledOnce());
  });
});
