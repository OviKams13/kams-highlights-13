import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { deliverFile, URL_LIFETIME_MS } from './deliverFile';

const file = new File(['x'], 'answer_highlighted.docx');
/** The `<a>` elements that were clicked. */
let clicked: { download: string; href: string; inPage: boolean }[];
const revoke = vi.fn();

beforeEach(() => {
  clicked = [];
  vi.stubGlobal(
    'URL',
    Object.assign(class extends URL {}, {
      createObjectURL: () => 'blob:answer',
      revokeObjectURL: revoke,
    }),
  );
  vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
    this: HTMLAnchorElement,
  ) {
    clicked.push({ download: this.download, href: this.href, inPage: this.isConnected });
  });
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.useRealTimers();
  revoke.mockClear();
});

/** A device whose main pointer is a finger (or not), with a Web Share API (or none). */
function device(
  touch: boolean,
  share?: { canShare: boolean; share?: () => Promise<void> },
): ReturnType<typeof vi.fn> {
  vi.stubGlobal('matchMedia', (query: string) => ({
    matches: touch && query === '(pointer: coarse)',
  }));
  const spy = vi.fn(share?.share ?? (() => Promise.resolve()));
  vi.stubGlobal('navigator', share ? { canShare: () => share.canShare, share: spy } : {});
  return spy;
}

const DOWNLOAD = { download: 'answer_highlighted.docx', href: 'blob:answer', inPage: true };

describe('deliverFile', () => {
  it('downloads through a temporary <a download> and frees the URL later', async () => {
    vi.useFakeTimers();
    device(false);
    expect(await deliverFile(file)).toBe('downloaded');
    expect(clicked).toEqual([DOWNLOAD]);
    expect(document.querySelector('a')).toBeNull();
    expect(revoke).not.toHaveBeenCalled();
    vi.advanceTimersByTime(URL_LIFETIME_MS);
    expect(revoke).toHaveBeenCalledWith('blob:answer');
  });

  it('downloads on a PC even when the browser could share', async () => {
    const share = device(false, { canShare: true });
    expect(await deliverFile(file)).toBe('downloaded');
    expect(share).not.toHaveBeenCalled();
  });

  it('shares the file on a phone', async () => {
    const share = device(true, { canShare: true });
    expect(await deliverFile(file)).toBe('shared');
    expect(share).toHaveBeenCalledWith({ files: [file] });
    expect(clicked).toEqual([]);
  });

  it.each([
    ['has no Web Share API', undefined],
    ['cannot share this file', { canShare: false }],
  ])('downloads on a phone that %s', async (_, api) => {
    const share = device(true, api);
    expect(await deliverFile(file)).toBe('downloaded');
    expect(share).not.toHaveBeenCalled();
    expect(clicked).toEqual([DOWNLOAD]);
  });

  const failing = (name: string) => ({
    canShare: true,
    share: () => Promise.reject(new DOMException('no', name)),
  });

  it.each(['NotAllowedError', 'DataError', 'TypeError'])(
    'downloads when sharing fails with %s',
    async (name) => {
      device(true, failing(name));
      expect(await deliverFile(file)).toBe('downloaded');
      expect(clicked).toEqual([DOWNLOAD]);
    },
  );

  it.each(['AbortError', 'InvalidStateError'])(
    'does nothing more after %s (sheet closed, or already open)',
    async (name) => {
      device(true, failing(name));
      expect(await deliverFile(file)).toBe('cancelled');
      expect(clicked).toEqual([]);
    },
  );
});
