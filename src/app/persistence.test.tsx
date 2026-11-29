/** The app with a device that can store (phase 8); App.test.tsx runs without. */
import { act, cleanup, fireEvent, render, screen, within } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { documentXml, makeDocx } from '@/docx/testing';
import { type Database, openDatabase } from '@/storage/db';
import { freshIndexedDB, useNodeBlob } from '@/storage/testing';
import { App } from './App';

let db: Database;

beforeEach(async () => {
  window.history.replaceState(null, '');
  freshIndexedDB();
  useNodeBlob();
  db = (await openDatabase())!;
});

afterEach(() => {
  cleanup();
  db.close();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

async function docx(text: string, name = 'answer.docx') {
  const bytes = await makeDocx({
    'word/document.xml': documentXml(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`),
  });
  return new File([new Uint8Array(bytes)], name);
}

const pick = (file: File) =>
  fireEvent.change(screen.getByLabelText('Import a .docx'), { target: { files: [file] } });
const button = (name: string) => screen.findByRole('button', { name });
const tap = async (name: string) => fireEvent.click(await button(name));
const pressed = async (name: string) => (await button(name)).getAttribute('aria-pressed');
const home = () => screen.findByLabelText('Import a .docx');
const status = () => screen.getByTestId('save-status').textContent;
const saved = () => vi.waitFor(() => expect(status()).toBe('✓Saved'));
const cards = () => screen.queryAllByRole('listitem');

/** A new visit: the page is closed and loaded again; the device keeps its data. */
function reload() {
  cleanup();
  window.history.replaceState(null, '');
  render(<App />);
}

async function importAndLeave(text: string, name: string) {
  pick(await docx(text, name));
  await screen.findByRole('button', { name: 'Back' });
  await tap('Back');
  await home();
  await button(`Open ${name}`);
}

describe('saving while highlighting (8.3)', () => {
  it('shows Saving… then Saved, without any banner', async () => {
    render(<App />);
    pick(await docx('Hello world'));
    await button('Hello');
    expect(status()).toBe('✓Saved');

    await tap('Hello');
    expect(status()).toBe('Saving…');
    await saved();
    expect(await db.getAll('marks')).toMatchObject([{ paragraphIndex: 0, ranges: [[0, 5]] }]);
    expect(screen.queryByText(/Not saved on this device/)).toBeNull();
  });

  it('finds the highlights again after a reload', async () => {
    render(<App />);
    pick(await docx('Hello world'));
    await tap('world');
    await saved();

    reload();
    await tap('Open answer.docx');
    expect(await pressed('world')).toBe('true');
    expect(await pressed('Hello')).toBe('false');
  });

  it('writes at once when the page is hidden', async () => {
    render(<App />);
    pick(await docx('Hello world'));
    await tap('Hello');
    vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
    const started = Date.now();
    fireEvent(document, new Event('visibilitychange'));
    await vi.waitFor(async () => expect(await db.count('marks')).toBe(1), { interval: 5 });
    expect(Date.now() - started).toBeLessThan(300);
  });

  it('asks before leaving only while a change is not written yet', async () => {
    const leave = () => !window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
    render(<App />);
    pick(await docx('Hello world'));
    await tap('Hello');
    expect(leave()).toBe(true);
    await saved();
    expect(leave()).toBe(false);
  });
});

describe('recent files (8.4)', () => {
  it('is hidden while there is none', async () => {
    render(<App />);
    await act(() => new Promise((resolve) => setTimeout(resolve, 20)));
    expect(screen.queryByText('Recent files')).toBeNull();
  });

  it('shows name, preview, words and date, the last opened first', async () => {
    const now = vi.spyOn(Date, 'now').mockReturnValue(new Date(2026, 10, 25, 12).getTime());
    render(<App />);
    await importAndLeave('First text here', 'first.docx');
    now.mockReturnValue(new Date(2026, 10, 26, 12).getTime());
    await importAndLeave('Second one', 'second.docx');

    await vi.waitFor(() => expect(cards()).toHaveLength(2));
    const [newest, oldest] = cards();
    expect(newest!.textContent).toContain('second.docx');
    expect(newest!.textContent).toContain('26 Nov 2026');
    expect(newest!.textContent).toContain('“Second one”');
    expect(newest!.textContent).toContain('0 / 2 words highlighted');
    expect(oldest!.textContent).toContain('25 Nov 2026');

    // Opening the older one moves it to the top, with its new counter.
    now.mockRestore();
    await tap('Open first.docx');
    await tap('text');
    await tap('Back');
    await vi.waitFor(() => {
      expect(cards()[0]!.textContent).toContain('first.docx');
      expect(cards()[0]!.textContent).toContain('1 / 3 words highlighted');
    });
  });

  it('asks before deleting; Cancel keeps the file', async () => {
    render(<App />);
    await importAndLeave('Hello world', 'answer.docx');

    await tap('Delete answer.docx');
    const dialog = screen.getByRole('dialog');
    expect(dialog.textContent).toContain(
      'Delete answer.docx from this device? The highlights saved here will be lost.',
    );
    fireEvent.click(within(dialog).getByRole('button', { name: 'Cancel' }));
    expect(screen.queryByRole('dialog')).toBeNull();
    expect(cards()).toHaveLength(1);
    expect(await db.count('documents')).toBe(1);
  });

  it('deletes the file and its highlights, and Forward does not bring it back', async () => {
    render(<App />);
    pick(await docx('Hello world'));
    await tap('Hello');
    await tap('Back');
    await home();

    await tap('Delete answer.docx');
    fireEvent.click(within(screen.getByRole('dialog')).getByRole('button', { name: 'Delete' }));
    await vi.waitFor(() => expect(screen.queryByText('Recent files')).toBeNull());
    expect([await db.count('documents'), await db.count('marks')]).toEqual([0, 0]);

    const popped = new Promise((resolve) =>
      window.addEventListener('popstate', resolve, { once: true }),
    );
    await act(async () => {
      window.history.forward();
      await popped;
    });
    expect(screen.queryByRole('button', { name: 'Hello' })).toBeNull();
    expect(await home()).toBeTruthy();
  });

  it('says when a recent file is no longer on the device', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    render(<App />);
    await importAndLeave('Hello world', 'answer.docx');
    await db.clear('documents');

    await tap('Open answer.docx');
    expect((await screen.findByRole('alert')).textContent).toContain('Import it again');
  });
});

describe('when storing fails (8.5)', () => {
  it('shows the banner on Home and in the editor, and still works', async () => {
    vi.stubGlobal('indexedDB', undefined);
    render(<App />);
    expect(await screen.findByText('Not saved on this device.')).toBeTruthy();

    pick(await docx('Hello world'));
    await tap('Hello');
    expect(await pressed('Hello')).toBe('true');
    expect(screen.getByText('Not saved on this device.')).toBeTruthy();
    expect(status()).toBe('Not saved on this device');
  });
});
