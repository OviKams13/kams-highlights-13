/** The app as an installed PWA (phase 9): files from the system, and updates. */
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { documentXml, makeDocx } from '@/docx/testing';
import { App } from './App';

const worker = vi.hoisted(() => ({
  needRefresh: false,
  update: vi.fn(async () => {}),
}));

vi.mock('virtual:pwa-register/react', async () => {
  const { useState } = await import('react');
  return {
    useRegisterSW: () => ({
      needRefresh: useState(worker.needRefresh),
      offlineReady: useState(false),
      updateServiceWorker: worker.update,
    }),
  };
});

type Consumer = (params: { files: { getFile(): Promise<File> }[] }) => void;
let launch: Consumer;

beforeEach(() => {
  window.history.replaceState(null, '', '/');
  worker.needRefresh = false;
  worker.update.mockClear();
  vi.stubGlobal('launchQueue', { setConsumer: (consumer: Consumer) => (launch = consumer) });
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

async function docx(text: string, name = 'answer.docx') {
  const bytes = await makeDocx({
    'word/document.xml': documentXml(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`),
  });
  return new File([new Uint8Array(bytes)], name);
}

const openWith = (file: File) => act(() => launch({ files: [{ getFile: async () => file }] }));
const word = (name: string) => screen.findByRole('button', { name });
const home = () => screen.findByLabelText('Import a .docx');

describe('opened with a file (9.2)', () => {
  it('shows it in the editor, and Back goes home', async () => {
    render(<App />);
    openWith(await docx('Hello'));
    await word('Hello');
    act(() => window.history.back());
    await home();
  });

  it('replaces the document in the editor, still one Back from home', async () => {
    render(<App />);
    openWith(await docx('first', 'a.docx'));
    await word('first');
    openWith(await docx('second', 'b.docx'));
    await word('second');
    act(() => window.history.back());
    await home();
  });

  it('goes home to explain a file that cannot be opened', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    render(<App />);
    openWith(await docx('Hello'));
    await word('Hello');
    openWith(new File(['plain text'], 'notes.docx'));
    expect((await screen.findByRole('alert')).textContent).toContain('not a .docx');
  });

  it('says when a shared file did not arrive', async () => {
    window.history.replaceState(null, '', '/?share-target');
    vi.stubGlobal('caches', { open: async () => ({ match: async () => undefined }) });
    render(<App />);
    expect((await screen.findByRole('alert')).textContent).toContain('did not arrive');
  });
});

describe('a new version (9.1)', () => {
  const notice = () => screen.queryByText('A new version is available.');

  it('says nothing when there is none', () => {
    render(<App />);
    expect(notice()).toBeNull();
  });

  it('updates only when asked', () => {
    worker.needRefresh = true;
    render(<App />);
    expect(notice()).toBeTruthy();
    expect(worker.update).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole('button', { name: 'Update' }));
    expect(worker.update).toHaveBeenCalledOnce();
  });

  it('can be put off, and stays put off on the next screen', async () => {
    worker.needRefresh = true;
    render(<App />);
    fireEvent.click(screen.getByRole('button', { name: 'Later' }));
    expect(notice()).toBeNull();
    openWith(await docx('Hello'));
    await word('Hello');
    expect(notice()).toBeNull();
    expect(worker.update).not.toHaveBeenCalled();
  });

  it('is also offered in the editor', async () => {
    worker.needRefresh = true;
    render(<App />);
    openWith(await docx('Hello'));
    await word('Hello');
    expect(notice()).toBeTruthy();
  });
});
