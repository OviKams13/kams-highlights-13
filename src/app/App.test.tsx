import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { documentXml, makeDocx } from '@/docx/testing';
import { App } from './App';

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

async function docx(text: string, name = 'answer.docx') {
  const bytes = await makeDocx({
    'word/document.xml': documentXml(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`),
  });
  return new File([new Uint8Array(bytes)], name);
}

const input = () => screen.getByLabelText<HTMLInputElement>('Import a .docx');
const pick = (file: File) => fireEvent.change(input(), { target: { files: [file] } });
const word = (name: string) => screen.findByRole('button', { name });
const pressed = async (name: string) => (await word(name)).getAttribute('aria-pressed');
const tap = (element: Element) => fireEvent.click(element);
const back = () => tap(screen.getByRole('button', { name: 'Back' }));
/** Home is back once the import button is there again (history is asynchronous). */
const home = () => screen.findByLabelText('Import a .docx');

const dataTransfer = (...files: File[]) => ({ types: ['Files'], files, dropEffect: 'none' });

/** False when the app kept the browser from handling the event itself. */
function drag(type: 'dragEnter' | 'dragOver' | 'dragLeave' | 'drop', data: object) {
  return fireEvent[type](document.body, { dataTransfer: data });
}

/** True when closing or reloading the tab would ask first. */
function warnsBeforeLeaving() {
  return !window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
}

describe('Home', () => {
  it('shows the app name, the import button for .docx files and the hint', () => {
    render(<App />);
    expect(screen.getByRole('heading', { level: 1 }).textContent).toBe('Kams Highlights 13');
    expect(input().accept).toBe('.docx');
    expect(screen.getByText('Drop a .docx here')).toBeTruthy();
    expect(screen.getByText('Save your text as .docx in WPS first.')).toBeTruthy();
  });

  it('shows "Opening…" and blocks a second import while a file opens', async () => {
    render(<App />);
    pick(await docx('Hello'));
    expect(screen.getByLabelText<HTMLInputElement>('Opening…').disabled).toBe(true);
    await word('Hello');
  });

  it.each([
    ['a text file', new File(['plain text'], 'notes.docx'), 'not a .docx'],
    [
      'an old .doc',
      new File([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])], 'old.doc'),
      'old .doc or .wps',
    ],
  ])('explains why %s cannot be opened and how to save it in WPS', async (_, file, reason) => {
    render(<App />);
    pick(file);
    const message = (await screen.findByRole('alert')).textContent;
    expect(message).toContain(reason);
    expect(message).toContain('"Save as" → .docx');
    expect(input().disabled).toBe(false);
  });

  it('removes the error on the next import', async () => {
    render(<App />);
    pick(new File(['plain text'], 'notes.docx'));
    await screen.findByRole('alert');
    pick(await docx('Hello'));
    expect(screen.queryByRole('alert')).toBeNull();
    await word('Hello');
  });
});

describe('drag and drop', () => {
  it('shows where to drop, then opens the dropped file', async () => {
    render(<App />);
    const zone = screen.getByTestId('drop-zone');
    const data = dataTransfer(await docx('Dropped'));

    expect(drag('dragEnter', data)).toBe(false);
    expect(zone.hasAttribute('data-dragging')).toBe(true);
    expect(drag('dragOver', data)).toBe(false);
    expect(data.dropEffect).toBe('copy');
    expect(drag('drop', data)).toBe(false);
    expect(zone.hasAttribute('data-dragging')).toBe(false);
    await word('Dropped');
  });

  it('stops showing it when the file leaves the window', () => {
    render(<App />);
    const zone = screen.getByTestId('drop-zone');
    const data = dataTransfer();
    drag('dragEnter', data);
    drag('dragEnter', data); // a child element
    drag('dragLeave', data);
    expect(zone.hasAttribute('data-dragging')).toBe(true);
    drag('dragLeave', data);
    expect(zone.hasAttribute('data-dragging')).toBe(false);
  });

  it('leaves dragged text alone', () => {
    render(<App />);
    expect(drag('dragOver', { types: ['text/plain'], files: [] })).toBe(true);
  });

  it('refuses a drop in the editor, so the browser does not leave the app', async () => {
    render(<App />);
    pick(await docx('Hello'));
    await word('Hello');
    const data = dataTransfer(await docx('Other'));
    expect(drag('dragOver', data)).toBe(false);
    expect(data.dropEffect).toBe('none');
    expect(drag('drop', data)).toBe(false);
    expect(screen.queryByRole('button', { name: 'Other' })).toBeNull();
  });
});

describe('open → editor → home', () => {
  it('opens a .docx in the editor and goes back', async () => {
    render(<App />);
    pick(await docx('Hello world'));
    await word('Hello');
    expect(document.title).toBe('answer.docx — Kams Highlights 13');
    back();
    await home();
    expect(document.title).toBe('Kams Highlights 13');
  });

  it('keeps the highlights and the Undo history when the file is imported again', async () => {
    render(<App />);
    const file = await docx('Hello world');
    pick(file);
    tap(await word('Hello'));
    back();
    await home();

    pick(file);
    expect(await pressed('Hello')).toBe('true');
    tap(screen.getByRole('button', { name: 'Undo' }));
    expect(await pressed('Hello')).toBe('false');
  });

  it('keeps the highlights of each document apart', async () => {
    render(<App />);
    const first = await docx('alpha shared', 'a.docx');
    pick(first);
    tap(await word('shared'));
    back();
    await home();
    pick(await docx('beta shared', 'b.docx'));
    expect(await pressed('shared')).toBe('false');
    back();
    await home();
    pick(first);
    expect(await pressed('shared')).toBe('true');
  });

  it("follows the browser's Back and Forward buttons", async () => {
    render(<App />);
    pick(await docx('Hello world'));
    tap(await word('Hello'));

    act(() => window.history.back());
    await home();
    act(() => window.history.forward());
    expect(await pressed('Hello')).toBe('true');
    act(() => window.history.back());
    await home();
    act(() => window.history.forward());
    expect(await pressed('Hello')).toBe('true');
  });

  it('starts on Home after a reload on the editor entry', () => {
    window.history.pushState({ screen: 'editor' }, '');
    render(<App />);
    expect(input()).toBeTruthy();
    expect(window.history.state).toBeNull();
  });
});

describe('leaving the page', () => {
  it('warns only while some highlights are not in a downloaded file', async () => {
    vi.stubGlobal(
      'URL',
      Object.assign(class extends URL {}, {
        createObjectURL: () => 'blob:answer',
        revokeObjectURL: () => {},
      }),
    );
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
    render(<App />);
    expect(warnsBeforeLeaving()).toBe(false);

    pick(await docx('Hello world'));
    await word('Hello');
    expect(warnsBeforeLeaving()).toBe(false);
    tap(await word('Hello'));
    expect(warnsBeforeLeaving()).toBe(true);

    // Still true on Home: the work is only in memory.
    back();
    await home();
    expect(warnsBeforeLeaving()).toBe(true);

    act(() => window.history.forward());
    await word('Hello');
    tap(screen.getByRole('button', { name: 'Download' }));
    await screen.findByText('Downloaded answer_highlighted.docx');
    expect(warnsBeforeLeaving()).toBe(false);
  });
});
