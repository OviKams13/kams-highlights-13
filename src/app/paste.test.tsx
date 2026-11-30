import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { freshIndexedDB, useNodeBlob } from '@/storage/testing';
import { App } from './App';

beforeEach(() => {
  window.history.replaceState(null, '');
  freshIndexedDB();
  useNodeBlob();
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const box = () => screen.getByLabelText<HTMLTextAreaElement>('Or paste your text');
const word = (name: string) => screen.findByRole('button', { name });

/** False when the app kept the text out of the box. */
function paste(data: Record<string, string>) {
  return fireEvent.paste(box(), {
    clipboardData: { getData: (type: string) => data[type] ?? '' },
  });
}

describe('pasting on Home', () => {
  it('opens pasted HTML with its highlights', async () => {
    render(<App />);
    expect(
      paste({
        'text/html': '<p><mark>Hello</mark> there</p>',
        'text/plain': 'Hello there',
      }),
    ).toBe(false);
    expect((await word('Hello')).getAttribute('aria-pressed')).toBe('true');
    expect((await word('there')).getAttribute('aria-pressed')).toBe('false');
    expect(document.title).toMatch(/^Pasted text .*\.docx — Kams Highlights 13$/);
  });

  it('opens plain text when there is no HTML', async () => {
    render(<App />);
    paste({ 'text/plain': 'only words' });
    expect((await word('words')).getAttribute('aria-pressed')).toBe('false');
  });

  it('says when there is nothing to paste', async () => {
    render(<App />);
    paste({});
    expect((await screen.findByRole('alert')).textContent).toContain('no text to paste');
  });

  it('opens text that a keyboard typed into the box', async () => {
    render(<App />);
    expect(screen.queryByRole('button', { name: 'Open this text' })).toBeNull();
    fireEvent.change(box(), { target: { value: 'typed words' } });
    fireEvent.click(await word('Open this text'));
    await word('typed');
  });

  it('keeps the pasted document and its highlights in the recent files', async () => {
    render(<App />);
    paste({ 'text/plain': 'keep me' });
    fireEvent.click(await word('keep'));
    fireEvent.click(screen.getByRole('button', { name: 'Back' }));
    fireEvent.click(await screen.findByRole('button', { name: /^Open Pasted text/ }));
    expect((await word('keep')).getAttribute('aria-pressed')).toBe('true');
  });
});
