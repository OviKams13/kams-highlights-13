import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, expect, it } from 'vitest';
import { documentXml, makeDocx } from '@/docx/testing';
import { App } from './App';

afterEach(cleanup);

const pick = (file: File) =>
  fireEvent.change(screen.getByLabelText('Import a .docx'), { target: { files: [file] } });

it('shows the app name and the import button', () => {
  render(<App />);
  expect(screen.getByRole('heading', { level: 1 }).textContent).toBe('Kams Highlights 13');
  expect(screen.getByLabelText('Import a .docx')).toBeTruthy();
});

it('opens a .docx in the editor and goes back', async () => {
  render(<App />);
  const bytes = await makeDocx({
    'word/document.xml': documentXml('<w:p><w:r><w:t>Hello world</w:t></w:r></w:p>'),
  });
  pick(new File([new Uint8Array(bytes)], 'answer.docx'));

  expect(await screen.findByRole('button', { name: 'Hello' })).toBeTruthy();
  expect(document.title).toBe('answer.docx — Kams Highlights 13');
  // Download is Phase 7.
  expect(screen.getByRole<HTMLButtonElement>('button', { name: 'Download' }).disabled).toBe(true);

  fireEvent.click(screen.getByRole('button', { name: 'Back' }));
  expect(screen.getByLabelText('Import a .docx')).toBeTruthy();
  expect(document.title).toBe('Kams Highlights 13');
});

it('explains why a file cannot be opened', async () => {
  render(<App />);
  pick(new File(['plain text'], 'notes.docx'));
  expect((await screen.findByRole('alert')).textContent).toContain('not a .docx');
});
