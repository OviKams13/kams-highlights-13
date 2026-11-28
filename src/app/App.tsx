import { type ChangeEvent, useState } from 'react';
import { DocxOpenError, openDocx } from '@/docx/open';
import type { DocModel } from '@/docx/types';
import { Editor } from '@/ui/Editor';

/**
 * Temporary opener, only there to reach the editor in Phase 6. Phase 7 replaces
 * it with the real Home screen and wires Download.
 */
export function App() {
  const [doc, setDoc] = useState<DocModel | null>(null);
  const [opening, setOpening] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function onFile(event: ChangeEvent<HTMLInputElement>) {
    const input = event.currentTarget;
    const file = input.files?.[0];
    if (!file) return;
    input.value = ''; // the same file can be chosen again
    setError(null);
    setOpening(true);
    try {
      setDoc(await openDocx(file, file.name));
    } catch (cause) {
      setError(cause instanceof DocxOpenError ? cause.message : 'This file could not be opened.');
    } finally {
      setOpening(false);
    }
  }

  if (doc) return <Editor key={doc.id} doc={doc} onBack={() => setDoc(null)} />;

  return (
    <main className="flex min-h-dvh flex-col items-center justify-center gap-6 p-4 text-center">
      <h1 className="text-2xl font-semibold">
        Kams Highlights <span className="text-accent">13</span>
      </h1>
      <label className="inline-flex min-h-12 cursor-pointer items-center rounded-card bg-accent px-6 font-medium text-surface transition-colors focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-accent hover:bg-accent-hover">
        {opening ? 'Opening…' : 'Import a .docx'}
        <input
          type="file"
          accept=".docx"
          className="sr-only"
          onChange={onFile}
          disabled={opening}
        />
      </label>
      {error && (
        <p role="alert" className="max-w-md text-danger">
          {error}
        </p>
      )}
    </main>
  );
}
