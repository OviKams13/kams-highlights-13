/**
 * Home screen (phases 7.1, 8.4 and 12.1, a.ui-spec.md §2). PC: a drop zone with
 * the import button; phone: the button alone, full width. Then the paste box and
 * the recent files; without any, the import and paste blocks are centred.
 */
import type { ChangeEvent } from 'react';
import type { Clipboard } from '@/docx/paste';
import type { DocumentSummary } from '@/storage/db';
import { UploadIcon } from './icons';
import { PasteZone } from './PasteZone';
import { RecentFiles } from './RecentFiles';
import { StorageBanner } from './StorageBanner';
import { ThemeToggle } from './ThemeToggle';

type HomeProps = {
  opening: boolean;
  error: string | null;
  /** Files are being dragged over the window. */
  dragging: boolean;
  onFile: (file: File) => void;
  onPaste: (clipboard: Clipboard) => void;
  /** False when nothing can be stored on this device. */
  storageAvailable: boolean;
  recent: readonly DocumentSummary[];
  onOpenRecent: (id: string) => void;
  onDelete: (id: string) => void;
};

export function Home({
  opening,
  error,
  dragging,
  onFile,
  onPaste,
  storageAvailable,
  recent,
  onOpenRecent,
  onDelete,
}: HomeProps) {
  function onChange(event: ChangeEvent<HTMLInputElement>) {
    const input = event.currentTarget;
    const file = input.files?.[0];
    input.value = ''; // the same file can be chosen again
    if (file) onFile(file);
  }

  return (
    <div className="flex min-h-dvh flex-col">
      <header className="flex min-h-14 items-center justify-between border-b border-line bg-surface px-4 pt-[env(safe-area-inset-top)]">
        <h1 className="text-lg font-semibold">
          Kams Highlights <span className="text-accent">13</span>
        </h1>
        <ThemeToggle />
      </header>

      {!storageAvailable && <StorageBanner />}

      <main
        className={`flex flex-1 flex-col items-center p-4 ${
          recent.length > 0 ? 'md:pt-8' : 'justify-center'
        }`}
      >
        <div
          data-testid="drop-zone"
          data-dragging={dragging ? '' : undefined}
          className={`flex w-full max-w-160 flex-col items-center gap-3 text-center md:rounded-card md:border-2 md:border-dashed md:px-6 md:py-12 md:transition-colors ${
            dragging ? 'md:border-accent md:bg-hover-tint' : 'md:border-line md:bg-surface'
          }`}
        >
          <div className="hidden flex-col items-center gap-2 md:flex">
            <UploadIcon size={32} className="text-muted" />
            <p className="text-lg font-medium">Drop a .docx here</p>
            <p className="text-sm text-muted">or</p>
          </div>
          <label
            className={`inline-flex min-h-12 w-full items-center justify-center gap-2 rounded-card bg-accent px-6 font-medium text-on-accent transition-colors has-focus-visible:outline-2 has-focus-visible:outline-offset-2 has-focus-visible:outline-accent md:w-auto ${
              opening ? 'cursor-progress' : 'cursor-pointer hover:bg-accent-hover'
            }`}
          >
            {opening && (
              <span
                aria-hidden="true"
                className="size-4 animate-spin rounded-full border-2 border-on-accent border-t-transparent"
              />
            )}
            {opening ? 'Opening…' : 'Import a .docx'}
            <input
              type="file"
              accept=".docx"
              className="sr-only"
              onChange={onChange}
              disabled={opening}
            />
          </label>
          <p className="text-sm text-muted">Save your text as .docx in WPS first.</p>
        </div>

        <PasteZone disabled={opening} onPaste={onPaste} />

        {error && (
          <p role="alert" className="mt-4 max-w-md text-center text-danger">
            {error}
          </p>
        )}

        {recent.length > 0 && (
          <RecentFiles files={recent} busy={opening} onOpen={onOpenRecent} onDelete={onDelete} />
        )}
      </main>
    </div>
  );
}
