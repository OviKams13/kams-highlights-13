/**
 * Recent files on Home (phase 8.4, a.ui-spec.md §2), in the order given (last
 * opened first). PC: Open and delete buttons; phone: the whole card opens the
 * file, the delete icon stays on the right.
 */
import { useState } from 'react';
import type { DocumentSummary } from '@/storage/db';
import { ConfirmDialog } from './ConfirmDialog';
import { TrashIcon } from './icons';

type RecentFilesProps = {
  files: readonly DocumentSummary[];
  /** A file is opening: no second one at the same time. */
  busy: boolean;
  onOpen: (id: string) => void;
  onDelete: (id: string) => void;
};

const DATE = new Intl.DateTimeFormat('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });

export function RecentFiles({ files, busy, onOpen, onDelete }: RecentFilesProps) {
  const [deleting, setDeleting] = useState<DocumentSummary | null>(null);

  return (
    <section aria-labelledby="recent-title" className="mt-8 w-full max-w-160">
      <h2 id="recent-title" className="mb-2 font-semibold">
        Recent files
      </h2>
      <ul className="flex flex-col gap-2">
        {files.map((file) => (
          <li
            key={file.id}
            className="relative rounded-card border border-line bg-surface p-3 md:p-4"
          >
            <div className="flex items-baseline justify-between gap-3">
              <h3 className="min-w-0 truncate font-medium">{file.name}</h3>
              <time
                dateTime={new Date(file.lastOpenedAt).toISOString()}
                className="shrink-0 text-sm text-muted"
              >
                {DATE.format(file.lastOpenedAt)}
              </time>
            </div>
            {file.preview && <p className="truncate text-sm text-muted">“{file.preview}”</p>}
            <div className="mt-1 flex items-center gap-2">
              <p className="mr-auto text-sm text-muted">
                {file.markedWordCount} / {file.wordCount} words highlighted
              </p>
              {/* Phone: an invisible button over the whole card. */}
              <button
                type="button"
                aria-label={`Open ${file.name}`}
                disabled={busy}
                onClick={() => onOpen(file.id)}
                className="cursor-pointer rounded-card text-sm font-medium transition-colors disabled:cursor-default max-md:absolute max-md:inset-0 max-md:text-transparent md:min-h-11 md:border md:border-line md:px-4 md:enabled:hover:bg-bg md:disabled:opacity-40"
              >
                Open
              </button>
              <button
                type="button"
                aria-label={`Delete ${file.name}`}
                title="Delete"
                disabled={busy}
                onClick={() => setDeleting(file)}
                className="relative inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-card text-danger transition-colors enabled:hover:bg-bg disabled:cursor-default disabled:opacity-40"
              >
                <TrashIcon />
              </button>
            </div>
          </li>
        ))}
      </ul>
      {deleting && (
        <ConfirmDialog
          question={`Delete ${deleting.name} from this device? The highlights saved here will be lost.`}
          confirmLabel="Delete"
          onCancel={() => setDeleting(null)}
          onConfirm={() => {
            setDeleting(null);
            onDelete(deleting.id);
          }}
        />
      )}
    </section>
  );
}
