/**
 * Save state under the file name (phase 8.3, a.ui-spec.md §3). PC: a dot and
 * the words; phone: the dot (with a tick when saved), the words for screen
 * readers only.
 */
import type { SaveState } from '@/storage/autosave';

const STATES: Record<SaveState, { label: string; dot: string; text: string; title?: string }> = {
  saved: { label: 'Saved', dot: 'bg-saved', text: 'text-muted' },
  saving: { label: 'Saving…', dot: 'bg-muted', text: 'text-muted' },
  unavailable: {
    label: 'Not saved on this device',
    dot: 'bg-danger',
    text: 'text-danger',
    title:
      'This browser does not let the app store your work (for example in a private window, or when the storage is full). Download the file to keep your highlights.',
  },
};

export function SaveStatus({ state }: { state: SaveState }) {
  const { label, dot, text, title } = STATES[state];
  return (
    <p
      data-testid="save-status"
      title={title ?? label}
      className={`flex shrink-0 items-center gap-1.5 text-xs whitespace-nowrap ${text}`}
    >
      <span aria-hidden="true" className={`size-2 rounded-full ${dot}`} />
      {state === 'saved' && (
        <span aria-hidden="true" className="md:hidden">
          ✓
        </span>
      )}
      <span className="sr-only md:not-sr-only">{label}</span>
    </p>
  );
}
