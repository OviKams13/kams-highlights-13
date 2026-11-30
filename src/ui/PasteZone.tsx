/**
 * Where text is pasted on Home (phase 12.1). A real text box, so that Ctrl+V
 * works on a PC and "Paste" appears after a long press on a phone. A paste opens
 * at once, with its formatting; the box itself keeps nothing of it.
 *
 * Some phone keyboards insert the clipboard as typed text, without a paste
 * event: a button then opens what is in the box, as plain text.
 */
import { type ClipboardEvent, useState } from 'react';
import type { Clipboard } from '@/docx/paste';

type PasteZoneProps = {
  disabled: boolean;
  onPaste: (clipboard: Clipboard) => void;
};

export function PasteZone({ disabled, onPaste }: PasteZoneProps) {
  const [draft, setDraft] = useState('');

  function paste(event: ClipboardEvent<HTMLTextAreaElement>) {
    event.preventDefault();
    const data = event.clipboardData;
    setDraft('');
    onPaste({ html: data.getData('text/html'), text: data.getData('text/plain') });
  }

  return (
    <div className="mt-6 flex w-full max-w-160 flex-col items-center gap-2">
      <label htmlFor="paste-zone" className="font-semibold">
        Or paste your text
      </label>
      <textarea
        id="paste-zone"
        rows={3}
        value={draft}
        disabled={disabled}
        onPaste={paste}
        onChange={(event) => setDraft(event.currentTarget.value)}
        placeholder="Click or press here, then paste (Ctrl+V, or Paste on a phone)."
        className="w-full resize-none rounded-card border border-line bg-surface p-3 text-center focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-accent disabled:cursor-progress disabled:opacity-60"
      />
      {draft.trim() !== '' && (
        <button
          type="button"
          disabled={disabled}
          onClick={() => {
            setDraft('');
            onPaste({ html: '', text: draft });
          }}
          className="min-h-12 w-full cursor-pointer rounded-card border border-line bg-surface px-6 font-medium disabled:cursor-default md:w-auto"
        >
          Open this text
        </button>
      )}
    </div>
  );
}
