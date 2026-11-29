/**
 * A yes / no question in a native modal dialog (focus kept inside, Escape
 * cancels). Cancel is first, so it has the focus.
 */
import { useEffect, useRef } from 'react';

type ConfirmDialogProps = {
  question: string;
  /** Label of the button that does it (shown as dangerous). */
  confirmLabel: string;
  onConfirm: () => void;
  onCancel: () => void;
};

const BUTTON =
  'inline-flex min-h-11 min-w-24 cursor-pointer items-center justify-center rounded-card px-4 text-sm font-medium';

export function ConfirmDialog({ question, confirmLabel, onConfirm, onCancel }: ConfirmDialogProps) {
  const ref = useRef<HTMLDialogElement>(null);

  useEffect(() => {
    const dialog = ref.current;
    if (!dialog || dialog.open) return;
    if (typeof dialog.showModal === 'function') dialog.showModal();
    else dialog.setAttribute('open', ''); // very old browsers (and jsdom)
    return () => dialog.close?.();
  }, []);

  return (
    <dialog
      ref={ref}
      aria-labelledby="confirm-question"
      // Escape: let React remove the dialog.
      onCancel={(event) => {
        event.preventDefault();
        onCancel();
      }}
      className="fixed inset-0 m-auto w-[min(24rem,calc(100vw-2rem))] rounded-card border border-line bg-surface p-5 text-text shadow-lg backdrop:bg-black/40"
    >
      <p id="confirm-question" className="break-words">
        {question}
      </p>
      <div className="mt-5 flex justify-end gap-2">
        <button type="button" className={`${BUTTON} border border-line`} onClick={onCancel}>
          Cancel
        </button>
        <button type="button" className={`${BUTTON} bg-danger text-surface`} onClick={onConfirm}>
          {confirmLabel}
        </button>
      </div>
    </dialog>
  );
}
