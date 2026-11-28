/** A short message at the bottom of the screen, gone after 3 s (a.ui-spec.md §5). */
import { useEffect } from 'react';

export const TOAST_MS = 3000;

export type ToastMessage = {
  /** A new id restarts the timer and the fade, even for the same text. */
  id: number;
  text: string;
  error?: boolean;
};

type ToastProps = {
  message: ToastMessage | null;
  onDone: () => void;
};

export function Toast({ message, onDone }: ToastProps) {
  useEffect(() => {
    if (!message) return;
    const timer = setTimeout(onDone, TOAST_MS);
    return () => clearTimeout(timer);
  }, [message, onDone]);

  return (
    // The live region is always there, so screen readers announce what appears in it.
    <div
      role="status"
      className="pointer-events-none fixed inset-x-0 bottom-[calc(4.5rem+env(safe-area-inset-bottom))] z-20 flex justify-center px-4 md:bottom-6"
    >
      {message && (
        <p
          key={message.id}
          className={`toast max-w-full rounded-card px-4 py-3 text-sm break-words text-surface shadow-lg ${
            message.error ? 'bg-danger' : 'bg-text'
          }`}
        >
          {message.text}
        </p>
      )}
    </div>
  );
}
