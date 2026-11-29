/**
 * Autosave of one document (phase 8.3): each paragraph is written 300 ms after
 * its last change. Paragraphs due at the same time (a "Clear all") share one
 * write. A paragraph whose write failed goes with the next write.
 */

/** ERD "UI state". */
export type SaveState = 'saved' | 'saving' | 'unavailable';

export const SAVE_DELAY_MS = 300;

export type Autosave = ReturnType<typeof createAutosave>;

export function createAutosave(
  /** Writes the current highlights of these paragraphs. */
  save: (paragraphs: number[]) => Promise<void>,
  /** Called whenever `state()` may have changed. */
  onChange: () => void = () => {},
  delayMs = SAVE_DELAY_MS,
) {
  /** Paragraph → time at which it is written. */
  const waiting = new Map<number, number>();
  const failed = new Set<number>();
  const writing = new Set<Promise<void>>();
  /** The last write that ended has failed. */
  let broken = false;
  let timer: ReturnType<typeof setTimeout> | undefined;

  /** One timer, set for the paragraph that is due first. */
  function schedule(): void {
    clearTimeout(timer);
    if (waiting.size === 0) return;
    let next = Infinity;
    for (const due of waiting.values()) next = Math.min(next, due);
    timer = setTimeout(writeDue, Math.max(0, next - Date.now()));
  }

  function write(paragraphs: Iterable<number>): void {
    const batch = new Set([...failed, ...paragraphs]);
    failed.clear();
    for (const index of batch) waiting.delete(index);
    // Started at once (no queue): a write made while the page closes must not wait.
    // IndexedDB runs overlapping transactions in the order they were created.
    const done: Promise<void> = save([...batch])
      .then(
        () => {
          broken = false;
        },
        (error: unknown) => {
          console.error(error);
          broken = true;
          for (const index of batch) if (!waiting.has(index)) failed.add(index);
        },
      )
      .finally(() => {
        writing.delete(done);
        onChange();
      });
    writing.add(done);
  }

  function writeDue(): void {
    const now = Date.now();
    const due = Array.from(waiting).filter(([, time]) => time <= now);
    if (due.length > 0) write(due.map(([index]) => index));
    schedule();
    onChange();
  }

  return {
    /** A paragraph changed: write it after the delay. */
    change(paragraph: number): void {
      waiting.set(paragraph, Date.now() + delayMs);
      schedule();
      onChange();
    },
    /** Writes everything now; resolves when all writes have ended. */
    async flush(): Promise<void> {
      clearTimeout(timer);
      if (waiting.size > 0 || failed.size > 0) {
        write(waiting.keys());
        onChange();
      }
      await Promise.all(writing);
    },
    /** Nothing waits, nothing is being written, nothing was lost. */
    idle(): boolean {
      return waiting.size === 0 && writing.size === 0 && failed.size === 0;
    },
    /** After a failure, stays `unavailable` until a write succeeds (no flicker). */
    state(): SaveState {
      if (broken) return 'unavailable';
      return waiting.size > 0 || writing.size > 0 ? 'saving' : 'saved';
    },
  };
}
