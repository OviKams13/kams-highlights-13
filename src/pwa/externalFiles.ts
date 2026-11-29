/**
 * Files that reach the installed app from the system (phase 9.2): "Open with" on
 * desktop Chrome/Edge (`file_handlers`), and Share on Android (`share_target`).
 * Where neither exists, nothing happens and the import button remains.
 */
import { SHARE_PARAM, takeSharedFile } from './share';

/** The part of the File Handling API used here (not in TypeScript's DOM types). */
type LaunchParams = { files?: readonly { getFile(): Promise<File> }[] };
type LaunchQueue = { setConsumer(consumer: (params: LaunchParams) => void): void };

type Receiver = {
  onFile: (file: File) => void;
  /** A file was announced but could not be read. */
  onFailure: () => void;
};

/**
 * Delivers the file the app was opened with, and those opened later in this
 * window. Safe to call twice: each file is delivered once.
 */
export function receiveExternalFiles({ onFile, onFailure }: Receiver): void {
  const { launchQueue } = window as Window & { launchQueue?: LaunchQueue };
  launchQueue?.setConsumer(({ files }) => {
    // One document at a time: the first file.
    const first = files?.[0];
    if (!first) return; // an ordinary launch
    first.getFile().then(onFile, (error: unknown) => {
      console.warn(error);
      onFailure();
    });
  });

  const url = new URL(window.location.href);
  if (!url.searchParams.has(SHARE_PARAM)) return;
  // At once, so that a reload (or a second call) does not look for the file again.
  url.searchParams.delete(SHARE_PARAM);
  window.history.replaceState(window.history.state, '', url);

  Promise.resolve()
    .then(() => takeSharedFile(window.caches))
    .then(
      (file) => (file ? onFile(file) : onFailure()),
      (error: unknown) => {
        console.warn(error);
        onFailure();
      },
    );
}
