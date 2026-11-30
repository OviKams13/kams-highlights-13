/**
 * Writes `text/html` and `text/plain` to the clipboard (phase 13.2) with the
 * asynchronous Clipboard API. It needs HTTPS (or localhost) and a recent tap.
 */
import type { ClipboardContent } from './clipboardContent';

/** @throws when the browser cannot copy formatted text, or refuses to. */
export async function copyToClipboard({ html, text }: ClipboardContent): Promise<void> {
  if (!navigator.clipboard?.write || typeof ClipboardItem === 'undefined') {
    throw new Error('This browser cannot write formatted text to the clipboard.');
  }
  await navigator.clipboard.write([
    new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([text], { type: 'text/plain' }),
    }),
  ]);
}
