/**
 * Giving the exported file to the user (phase 7.2, D-11, a.ui-spec.md §5):
 * the Share sheet on a phone when the browser accepts the file, a plain
 * download everywhere else.
 */

export type Delivery = 'shared' | 'downloaded' | 'cancelled';

/**
 * How long the object URL stays alive after the click: a browser may read the
 * Blob a while later (e.g. after asking where to save it).
 */
export const URL_LIFETIME_MS = 60_000;

/**
 * A phone or tablet: the main pointer is a finger. Desktop browsers can share
 * files too, but a PC must download.
 */
function isTouchDevice(): boolean {
  return window.matchMedia?.('(pointer: coarse)').matches ?? false;
}

function downloadFile(file: File): void {
  const url = URL.createObjectURL(file);
  const link = document.createElement('a');
  link.href = url;
  link.download = file.name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), URL_LIFETIME_MS);
}

export async function deliverFile(file: File): Promise<Delivery> {
  const data = { files: [file] };
  if (isTouchDevice() && navigator.canShare?.(data)) {
    try {
      await navigator.share(data);
      return 'shared';
    } catch (error) {
      const name = (error as { name?: string } | null)?.name;
      // The user closed the sheet, or one is already open.
      if (name === 'AbortError' || name === 'InvalidStateError') return 'cancelled';
      // Refused (Chromium does not list .docx as shareable, or the tap is too
      // old): download instead.
    }
  }
  downloadFile(file);
  return 'downloaded';
}
