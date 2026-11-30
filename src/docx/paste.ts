/**
 * Pasted content → an open document (phase 12). The clipboard becomes a clean
 * .docx in memory (./create.ts), which is then opened like any file: the same
 * preview, the same rules for the marks, the same saving on the device. Its
 * model says `origin: 'paste'`, so that its download is a new file (./export.ts).
 */
import { createDocx, type PastedContent } from './create';
import { hasText, parseHtml, parsePlainText } from './html';
import { DocxOpenError, openDocx } from './open';
import type { DocModel } from './types';

/** What the clipboard offers; an absent type is an empty string. */
export type Clipboard = { html: string; text: string };

const two = (n: number) => String(n).padStart(2, '0');

/** `Pasted text 2026-11-30 14.05.docx`, in local time. */
export function pastedName(now: Date): string {
  const date = `${now.getFullYear()}-${two(now.getMonth() + 1)}-${two(now.getDate())}`;
  return `Pasted text ${date} ${two(now.getHours())}.${two(now.getMinutes())}.docx`;
}

/** The HTML when it gives text (12.2), otherwise the plain text (12.3). */
export function readClipboard({ html, text }: Clipboard): PastedContent | undefined {
  if (html.trim()) {
    try {
      const content = parseHtml(html);
      if (hasText(content.blocks)) return content;
    } catch (error) {
      console.warn('The pasted HTML could not be read', error);
    }
  }
  const content = parsePlainText(text);
  return hasText(content.blocks) ? content : undefined;
}

/**
 * @throws DocxOpenError (`empty-paste`) when there is no text to open.
 */
export async function openPasted(clipboard: Clipboard, now = new Date()): Promise<DocModel> {
  const content = readClipboard(clipboard);
  if (!content) throw new DocxOpenError('empty-paste');
  const doc = await openDocx(await createDocx(content), pastedName(now));
  return { ...doc, origin: 'paste' };
}
