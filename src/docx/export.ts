/**
 * Export (phase 5.2, ERD "Export"): the original package with the marks written
 * into word/document.xml. Every other zip record is copied byte for byte (./zip.ts).
 * Pasted text (phase 12.4) has no original file: a new, clean package is made.
 *
 * The open model is not changed: marks are written into a copy of the XML, so a
 * document can be exported again after more taps.
 */
import { exportRanges, type StyledUnits } from '@/core/marks';
import { mergeRuns, packageDocx } from './create';
import { DOCUMENT_PART, NUMBERING_PART } from './open';
import { collectParagraphs } from './paragraphs';
import { charMarks } from './read-marks';
import type { DocModel } from './types';
import { applyMarks } from './write';
import { replaceZipEntry } from './zip';

/** Default of the `filenameSuffix` setting (ERD A.3). */
export const DEFAULT_SUFFIX = '_highlighted';

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const NO_MARKS: StyledUnits = new Map();

const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** Marks (unit → style) per paragraphIndex (ERD "UI state"). A missing paragraph has no mark. */
export type DocumentMarks = ReadonlyMap<number, StyledUnits>;

/** `<name><suffix>.docx`, where `name` is the original name without its extension. */
export function exportFileName(name: string, suffix: string = DEFAULT_SUFFIX): string {
  return `${name.replace(/\.docx$/i, '')}${suffix}.docx`;
}

/**
 * A copy of the document XML with the marks written (phase 11.2): every word
 * gets exactly its mark; the characters outside the words follow `outsideStyle`
 * (src/core/marks.ts), from what they have in the open file.
 */
export function writeMarks(
  doc: Pick<DocModel, 'xml' | 'paragraphs'>,
  marks: DocumentMarks,
): XMLDocument {
  const xml = doc.xml.cloneNode(true) as XMLDocument;
  const elements = collectParagraphs(xml);
  for (const { index, text, charMap, words, gaps } of doc.paragraphs) {
    const element = elements[index];
    if (!element) continue;
    const original = charMarks(charMap);
    const ranges = exportRanges(
      text.length,
      marks.get(index) ?? NO_MARKS,
      words,
      gaps,
      (offset) => original[offset],
    );
    applyMarks(element, ranges);
  }
  return xml;
}

/**
 * The XML text with the declaration `standalone="yes"`, followed by the same
 * line break as in `source` (WPS writes `\r\n`). XMLSerializer does not give
 * the same declaration in every engine, so the nodes are serialized without it.
 */
export function serializeDocument(xml: XMLDocument, source: string): string {
  const lineBreak = /^\uFEFF?<\?xml\s[^>]*\?>(\s*)/.exec(source)?.[1] ?? '\r\n';
  const serializer = new XMLSerializer();
  const body = Array.from(xml.childNodes)
    // Some engines expose the declaration as a processing instruction.
    .filter((node) => node.nodeName !== 'xml')
    .map((node) => serializer.serializeToString(node))
    .join('');
  return DECLARATION + lineBreak + body;
}

/** Pasted text: the marked document in a new package (./create.ts). */
async function newPackage(doc: DocModel, marks: DocumentMarks, source: string) {
  const xml = writeMarks(doc, marks);
  mergeRuns(xml);
  const numbering = await doc.zip.file(NUMBERING_PART)?.async('string');
  return packageDocx(serializeDocument(xml, source), numbering);
}

/**
 * The .docx to download, named `<name><suffix>.docx`: the original file with
 * `marks`, or a new one for pasted text. A `File` is a `Blob` that carries its name.
 *
 * @throws ZipFormatError when the original package cannot be rewritten.
 */
export async function exportDocx(
  doc: DocModel,
  marks: DocumentMarks,
  suffix: string = DEFAULT_SUFFIX,
): Promise<File> {
  const part = doc.zip.file(DOCUMENT_PART);
  if (!part) throw new Error(`${DOCUMENT_PART} is missing from the open document.`);
  const source = await part.async('string');
  const bytes =
    doc.origin === 'paste'
      ? await newPackage(doc, marks, source)
      : await replaceZipEntry(
          doc.bytes,
          DOCUMENT_PART,
          new TextEncoder().encode(serializeDocument(writeMarks(doc, marks), source)),
        );
  return new File([new Uint8Array(bytes)], exportFileName(doc.name, suffix), { type: DOCX_MIME });
}
