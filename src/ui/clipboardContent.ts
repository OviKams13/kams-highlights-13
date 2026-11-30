/**
 * The open document as clipboard content (phase 13.2): HTML with inline styles
 * in the Word / WPS way, and plain text. The reverse of src/docx/html.ts.
 *
 * The marks are first written into a copy of the XML, as for Download, so what
 * is pasted looks like the downloaded file. A highlight is written twice:
 * `background-color` for browsers and most editors, `mso-highlight` for Word and
 * WPS, which should read it as a real highlight and not as shading.
 *
 * Left out, as in a paste (phase 12): pictures, links (their text stays),
 * spacing, column widths.
 */
import { DARK_YELLOW, HIGHLIGHT_HEX, type HighlightColor } from '@/core/marks';
import { type DocumentMarks, writeMarks } from '@/docx/export';
import { numberingLevel, resolveRunFormat } from '@/docx/format';
import { collectParagraphs, flattenParagraph } from '@/docx/paragraphs';
import type { Block, DocModel, ListMarker, ParagraphModel, RunFormat } from '@/docx/types';
import { layoutTable } from './tableLayout';

export type ClipboardContent = { html: string; text: string };

/**
 * The CSS name that Word writes in `mso-highlight` for each highlight colour
 * (`darkYellow` is `olive`, and `green` is Word's dark green).
 */
export const MSO_HIGHLIGHT: Readonly<Record<string, string>> = Object.freeze({
  black: 'black',
  blue: 'blue',
  cyan: 'aqua',
  darkBlue: 'navy',
  darkCyan: 'teal',
  darkGray: 'gray',
  darkGreen: 'green',
  darkMagenta: 'purple',
  darkRed: 'maroon',
  darkYellow: 'olive',
  green: 'lime',
  lightGray: 'silver',
  magenta: 'fuchsia',
  red: 'red',
  white: 'white',
  yellow: 'yellow',
});

/** The `type` of an <ol> and its CSS name, for each numbering format. */
const ORDERED: Readonly<Record<string, [type: string, css: string]>> = {
  lowerLetter: ['a', 'lower-alpha'],
  upperLetter: ['A', 'upper-alpha'],
  lowerRoman: ['i', 'lower-roman'],
  upperRoman: ['I', 'upper-roman'],
};

const CELL_STYLE = 'border:1px solid #000000;padding:0 5.4pt;vertical-align:top';

function escapeHtml(text: string): string {
  return text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

const attribute = (value: string) => escapeHtml(value).replaceAll('"', '&quot;');

const styleAttribute = (declarations: readonly string[]) =>
  declarations.length > 0 ? ` style="${attribute(declarations.join(';'))}"` : '';

function highlightDeclarations(color: HighlightColor): string[] {
  const known = color in MSO_HIGHLIGHT ? color : DARK_YELLOW;
  return [`background-color:${HIGHLIGHT_HEX[known]!}`, `mso-highlight:${MSO_HIGHLIGHT[known]!}`];
}

/** The inline style of a run. In a heading, "not bold" has to be said. */
function runDeclarations(format: RunFormat, heading: boolean): string[] {
  const out: string[] = [];
  const font = format.fontFamily?.replace(/["'\\;<>]/g, '').trim();
  if (font) out.push(`font-family:'${font}'`);
  if (format.sizePt) out.push(`font-size:${format.sizePt}pt`);
  if (format.color) out.push(`color:${format.color}`);
  if (format.highlight) out.push(...highlightDeclarations(format.highlight));
  if (format.bold) out.push('font-weight:bold');
  else if (heading) out.push('font-weight:normal');
  if (format.italic) out.push('font-style:italic');
  if (format.underline) out.push('text-decoration:underline');
  return out;
}

/**
 * The same text, with the spaces that HTML would collapse or drop made
 * non-breaking: all but the last of a series, and those at the ends of a line.
 * The length does not change.
 */
function keepSpaces(text: string): string {
  return text.replace(/ +/g, (spaces: string, start: number) => {
    const end = start + spaces.length;
    const atStart = start === 0 || text[start - 1] === '\n';
    const atEnd = end === text.length || text[end] === '\n';
    if (atStart || atEnd) return '\u00a0'.repeat(spaces.length);
    return `${'\u00a0'.repeat(spaces.length - 1)} `;
  });
}

/** Text → HTML: tabs and line breaks as Word writes them. */
function textHtml(text: string): string {
  return escapeHtml(text)
    .replaceAll('\t', '<span style="mso-tab-count:1;white-space:pre">\t</span>')
    .replaceAll('\n', '<br>')
    .replaceAll('\u00a0', '&nbsp;');
}

/** A paragraph of the marked copy: its spans and its plain text. */
function paragraphContent(
  doc: DocModel,
  { props }: ParagraphModel,
  element: Element,
): { html: string; text: string } {
  const { text, charMap } = flattenParagraph(element);
  const shown = keepSpaces(text);
  /** Neighbouring runs that look the same share one span. */
  const spans: { declarations: string[]; text: string }[] = [];
  let start = 0;
  while (start < charMap.length) {
    const run = charMap[start]!.run;
    let end = start + 1;
    while (end < charMap.length && charMap[end]!.run === run) end += 1;
    const declarations = runDeclarations(
      resolveRunFormat(doc.styles, props.styleId, run),
      props.headingLevel !== undefined,
    );
    const last = spans.at(-1);
    if (last && last.declarations.join(';') === declarations.join(';')) {
      last.text += shown.slice(start, end);
    } else {
      spans.push({ declarations, text: shown.slice(start, end) });
    }
    start = end;
  }
  const html = spans
    .map((span) => `<span${styleAttribute(span.declarations)}>${textHtml(span.text)}</span>`)
    .join('');
  return { html, text };
}

/** Alignment and, outside a list (which indents by itself), indentation. */
function paragraphDeclarations({ alignment, indent, list }: ParagraphModel['props']): string[] {
  const out = ['margin:0'];
  if (!list) {
    const { leftPt, rightPt, firstLinePt, hangingPt } = indent ?? {};
    if (leftPt) out.push(`margin-left:${leftPt}pt`);
    if (rightPt) out.push(`margin-right:${rightPt}pt`);
    if (hangingPt) out.push(`text-indent:${-hangingPt}pt`);
    else if (firstLinePt) out.push(`text-indent:${firstLinePt}pt`);
  }
  if (alignment) out.push(`text-align:${alignment}`);
  return out;
}

/** The number of each list paragraph (as src/docx/format.ts counts them). */
function listNumbers(doc: DocModel): Map<number, number> {
  const counters = new Map<string, number[]>();
  const numbers = new Map<number, number>();
  for (const { index, props } of doc.paragraphs) {
    if (!props.list) continue;
    const { numId, ilvl } = props.list;
    const values = counters.get(numId) ?? [];
    counters.set(numId, values);
    const start = numberingLevel(doc.numbering, numId, ilvl)?.start ?? 1;
    values[ilvl] = (values[ilvl] ?? start - 1) + 1;
    values.length = ilvl + 1; // deeper levels restart
    numbers.set(index, values[ilvl]);
  }
  return numbers;
}

/** The opening tag of the <ul> or <ol> of a list paragraph. */
function listTag(doc: DocModel, list: ListMarker, start: number) {
  if (list.kind === 'bullet') return { name: 'ul', open: '<ul style="margin:0">' };
  const format = numberingLevel(doc.numbering, list.numId, list.ilvl)?.numFmt ?? 'decimal';
  if (format === 'none') {
    return { name: 'ul', open: '<ul style="margin:0;list-style-type:none">' };
  }
  const [type, css] = ORDERED[format] ?? ['1', 'decimal'];
  return {
    name: 'ol',
    open: `<ol type="${type}" start="${start}" style="margin:0;list-style-type:${css}">`,
  };
}

/**
 * The whole document with `marks`, for the clipboard.
 *
 * Synchronous on purpose: some browsers only let a page write the clipboard
 * right after the tap.
 */
export function clipboardContent(doc: DocModel, marks: DocumentMarks): ClipboardContent {
  const elements = collectParagraphs(writeMarks(doc, marks));
  const numbers = listNumbers(doc);

  function render(blocks: readonly Block[]): { html: string; lines: string[] } {
    let html = '';
    const lines: string[] = [];
    /** The lists that are open, outermost first; each has an open <li>. */
    const open: { numId: string; ilvl: number; name: string }[] = [];
    const closeList = () => (html += `</li></${open.pop()!.name}>`);
    const closeLists = () => {
      while (open.length > 0) closeList();
    };

    for (const block of blocks) {
      if (block.kind === 'table') {
        closeLists();
        html += '<table border="1" cellspacing="0" style="border-collapse:collapse"><tbody>';
        for (const row of layoutTable(block.rows)) {
          html += '<tr>';
          const texts: string[] = [];
          for (const { cell, colSpan, rowSpan } of row) {
            const content = render(cell.blocks);
            const span =
              (colSpan > 1 ? ` colspan="${colSpan}"` : '') +
              (rowSpan > 1 ? ` rowspan="${rowSpan}"` : '');
            html += `<td${span} style="${CELL_STYLE}">${content.html}</td>`;
            texts.push(content.lines.join(' '));
          }
          html += '</tr>';
          lines.push(texts.join('\t'));
        }
        html += '</tbody></table>';
        continue;
      }

      const paragraph = doc.paragraphs[block.paragraphIndex]!;
      const element = elements[paragraph.index]!;
      const content = paragraphContent(doc, paragraph, element);
      const { list, headingLevel } = paragraph.props;
      const style = styleAttribute(paragraphDeclarations(paragraph.props));
      const heading = headingLevel === undefined ? undefined : `h${Math.min(headingLevel, 6)}`;
      const inner = content.html || '&nbsp;';
      lines.push(list ? `${list.text}\t${content.text}` : content.text);

      if (!list) {
        closeLists();
        const tag = heading ?? 'p';
        html += `<${tag}${style}>${inner}</${tag}>`;
        continue;
      }
      // Close the deeper lists, and another list at the same level.
      for (let top = open.at(-1); top; top = open.at(-1)) {
        if (top.ilvl < list.ilvl || (top.ilvl === list.ilvl && top.numId === list.numId)) break;
        closeList();
      }
      if (open.at(-1)?.ilvl === list.ilvl) {
        html += '</li>';
      } else {
        const tag = listTag(doc, list, numbers.get(paragraph.index)!);
        html += tag.open;
        open.push({ numId: list.numId, ilvl: list.ilvl, name: tag.name });
      }
      html += `<li${style}>${heading ? `<${heading}${style}>${inner}</${heading}>` : inner}`;
    }
    closeLists();
    return { html, lines };
  }

  const { html, lines } = render(doc.blocks);
  return {
    html: `<html><head><meta charset="utf-8"></head><body><!--StartFragment-->${html}<!--EndFragment--></body></html>`,
    text: lines.join('\n'),
  };
}
