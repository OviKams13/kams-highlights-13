/**
 * Clipboard content → pasted content (phases 12.2 and 12.3): the paragraphs,
 * lists, tables and runs from which ./create.ts writes a clean .docx.
 *
 * The HTML is parsed by DOMParser, which runs no script and loads nothing, and
 * is never put in the page: only its text and a few formatting values are kept.
 *
 * Marks (what the pencil can change): highlight colour (`mso-highlight`, the
 * background of a piece of text, <mark>), bold, underline, italic. Also kept:
 * font family, size, text colour, headings, alignment, lists and tables. Left
 * out: pictures, links (their text stays), margins, spacing.
 */
import { type MarkStyle, NO_STYLE } from '@/core/marks';
import {
  backgroundHighlight,
  type Declarations,
  elementDeclarations,
  firstColor,
  msoHighlight,
  parseColor,
  parseStyleSheet,
  type StyleRule,
  toHex,
} from './css';
import type {
  ListFormat,
  PastedAlignment,
  PastedBlock,
  PastedCell,
  PastedContent,
  PastedList,
  PastedRun,
} from './create';

/** Formatting that a piece of text gets from its elements. */
type TextStyle = {
  font?: string;
  sizePt?: number;
  /** `RRGGBB`. */
  color?: string;
  mark: MarkStyle;
};

type ListRef = { numId: number; ilvl: number };

type Context = {
  style: TextStyle;
  /** Spaces and line breaks of the source are kept. */
  pre: boolean;
  heading?: number;
  align?: PastedAlignment;
  /** The <ul> / <ol> around. */
  list?: { numId: number; ilvl: number };
  /** The <li> around: its first paragraph takes the bullet or number. */
  item?: { ref: ListRef; used: boolean };
};

type Segment = TextStyle & { text: string; pre: boolean };

/** The paragraph being filled. */
type Pending = {
  segments: Segment[];
  /** An empty paragraph that the source shows (`<p>&nbsp;</p>`, `<div><br></div>`). */
  explicit: boolean;
  /** Word and WPS list paragraph (`mso-list`), and the text of its bullet or number. */
  mso?: { key: string; ilvl: number; marker: string };
};

const SKIPPED = new Set(
  (
    'head style script noscript template title meta link base img picture video audio canvas svg ' +
    'math iframe frame object embed select option textarea input button map area'
  ).split(' '),
);

const BLOCKS = new Set(
  (
    'address article aside blockquote body caption center dd details dialog dir div dl dt ' +
    'fieldset figcaption figure footer form h1 h2 h3 h4 h5 h6 header hr html li main menu nav ' +
    'ol p pre section summary table tbody td tfoot th thead tr ul'
  ).split(' '),
);

const GENERIC_FONTS = new Set(
  (
    'serif sans-serif monospace cursive fantasy system-ui ui-serif ui-sans-serif ui-monospace ' +
    'ui-rounded math emoji fangsong inherit initial unset -apple-system blinkmacsystemfont'
  ).split(' '),
);

const NBSP = '\u00a0';

function fontFamily(value: string): string | undefined {
  for (const part of value.split(',')) {
    const name = part.replace(/["']/g, '').trim();
    if (name && !GENERIC_FONTS.has(name.toLowerCase())) return name;
  }
  return undefined;
}

/** `12pt` or `16px` in points; relative sizes are ignored. */
function sizeInPoints(value: string): number | undefined {
  const match = /^([\d.]+)\s*(pt|px)$/i.exec(value.trim());
  if (!match) return undefined;
  const size = Number(match[1]) * (match[2]!.toLowerCase() === 'px' ? 0.75 : 1);
  return size >= 1 && size <= 400 ? Math.round(size * 2) / 2 : undefined;
}

/** Black is the normal colour; a very light colour would be unreadable on the page. */
function textColor(value: string): string | undefined | null {
  const colour = parseColor(value);
  if (!colour) return null; // unknown: keep what the parent had
  const [r, g, b] = colour;
  const light = 0.299 * r + 0.587 * g + 0.114 * b > 215;
  return light || (r === 0 && g === 0 && b === 0) ? undefined : toHex(colour);
}

/** The text formatting inside `element`, from its parent's. */
function textStyle(
  element: Element,
  tag: string,
  css: Declarations,
  parent: TextStyle,
  block: boolean,
): TextStyle {
  const style: TextStyle = { ...parent };
  const mark: MarkStyle = { ...parent.mark };

  // What the tag means, before the CSS, which can cancel it (Google Docs:
  // <b style="font-weight:normal">).
  if (tag === 'b' || tag === 'strong') mark.bold = true;
  if (tag === 'i' || tag === 'em' || tag === 'cite' || tag === 'dfn') mark.italic = true;
  if (tag === 'u' || tag === 'ins') mark.underline = true;
  if (tag === 'mark') mark.highlightColor = 'yellow';
  if (tag === 'font') {
    const face = element.getAttribute('face');
    const color = element.getAttribute('color');
    if (face) style.font = fontFamily(face) ?? style.font;
    if (color) {
      const parsed = textColor(color);
      if (parsed !== null) style.color = parsed;
    }
  }

  const weight = css.get('font-weight')?.toLowerCase();
  // A heading is bold through its style: that is not a mark.
  if (weight && !/^h[1-6]$/.test(tag)) {
    if (weight === 'bold' || weight === 'bolder' || Number(weight) >= 600) mark.bold = true;
    else if (weight === 'normal' || weight === 'lighter' || Number(weight) > 0) mark.bold = false;
  }
  const slant = css.get('font-style')?.toLowerCase();
  if (slant) mark.italic = slant.startsWith('italic') || slant.startsWith('oblique');
  const decoration = `${css.get('text-decoration') ?? ''} ${
    css.get('text-decoration-line') ?? ''
  }`.toLowerCase();
  const wordUnderline = css.get('text-underline')?.toLowerCase();
  if (decoration.includes('underline') || (wordUnderline && wordUnderline !== 'none')) {
    // A link is underlined by its style, as in a .docx: not a mark.
    if (tag !== 'a') mark.underline = true;
  } else if (decoration.includes('none') && (tag === 'u' || tag === 'ins')) {
    mark.underline = false;
  }

  const highlight = css.get('mso-highlight');
  if (highlight) {
    mark.highlightColor = msoHighlight(highlight);
  } else if (!block) {
    // The background of a block is the shading of a page or a box, not a highlight.
    const background = css.get('background-color') ?? css.get('background');
    const colour = background ? firstColor(background) : undefined;
    if (colour) mark.highlightColor = backgroundHighlight(colour) ?? null;
  }

  const family = css.get('font-family');
  if (family) style.font = fontFamily(family) ?? style.font;
  const size = css.get('font-size');
  if (size) style.sizePt = sizeInPoints(size) ?? style.sizePt;
  const color = css.get('color');
  if (color) {
    const parsed = textColor(color);
    if (parsed !== null) style.color = parsed;
  }

  style.mark = mark;
  return style;
}

function alignment(element: Element, css: Declarations): PastedAlignment | undefined {
  const value = (css.get('text-align') ?? element.getAttribute('align') ?? '').toLowerCase();
  if (value === 'center' || value === 'right' || value === 'justify' || value === 'left') {
    return value;
  }
  return element.localName === 'center' ? 'center' : undefined;
}

const ORDERED_TYPES: Readonly<Record<string, ListFormat>> = {
  a: 'lowerLetter',
  A: 'upperLetter',
  i: 'lowerRoman',
  I: 'upperRoman',
  '1': 'decimal',
};

const CSS_LIST_TYPES: Readonly<Record<string, ListFormat>> = {
  decimal: 'decimal',
  'lower-alpha': 'lowerLetter',
  'lower-latin': 'lowerLetter',
  'upper-alpha': 'upperLetter',
  'upper-latin': 'upperLetter',
  'lower-roman': 'lowerRoman',
  'upper-roman': 'upperRoman',
};

/** Bullet or number, from the text Word or WPS draws before a list paragraph. */
function markerLevel(marker: string): { format: ListFormat; start: number } {
  const text = marker.replace(/\s/g, '');
  const number = /^\(?(?:\d+\.)*(\d+)[.)]?$/.exec(text);
  if (number) return { format: 'decimal', start: Number(number[1]) };
  // "o" is Word's second-level bullet: a letter needs a dot or a bracket.
  if (/^\(?[ivx]+[.)]$/.test(text)) return { format: 'lowerRoman', start: 1 };
  if (/^\(?[IVX]+[.)]$/.test(text)) return { format: 'upperRoman', start: 1 };
  if (/^\(?[a-z][.)]$/.test(text)) return { format: 'lowerLetter', start: 1 };
  if (/^\(?[A-Z][.)]$/.test(text)) return { format: 'upperLetter', start: 1 };
  return { format: 'bullet', start: 1 };
}

/** Numbering definitions, built as the lists are met. */
function createLists() {
  const lists: PastedList[] = [];
  const byKey = new Map<string, PastedList>();
  const add = () => {
    const list: PastedList = { numId: lists.length + 1, levels: new Map() };
    lists.push(list);
    return list;
  };
  return {
    lists,
    add,
    /** The list of a Word `mso-list` identifier, created on first use. */
    keyed(key: string): PastedList {
      let list = byKey.get(key);
      if (!list) {
        list = add();
        byKey.set(key, list);
      }
      return list;
    },
  };
}

const sameFormatting = (a: PastedRun, b: PastedRun) =>
  a.font === b.font &&
  a.sizePt === b.sizePt &&
  a.color === b.color &&
  a.mark.highlightColor === b.mark.highlightColor &&
  a.mark.bold === b.mark.bold &&
  a.mark.underline === b.mark.underline &&
  a.mark.italic === b.mark.italic;

/** Appends a run, joined with the last one when they look the same. */
function appendRun(runs: PastedRun[], run: PastedRun): void {
  const last = runs.at(-1);
  if (last && sameFormatting(last, run)) last.text += run.text;
  else runs.push(run);
}

/**
 * The runs of a paragraph, with the white space handled as a browser does: runs
 * of spaces become one, and none stays at the start or the end of a line.
 */
function toRuns(segments: readonly Segment[]): PastedRun[] {
  const kept: (Segment & { text: string })[] = [];
  /** A collapsible space would be dropped here. */
  let atGap = true;
  const trimEnd = () => {
    while (kept.length > 0) {
      const last = kept.at(-1)!;
      if (last.pre || !last.text.endsWith(' ')) return;
      last.text = last.text.slice(0, -1);
      if (last.text) return;
      kept.pop();
    }
  };
  for (const segment of segments) {
    let { text } = segment;
    if (!segment.pre && atGap && text.startsWith(' ')) text = text.slice(1);
    if (!text) continue;
    if (text.startsWith('\n')) trimEnd();
    kept.push({ ...segment, text });
    atGap = text.endsWith('\n') || (!segment.pre && text.endsWith(' '));
  }
  trimEnd();

  // The line break that ends a block shows nothing.
  const last = kept.at(-1);
  if (last?.text.endsWith('\n')) {
    last.text = last.text.slice(0, -1);
    if (!last.text) kept.pop();
  }

  // Non-breaking spaces beside spaces only keep them from collapsing: plain
  // spaces. A single one (as in "word\u00a0:") stays.
  const joined = kept.map(({ text }) => text).join('');
  if (!joined.trim()) return [];
  const spaced = joined.replace(/[ \u00a0]{2,}/g, (spaces) => ' '.repeat(spaces.length));

  const runs: PastedRun[] = [];
  let offset = 0;
  for (const { text, font, sizePt, color, mark } of kept) {
    const piece = spaced.slice(offset, offset + text.length);
    offset += text.length;
    appendRun(runs, { text: piece, font, sizePt, color, mark });
  }
  return runs;
}

/** The rows of a <table>, without those of the tables inside it. */
function tableRows(table: Element): Element[] {
  const rows: Element[] = [];
  for (const child of Array.from(table.children)) {
    if (child.localName === 'tr') rows.push(child);
    else if (['thead', 'tbody', 'tfoot'].includes(child.localName)) {
      rows.push(...Array.from(child.children).filter((row) => row.localName === 'tr'));
    }
  }
  return rows;
}

const span = (cell: Element, name: 'colspan' | 'rowspan', max: number) => {
  const value = Number.parseInt(cell.getAttribute(name) ?? '', 10);
  return value > 1 ? Math.min(value, max) : 1;
};

function createWalker(rules: readonly StyleRule[]) {
  const lists = createLists();
  let blocks: PastedBlock[] = [];
  let pending: Pending = { segments: [], explicit: false };

  /** Ends the current paragraph; `context` is that of the block it belongs to. */
  function flush(context: Context): void {
    const { segments, explicit, mso } = pending;
    pending = { segments: [], explicit: false };
    const runs = toRuns(segments);
    if (runs.length === 0 && !explicit) return;

    let list: ListRef | undefined;
    if (mso) {
      const definition = lists.keyed(mso.key);
      if (!definition.levels.has(mso.ilvl)) {
        definition.levels.set(mso.ilvl, markerLevel(mso.marker));
      }
      list = { numId: definition.numId, ilvl: mso.ilvl };
    } else if (context.item && !context.item.used && runs.length > 0) {
      context.item.used = true;
      list = context.item.ref;
    }
    blocks.push({
      kind: 'paragraph',
      runs,
      heading: context.heading,
      align: context.align,
      list,
    });
  }

  function addText(raw: string, context: Context): void {
    if (context.pre) {
      const text = raw.replace(/\r\n?/g, '\n');
      if (text) pending.segments.push({ ...context.style, text, pre: true });
      return;
    }
    const text = raw.replace(/[ \t\r\n\f]+/g, ' ');
    if (!text) return;
    if (text.includes(NBSP)) pending.explicit = true;
    // Source formatting between two blocks.
    if (text === ' ' && pending.segments.length === 0) return;
    pending.segments.push({ ...context.style, text, pre: false });
  }

  function walkChildren(parent: Node, context: Context): void {
    for (const node of Array.from(parent.childNodes)) {
      if (node.nodeType === 3) addText(node.nodeValue ?? '', context);
      else if (node.nodeType === 1) walkElement(node as Element, context);
    }
  }

  function walkTable(table: Element, context: Context): void {
    const rows: PastedCell[][] = [];
    const trs = tableRows(table);
    trs.forEach((tr, rowIndex) => {
      const cells: PastedCell[] = [];
      const rowCss = elementDeclarations(tr, rules);
      for (const td of Array.from(tr.children)) {
        if (td.localName !== 'td' && td.localName !== 'th') continue;
        const css = elementDeclarations(td, rules);
        if (css.get('display')?.toLowerCase() === 'none') continue;
        const inner: Context = {
          style: textStyle(td, td.localName, css, context.style, true),
          pre: context.pre,
          align: alignment(td, css) ?? alignment(tr, rowCss),
        };
        const outer = blocks;
        blocks = [];
        walkChildren(td, inner);
        flush(inner);
        cells.push({
          blocks,
          colSpan: span(td, 'colspan', 63),
          rowSpan: span(td, 'rowspan', trs.length - rowIndex),
        });
        blocks = outer;
      }
      rows.push(cells);
    });
    if (rows.some((cells) => cells.length > 0)) blocks.push({ kind: 'table', rows });
  }

  function walkElement(element: Element, context: Context): void {
    const tag = element.localName.toLowerCase();
    if (SKIPPED.has(tag)) return;
    const css = elementDeclarations(element, rules);
    if (css.get('display')?.toLowerCase() === 'none' || css.get('mso-hide') === 'all') return;

    if (tag === 'br') {
      if (element.classList.contains('Apple-interchange-newline')) return;
      pending.explicit = true;
      pending.segments.push({ ...context.style, text: '\n', pre: true });
      return;
    }
    const msoList = css.get('mso-list');
    // The bullet or number that Word and WPS write as text: the list draws it.
    if (msoList?.toLowerCase() === 'ignore' && pending.mso) {
      pending.mso.marker += element.textContent ?? '';
      return;
    }
    const tabs = Number.parseInt(css.get('mso-tab-count') ?? '', 10);
    if (tabs > 0) {
      pending.segments.push({
        ...context.style,
        text: '\t'.repeat(Math.min(tabs, 20)),
        pre: true,
      });
      return;
    }

    const block = BLOCKS.has(tag);
    const whiteSpace = css.get('white-space')?.toLowerCase();
    const inner: Context = {
      ...context,
      style: textStyle(element, tag, css, context.style, block),
      pre: whiteSpace ? /^(pre|break-spaces)/.test(whiteSpace) : context.pre || tag === 'pre',
    };
    if (!block) {
      walkChildren(element, inner);
      return;
    }

    flush(context);
    const heading = /^h([1-6])$/.exec(tag);
    if (heading) inner.heading = Number(heading[1]);
    inner.align = alignment(element, css) ?? context.align;

    if (tag === 'table') {
      const caption = Array.from(element.children).find((c) => c.localName === 'caption');
      if (caption) walkElement(caption, inner);
      walkTable(element, inner);
      return;
    }
    if (tag === 'ul' || tag === 'ol' || tag === 'menu') {
      const ilvl = context.list ? Math.min(context.list.ilvl + 1, 8) : 0;
      const definition = lists.add();
      const type =
        ORDERED_TYPES[element.getAttribute('type') ?? ''] ??
        CSS_LIST_TYPES[css.get('list-style-type')?.toLowerCase() ?? ''];
      const start = Number.parseInt(element.getAttribute('start') ?? '', 10);
      definition.levels.set(
        ilvl,
        tag === 'ol'
          ? { format: type ?? 'decimal', start: start >= 0 ? start : 1 }
          : { format: 'bullet', start: 1 },
      );
      inner.list = { numId: definition.numId, ilvl };
      inner.item = undefined;
    }
    if (tag === 'li') {
      let ref: ListRef | undefined = context.list;
      if (!ref) {
        // A copy that starts inside a list has bare <li> elements.
        const definition = lists.keyed('bare');
        definition.levels.set(0, { format: 'bullet', start: 1 });
        ref = { numId: definition.numId, ilvl: 0 };
      }
      inner.item = { ref, used: false };
    }
    const word = msoList && /^(\S+)\s+level(\d)(?:\s+(\S+))?/i.exec(msoList);
    if (word) {
      pending.mso = {
        key: `${word[1]} ${word[3] ?? ''}`,
        ilvl: Math.min(Math.max(Number(word[2]) - 1, 0), 8),
        marker: '',
      };
    }
    if (tag === 'p' && element.childNodes.length > 0) pending.explicit = true;

    walkChildren(element, inner);
    flush(inner);
  }

  return {
    run(root: Element): PastedContent {
      const context: Context = { style: { mark: NO_STYLE }, pre: false };
      walkElement(root, context);
      flush(context);
      return { blocks, lists: lists.lists };
    },
  };
}

/** True when some paragraph holds text. */
export function hasText(blocks: readonly PastedBlock[]): boolean {
  return blocks.some((block) =>
    block.kind === 'paragraph'
      ? block.runs.some(({ text }) => text.trim() !== '')
      : block.rows.some((cells) => cells.some((cell) => hasText(cell.blocks))),
  );
}

const isEmptyParagraph = (block: PastedBlock | undefined) =>
  block?.kind === 'paragraph' && block.runs.length === 0;

/** Without the empty paragraphs at the start and the end. */
function trimBlocks(blocks: PastedBlock[]): PastedBlock[] {
  let start = 0;
  let end = blocks.length;
  while (start < end && isEmptyParagraph(blocks[start])) start += 1;
  while (end > start && isEmptyParagraph(blocks[end - 1])) end -= 1;
  return blocks.slice(start, end);
}

/** The `text/html` of the clipboard (phase 12.2). */
export function parseHtml(html: string): PastedContent {
  const document = new DOMParser().parseFromString(html, 'text/html');
  const rules = Array.from(document.querySelectorAll('style')).flatMap((style) =>
    parseStyleSheet(style.textContent ?? ''),
  );
  const content = createWalker(rules).run(document.body);
  return { blocks: trimBlocks(content.blocks), lists: content.lists };
}

/** The `text/plain` of the clipboard (phase 12.3): one paragraph per line. */
export function parsePlainText(text: string): PastedContent {
  const blocks = text.split(/\r\n|\r|\n|\u2029/).map((line): PastedBlock => {
    return {
      kind: 'paragraph',
      runs: line.trim() ? [{ text: line, mark: NO_STYLE }] : [],
    };
  });
  return { blocks: trimBlocks(blocks), lists: [] };
}
