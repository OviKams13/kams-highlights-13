/**
 * Marks → runs (phase 5.1, feasibility report §5.3; V2: phase 11.2).
 *
 * Mirrors `apply_marks()` and `set_highlight()` in a.prototype/docx_roundtrip.py,
 * for four properties instead of one: each run is split where the wanted style
 * changes, every piece gets a deep copy of the original w:rPr, and only the
 * direct `w:highlight`, `w:b`, `w:i` and `w:u` of that copy change, so that the
 * piece reads back with exactly its wanted mark (./read-marks.ts):
 * - a wanted property that is already on is left as it is (a double underline
 *   stays double, an existing colour stays);
 * - a wanted property that is off is written: `<w:highlight w:val="…"/>`,
 *   `<w:b/>`, `<w:i/>`, `<w:u w:val="single"/>`;
 * - a property that is on but not wanted is removed; an explicit "off"
 *   (`<w:b w:val="0"/>`, `<w:u w:val="none"/>`, `<w:highlight w:val="none"/>`)
 *   is kept, because it may override a style.
 * New elements are inserted in the schema order of w:rPr (CT_RPr).
 *
 * A run that already has the right marks everywhere is not touched at all.
 */
import { type MarkStyle, NO_STYLE, sameStyle, type StyledRange } from '@/core/marks';
import { flattenParagraph } from './paragraphs';
import { directStyle } from './read-marks';
import { W, isW, wChild } from './xml';

const XML_NS = 'http://www.w3.org/XML/1998/namespace';

/**
 * The children of w:rPr in schema order (ECMA-376 CT_RPr). Elements of other
 * namespaces (w14:*, …) come after all of them.
 */
const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
  'rPrChange',
];
const RANK: ReadonlyMap<string, number> = new Map(RPR_ORDER.map((local, i) => [local, i]));

/** A part of a run whose characters all have the same wanted mark. */
type Piece = { style: MarkStyle; nodes: ChildNode[] };

/** Creates `w:<local>` with the same prefix as the element `like`. */
function createW(like: Element, local: string): Element {
  const name = like.prefix ? `${like.prefix}:${local}` : local;
  return like.ownerDocument.createElementNS(W, name);
}

/** Sets `w:val` with the prefix of the run (as WPS and Word write it). */
function setVal(run: Element, element: Element, value: string): void {
  element.setAttributeNS(W, `${run.prefix ?? 'w'}:val`, value);
}

/** The direct w:rPr of `run`, created first in the run when it is missing. */
function ensureRPr(run: Element): Element {
  let rPr = wChild(run, 'rPr');
  if (!rPr) {
    rPr = createW(run, 'rPr');
    run.insertBefore(rPr, run.firstChild);
  }
  return rPr;
}

/** The `w:<local>` child of `rPr`, created at its place in the schema order. */
function ensureChild(run: Element, rPr: Element, local: string): Element {
  const existing = wChild(rPr, local);
  if (existing) return existing;
  const element = createW(run, local);
  const rank = RANK.get(local)!;
  const next = Array.from(rPr.children).find(
    (child) => child.namespaceURI !== W || (RANK.get(child.localName) ?? -1) > rank,
  );
  rPr.insertBefore(element, next ?? null);
  return element;
}

/** `<w:b/>` or `<w:i/>`: an explicit "off" loses its value, a missing one is created. */
function turnOn(run: Element, rPr: Element, local: 'b' | 'i'): void {
  const existing = wChild(rPr, local);
  if (existing) existing.removeAttributeNS(W, 'val');
  else ensureChild(run, rPr, local);
}

/** Writes `want` into the direct w:rPr of `run`, whose current mark is `has`. */
function writeStyle(run: Element, has: MarkStyle, want: MarkStyle): void {
  if (sameStyle(has, want)) return;
  const rPr = ensureRPr(run);

  if (want.bold !== has.bold) {
    if (want.bold) turnOn(run, rPr, 'b');
    else wChild(rPr, 'b')?.remove();
  }
  if (want.italic !== has.italic) {
    if (want.italic) turnOn(run, rPr, 'i');
    else wChild(rPr, 'i')?.remove();
  }
  if ((want.highlightColor ?? null) !== (has.highlightColor ?? null)) {
    if (want.highlightColor) setVal(run, ensureChild(run, rPr, 'highlight'), want.highlightColor);
    else wChild(rPr, 'highlight')?.remove();
  }
  if (want.underline !== has.underline) {
    if (want.underline) setVal(run, ensureChild(run, rPr, 'u'), 'single');
    else wChild(rPr, 'u')?.remove();
  }

  // An rPr left empty goes away.
  if (rPr.children.length === 0 && rPr.attributes.length === 0) rPr.remove();
}

/** A copy of the w:t `node` holding `text`, with `xml:space="preserve"` when it needs it. */
function textPiece(node: Element, text: string): Element {
  const copy = node.cloneNode(false) as Element;
  copy.textContent = text;
  if (/^\s|\s$/.test(text)) copy.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  else copy.removeAttributeNS(XML_NS, 'space');
  return copy;
}

/**
 * The content of `run` (without w:rPr) cut into same-mark pieces; adjacent
 * content with the same mark stays in one piece. Content without characters
 * (w:softHyphen, w:drawing, w:fldChar, …) stays with the piece before it, or
 * with the first piece. A run without any character gives no piece.
 */
function runPieces(
  run: Element,
  firstIndex: ReadonlyMap<Node, number>,
  wanted: readonly MarkStyle[],
): Piece[] {
  const pieces: Piece[] = [];
  let leading: ChildNode[] = [];
  const add = (style: MarkStyle, node: ChildNode) => {
    const last = pieces.at(-1);
    if (last && (last.style === style || sameStyle(last.style, style))) last.nodes.push(node);
    else {
      pieces.push({ style, nodes: [...leading, node] });
      leading = [];
    }
  };
  const at = (index: number) => wanted[index] ?? NO_STYLE;

  for (const child of Array.from(run.childNodes)) {
    if (isW(child, 'rPr')) continue;
    const start = firstIndex.get(child);
    if (start === undefined) {
      const last = pieces.at(-1);
      if (last) last.nodes.push(child);
      else leading.push(child);
      continue;
    }
    if (!isW(child, 't')) {
      add(at(start), child);
      continue;
    }
    const text = child.textContent ?? '';
    let from = 0;
    for (let i = 1; i <= text.length; i += 1) {
      const style = at(start + from);
      if (i < text.length && sameStyle(at(start + i), style)) continue;
      // The original element is kept when it does not need to be cut.
      add(style, from === 0 && i === text.length ? child : textPiece(child, text.slice(from, i)));
      from = i;
    }
  }
  return pieces;
}

function writeRun(
  run: Element,
  firstIndex: ReadonlyMap<Node, number>,
  wanted: readonly MarkStyle[],
): void {
  const pieces = runPieces(run, firstIndex, wanted);
  const rPr = wChild(run, 'rPr');
  const has = directStyle(rPr);

  const [only, ...rest] = pieces;
  if (!only) return;
  if (rest.length === 0) {
    writeStyle(run, has, only.style);
    return;
  }

  for (const piece of pieces) {
    const copy = run.cloneNode(false) as Element; // keeps the w:r attributes (rsid, …)
    if (rPr) copy.appendChild(rPr.cloneNode(true));
    copy.append(...piece.nodes);
    writeStyle(copy, has, piece.style);
    run.before(copy);
  }
  run.remove();
}

/**
 * Gives every character of the w:p `paragraph` (changed in place) exactly the
 * mark of the range it is in, and no mark outside the ranges. `ranges` are
 * offsets in the flattened paragraph text.
 */
export function applyMarks(paragraph: Element, ranges: readonly StyledRange[]): void {
  const { text, charMap, runs } = flattenParagraph(paragraph);
  const wanted = new Array<MarkStyle>(text.length).fill(NO_STYLE);
  for (const { start, end, style } of ranges) {
    wanted.fill(style, Math.max(0, start), Math.min(text.length, end));
  }
  const firstIndex = new Map<Node, number>();
  charMap.forEach(({ node }, i) => {
    if (!firstIndex.has(node)) firstIndex.set(node, i);
  });
  for (const run of runs) writeRun(run, firstIndex, wanted);
}
