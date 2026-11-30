/**
 * The marks model (D-07, ERD "Ranges ↔ units", phase 11.1).
 *
 * Highlights are stored as character ranges per paragraph, the same form as
 * the highlights already in a .docx. The tap rules work on units (word i = 2i,
 * gap i = 2i + 1). These pure functions convert between the two.
 *
 * V2 (phase 11): a mark is no longer "on/off" but a style per unit,
 * `{ highlightColor, bold, underline, italic }` (`MarkStyle`). The V1 plain
 * functions (`unitsFromRanges`, `rangesFromUnits`) are kept: they still define
 * which units a set of ranges covers, and they read the rows stored by V1.
 */
import type { Gap, Span } from './tokenize';
import { type Joinable, joinableFromGaps, normalizeMarks } from './units';

/** A highlighted character range [start, end) in the flattened paragraph text. */
export type CharRange = [start: number, end: number];

/**
 * Sorted, merged, non-overlapping ranges. Ranges that overlap or touch
 * (`[0, 3]` and `[3, 5]`) become one; empty or invalid ranges are dropped.
 */
export function mergeRanges(ranges: readonly (readonly [number, number])[]): CharRange[] {
  const sorted = ranges
    .filter(
      ([start, end]) =>
        Number.isInteger(start) && Number.isInteger(end) && start >= 0 && end > start,
    )
    .map(([start, end]): CharRange => [start, end])
    .sort((a, b) => a[0] - b[0] || a[1] - b[1]);

  const merged: CharRange[] = [];
  for (const range of sorted) {
    const last = merged.at(-1);
    if (last && range[0] <= last[1]) last[1] = Math.max(last[1], range[1]);
    else merged.push(range);
  }
  return merged;
}

/** True when one merged range covers the whole span (merged ranges never touch). */
function covered(merged: readonly CharRange[], span: Span): boolean {
  // Binary search for the last range that starts at or before span.start.
  let low = 0;
  let high = merged.length - 1;
  let found = -1;
  while (low <= high) {
    const mid = (low + high) >> 1;
    if (merged[mid]![0] <= span.start) {
      found = mid;
      low = mid + 1;
    } else {
      high = mid - 1;
    }
  }
  const range = merged[found];
  return range !== undefined && range[1] >= span.end;
}

/** True when at least one character of the span is in a merged range. */
function touched(merged: readonly CharRange[], span: Span): boolean {
  // Binary search for the first range that ends after span.start.
  let low = 0;
  let high = merged.length;
  while (low < high) {
    const mid = (low + high) >> 1;
    if (merged[mid]![1] <= span.start) low = mid + 1;
    else high = mid;
  }
  const range = merged[low];
  return range !== undefined && range[0] < span.end;
}

/**
 * The units marked by `ranges`:
 * - word i (unit 2i) when at least one character of its span is covered: a
 *   partial highlight is rounded up to the whole word (decision 2026-11-27);
 * - gap i (unit 2i + 1) when it is joinable, both its words are marked and its
 *   whole span is covered.
 * The result is passed through `normalizeMarks`.
 */
export function unitsFromRanges(
  ranges: readonly (readonly [number, number])[],
  words: readonly Span[],
  gaps: readonly Gap[],
): number[] {
  const merged = mergeRanges(ranges);
  const units: number[] = [];
  words.forEach((word, i) => {
    if (touched(merged, word)) units.push(2 * i);
  });
  const marked = new Set(units);
  gaps.forEach((gap, i) => {
    if (gap.joinable && marked.has(2 * i) && marked.has(2 * i + 2) && covered(merged, gap)) {
      units.push(2 * i + 1);
    }
  });
  return normalizeMarks(units, words.length, joinableFromGaps(gaps));
}

/**
 * The character ranges of the marked units: the union of the spans of the
 * marked words and gaps, merged. The units are normalized first, so a gap that
 * is not joinable or lacks one of its words is never highlighted.
 */
export function rangesFromUnits(
  units: readonly number[],
  words: readonly Span[],
  gaps: readonly Gap[],
): CharRange[] {
  const valid = normalizeMarks(units, words.length, joinableFromGaps(gaps));
  const spans: CharRange[] = [];
  for (const unit of valid) {
    const span = unit % 2 === 0 ? words[unit / 2] : gaps[(unit - 1) / 2];
    if (span) spans.push([span.start, span.end]);
  }
  return mergeRanges(spans);
}

/* ------------------------------------------------------------------------- */
/* V2: a mark is a style                                                     */
/* ------------------------------------------------------------------------- */

/**
 * A highlight colour of WordprocessingML (ST_HighlightColor): `darkYellow`,
 * `red`, `yellow`, `black`, … The pencil writes only `PEN_COLORS`, but a file
 * can bring any of them, and they are kept as they are.
 */
export type HighlightColor = string;

/**
 * The mark of one unit (phase 11.1): what the app writes in the run's *direct*
 * w:rPr. An unmarked unit has no entry; a mark has at least one property.
 */
export type MarkStyle = {
  highlightColor: HighlightColor | null;
  bold: boolean;
  underline: boolean;
  italic: boolean;
};

export const DARK_YELLOW: HighlightColor = 'darkYellow';
export const RED: HighlightColor = 'red';

/** Every highlight colour of WordprocessingML, as `#rrggbb`. */
export const HIGHLIGHT_HEX: Readonly<Record<string, string>> = Object.freeze({
  black: '#000000',
  blue: '#0000ff',
  cyan: '#00ffff',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGray: '#808080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  green: '#00ff00',
  lightGray: '#c0c0c0',
  magenta: '#ff00ff',
  red: '#ff0000',
  white: '#ffffff',
  yellow: '#ffff00',
});

/** The colours of the pencil (V2 palette). */
export const PEN_COLORS: readonly HighlightColor[] = [DARK_YELLOW, RED];

export const NO_STYLE: MarkStyle = Object.freeze({
  highlightColor: null,
  bold: false,
  underline: false,
  italic: false,
});

/** The pencil when the app starts: Dark Yellow only, which is the V1 behaviour. */
export const DEFAULT_PEN: MarkStyle = Object.freeze({ ...NO_STYLE, highlightColor: DARK_YELLOW });

/** A full style from some of its properties. */
export function markStyle(properties: Partial<MarkStyle> = {}): MarkStyle {
  return {
    highlightColor: properties.highlightColor ?? null,
    bold: properties.bold === true,
    underline: properties.underline === true,
    italic: properties.italic === true,
  };
}

export function isEmptyStyle(style: MarkStyle): boolean {
  return !style.highlightColor && !style.bold && !style.underline && !style.italic;
}

export function sameStyle(a: MarkStyle, b: MarkStyle): boolean {
  return (
    (a.highlightColor ?? null) === (b.highlightColor ?? null) &&
    a.bold === b.bold &&
    a.underline === b.underline &&
    a.italic === b.italic
  );
}

/** What two styles have in common (the colour only when it is the same). */
export function commonStyle(a: MarkStyle, b: MarkStyle): MarkStyle {
  return {
    highlightColor:
      a.highlightColor && a.highlightColor === b.highlightColor ? a.highlightColor : null,
    bold: a.bold && b.bold,
    underline: a.underline && b.underline,
    italic: a.italic && b.italic,
  };
}

/** True when `style` has every property of `part` (an empty `part` is always included). */
export function includesStyle(style: MarkStyle, part: MarkStyle): boolean {
  return (
    (!part.highlightColor || style.highlightColor === part.highlightColor) &&
    (!part.bold || style.bold) &&
    (!part.underline || style.underline) &&
    (!part.italic || style.italic)
  );
}

/** `style` with the properties of `part` added; the colour of `part` replaces another one. */
export function addStyle(style: MarkStyle, part: MarkStyle): MarkStyle {
  return {
    highlightColor: part.highlightColor ?? style.highlightColor,
    bold: style.bold || part.bold,
    underline: style.underline || part.underline,
    italic: style.italic || part.italic,
  };
}

/** `style` without the properties of `part`. */
export function removeStyle(style: MarkStyle, part: MarkStyle): MarkStyle {
  return {
    highlightColor:
      part.highlightColor && style.highlightColor === part.highlightColor
        ? null
        : style.highlightColor,
    bold: style.bold && !part.bold,
    underline: style.underline && !part.underline,
    italic: style.italic && !part.italic,
  };
}

/** The marks of one paragraph: unit → style (word i = 2i, gap i = 2i + 1), in unit order. */
export type StyledUnits = ReadonlyMap<number, MarkStyle>;

/** A character range [start, end) of the flattened paragraph text, with its style. */
export type StyledRange = { start: number; end: number; style: MarkStyle };

/** Same units with the same styles. */
export function sameStyledUnits(a: StyledUnits | undefined, b: StyledUnits | undefined): boolean {
  if (a === b) return true;
  if ((a?.size ?? 0) !== (b?.size ?? 0)) return false;
  for (const [unit, style] of a ?? []) {
    const other = b?.get(unit);
    if (!other || !sameStyle(style, other)) return false;
  }
  return true;
}

/** Words of a whole document with a highlight colour (B/U/I alone are not counted). */
export function countHighlightedWords(marks: ReadonlyMap<number, StyledUnits>): number {
  let count = 0;
  for (const units of marks.values()) {
    for (const [unit, style] of units) if (unit % 2 === 0 && style.highlightColor) count += 1;
  }
  return count;
}

const ALWAYS_JOINABLE: Joinable = () => true;

/**
 * Valid marks for a paragraph of `wordCount` words, sorted by unit:
 * - a word keeps its style when it has at least one property;
 * - a gap is kept only when it is joinable and both its words are marked, and
 *   only with what it shares with *both* of them (`gap ∩ left ∩ right`). So
 *   removing the highlight of a word also removes it from the gaps beside it,
 *   and a gap never carries a property that one of its words lacks.
 */
export function normalizeStyled(
  marks: Iterable<readonly [number, MarkStyle]>,
  wordCount: number,
  joinable: Joinable = ALWAYS_JOINABLE,
): Map<number, MarkStyle> {
  const last = 2 * wordCount - 2;
  const valid = new Map<number, MarkStyle>();
  for (const [unit, style] of marks) {
    if (Number.isInteger(unit) && unit >= 0 && unit <= last && !isEmptyStyle(style)) {
      valid.set(unit, markStyle(style));
    }
  }
  const out = new Map<number, MarkStyle>();
  for (const unit of [...valid.keys()].sort((a, b) => a - b)) {
    const style = valid.get(unit)!;
    if (unit % 2 === 0) {
      out.set(unit, style);
      continue;
    }
    const left = valid.get(unit - 1);
    const right = valid.get(unit + 1);
    if (!joinable(unit) || !left || !right) continue;
    const shared = commonStyle(style, commonStyle(left, right));
    if (!isEmptyStyle(shared)) out.set(unit, shared);
  }
  return out;
}

/**
 * A space can take the pen when it is joinable, both its words are marked and
 * both already have every property of the pen (V1: "both words highlighted").
 */
export function canStyleSpace(
  marks: StyledUnits,
  unit: number,
  pen: MarkStyle,
  joinable: Joinable = ALWAYS_JOINABLE,
): boolean {
  const left = marks.get(unit - 1);
  const right = marks.get(unit + 1);
  return (
    unit % 2 === 1 &&
    joinable(unit) &&
    left !== undefined &&
    right !== undefined &&
    !isEmptyStyle(pen) &&
    includesStyle(commonStyle(left, right), pen)
  );
}

/**
 * One tap with the pen (phase 11.4), the V2 form of `toggleMark`:
 * - a unit that already has every property of the pen loses them;
 * - otherwise it gets them: its other properties stay, and the pen's colour
 *   replaces another colour.
 * A space takes the pen only when `canStyleSpace` allows it. Words are never
 * joined by themselves. With the default pen (Dark Yellow only) on a file
 * without bold, underline or italic, this is exactly the V1 rule.
 */
export function tapUnit(
  marks: StyledUnits,
  unit: number,
  pen: MarkStyle,
  wordCount: number,
  joinable: Joinable = ALWAYS_JOINABLE,
): Map<number, MarkStyle> {
  const next = new Map(marks);
  if (unit % 2 === 0 || canStyleSpace(marks, unit, pen, joinable)) {
    const current = marks.get(unit) ?? NO_STYLE;
    next.set(
      unit,
      includesStyle(current, pen) ? removeStyle(current, pen) : addStyle(current, pen),
    );
  }
  return normalizeStyled(next, wordCount, joinable);
}

/** The colour that covers the most characters (the first one on a tie). */
function mainColour(counts: ReadonlyMap<HighlightColor, number>): HighlightColor | null {
  let best: HighlightColor | null = null;
  let bestCount = 0;
  for (const [colour, count] of counts) {
    if (count > bestCount) [best, bestCount] = [colour, count];
  }
  return best;
}

/**
 * The marks given by the style of each character (import, phase 11.3):
 * - a word takes a property when at least one of its characters has it (the
 *   2026-11-27 rule, now per property); its colour is the one that covers most
 *   of its characters;
 * - a gap takes what *all* its characters share, limited by `normalizeStyled`
 *   to what both its words have.
 *
 * @param styleAt the style of the character at an offset (undefined = none)
 */
export function styledUnitsFromChars(
  styleAt: (offset: number) => MarkStyle | undefined,
  words: readonly Span[],
  gaps: readonly Gap[],
): Map<number, MarkStyle> {
  const units: [number, MarkStyle][] = [];
  words.forEach((word, i) => {
    const colours = new Map<HighlightColor, number>();
    const style = { ...NO_STYLE };
    for (let offset = word.start; offset < word.end; offset += 1) {
      const char = styleAt(offset);
      if (!char) continue;
      if (char.highlightColor) {
        colours.set(char.highlightColor, (colours.get(char.highlightColor) ?? 0) + 1);
      }
      style.bold ||= char.bold;
      style.underline ||= char.underline;
      style.italic ||= char.italic;
    }
    style.highlightColor = mainColour(colours);
    units.push([2 * i, style]);
  });
  gaps.forEach((gap, i) => {
    let shared: MarkStyle | undefined;
    for (let offset = gap.start; offset < gap.end; offset += 1) {
      const char = styleAt(offset) ?? NO_STYLE;
      shared = shared ? commonStyle(shared, char) : char;
    }
    if (shared) units.push([2 * i + 1, shared]);
  });
  return normalizeStyled(units, words.length, joinableFromGaps(gaps));
}

/** Styled ranges → marks (rows stored by V2). Later ranges win where they overlap. */
export function styledUnitsFromRanges(
  ranges: readonly StyledRange[],
  words: readonly Span[],
  gaps: readonly Gap[],
): Map<number, MarkStyle> {
  const at: (MarkStyle | undefined)[] = [];
  for (const { start, end, style } of ranges) {
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end <= start) continue;
    const full = markStyle(style);
    for (let offset = start; offset < end; offset += 1) at[offset] = full;
  }
  return styledUnitsFromChars((offset) => at[offset], words, gaps);
}

/**
 * The styled character ranges of the marks: one range per unit, adjacent
 * ranges of the same style merged. The marks are normalized first.
 */
export function rangesFromStyledUnits(
  units: StyledUnits,
  words: readonly Span[],
  gaps: readonly Gap[],
): StyledRange[] {
  const valid = normalizeStyled(units, words.length, joinableFromGaps(gaps));
  const out: StyledRange[] = [];
  for (const [unit, style] of valid) {
    const span = unit % 2 === 0 ? words[unit / 2] : gaps[(unit - 1) / 2];
    if (!span || span.end <= span.start) continue;
    const last = out.at(-1);
    if (last && last.end === span.start && sameStyle(last.style, style)) last.end = span.end;
    else out.push({ start: span.start, end: span.end, style });
  }
  return out;
}

/** Bold, underline and italic all on: what a paragraph without words may keep. */
const ALL_FORMATTING: MarkStyle = Object.freeze({
  highlightColor: null,
  bold: true,
  underline: true,
  italic: true,
});

/**
 * The bold, underline and italic that a character *outside the words* (in a
 * gap, before the first word, after the last one) may keep from the file: those
 * that a word beside it has. `before` and `after` are the indices of the words
 * on each side (null when there is none). A paragraph without words keeps all.
 */
export function allowedOutside(
  units: StyledUnits,
  wordCount: number,
  before: number | null,
  after: number | null,
): MarkStyle {
  if (wordCount === 0) return ALL_FORMATTING;
  const left = before === null ? NO_STYLE : (units.get(2 * before) ?? NO_STYLE);
  const right = after === null ? NO_STYLE : (units.get(2 * after) ?? NO_STYLE);
  return {
    highlightColor: null,
    bold: left.bold || right.bold,
    underline: left.underline || right.underline,
    italic: left.italic || right.italic,
  };
}

/**
 * The style of a character outside the words (phase 11.2):
 * - its colour comes only from a joined gap (`base`): the V1 rule, a highlight
 *   outside the words and joined gaps is not kept;
 * - its bold, underline and italic are those of the joined gap, plus those it
 *   has in the file (`original`) that `allowed` also has. So a bold "Name:"
 *   keeps its bold colon, and a space loses its underline when neither of its
 *   words keeps one.
 */
export function outsideStyle(
  base: MarkStyle | undefined,
  original: MarkStyle | undefined,
  allowed: MarkStyle,
): MarkStyle {
  const from = base ?? NO_STYLE;
  const own = original ?? NO_STYLE;
  return {
    highlightColor: from.highlightColor,
    bold: from.bold || (own.bold && allowed.bold),
    underline: from.underline || (own.underline && allowed.underline),
    italic: from.italic || (own.italic && allowed.italic),
  };
}

/**
 * Every character's style on export (phase 11.2), as merged ranges (characters
 * without any style are left out):
 * - a word: exactly its mark;
 * - a gap, the text before the first word and after the last one: `outsideStyle`.
 *
 * @param length the length of the paragraph text
 * @param originalAt the mark of each character in the file (./read-marks.ts)
 */
export function exportRanges(
  length: number,
  units: StyledUnits,
  words: readonly Span[],
  gaps: readonly Gap[],
  originalAt: (offset: number) => MarkStyle | undefined,
): StyledRange[] {
  const valid = normalizeStyled(units, words.length, joinableFromGaps(gaps));
  const count = words.length;
  const at = new Array<MarkStyle>(length).fill(NO_STYLE);
  const outside = (start: number, end: number, base: MarkStyle | undefined, allowed: MarkStyle) => {
    for (let offset = start; offset < end; offset += 1) {
      at[offset] = outsideStyle(base, originalAt(offset), allowed);
    }
  };

  if (count === 0) {
    outside(0, length, undefined, allowedOutside(valid, 0, null, null));
  } else {
    outside(0, words[0]!.start, undefined, allowedOutside(valid, count, null, 0));
    words.forEach((word, i) => {
      at.fill(valid.get(2 * i) ?? NO_STYLE, word.start, word.end);
      const gap = gaps[i];
      if (gap)
        outside(gap.start, gap.end, valid.get(2 * i + 1), allowedOutside(valid, count, i, i + 1));
    });
    outside(words.at(-1)!.end, length, undefined, allowedOutside(valid, count, count - 1, null));
  }

  const out: StyledRange[] = [];
  at.forEach((style, offset) => {
    if (isEmptyStyle(style)) return;
    const last = out.at(-1);
    if (last && last.end === offset && sameStyle(last.style, style)) last.end = offset + 1;
    else out.push({ start: offset, end: offset + 1, style });
  });
  return out;
}

/** Plain (V1) ranges → Dark Yellow ranges: what V1 stored meant Dark Yellow. */
export function darkYellowRanges(ranges: readonly (readonly [number, number])[]): StyledRange[] {
  return mergeRanges(ranges).map(([start, end]) => ({
    start,
    end,
    style: markStyle({ highlightColor: DARK_YELLOW }),
  }));
}

/** The highlighted characters only, as plain merged ranges (the V1 `ranges` field). */
export function highlightedRanges(ranges: readonly StyledRange[]): CharRange[] {
  return mergeRanges(
    ranges
      .filter(({ style }) => style.highlightColor)
      .map(({ start, end }): CharRange => [start, end]),
  );
}
