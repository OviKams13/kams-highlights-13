/**
 * Document formatting → CSS (feasibility report §5.2, a.ui-spec.md §4).
 *
 * Every document length goes through `--doc-scale` (globals.css), the length of
 * one document point on this screen: 4/3 px on a wide page, 17/16 px on a phone
 * (so 16 pt body text shows at 17 px). Relative sizes are kept.
 */
import type { CSSProperties } from 'react';
import { HIGHLIGHT_HEX, type HighlightColor, type MarkStyle } from '@/core/marks';
import type { ParagraphProps, RunFormat, RunView } from '@/docx/types';

/** Used when neither the run nor the styles give a size (WPS "five" size). */
export const DEFAULT_SIZE_PT = 10.5;

/** A length in document points. */
export function docPt(points: number): string {
  return `calc(${points} * var(--doc-scale))`;
}

/** `"<docFont>", Times, serif` (phase 6.1). */
export function fontStack(family: string | undefined): string {
  const name = family?.replace(/["\\]/g, '').trim();
  return name ? `"${name}", Times, serif` : 'var(--font-doc)';
}

/** Word highlight colour names (ECMA-376 ST_HighlightColor). */
export const HIGHLIGHT_COLORS = HIGHLIGHT_HEX;

/** The CSS colour of a highlight name; an unknown name shows as Dark Yellow. */
export function highlightCss(color: HighlightColor): string {
  return HIGHLIGHT_COLORS[color] ?? HIGHLIGHT_COLORS.darkYellow!;
}

/** Relative luminance (WCAG) of `#rrggbb`. */
function luminance(hex: string): number {
  const channel = (i: number) => {
    const value = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5);
}

/**
 * Text on a highlight: black or white, whichever reads better, like Word's
 * "automatic" colour. Black on Dark Yellow (D-08) and on Red; white on Black or
 * Dark Blue.
 */
export function textOnHighlight(color: HighlightColor): string {
  const l = luminance(highlightCss(color));
  return (l + 0.05) / 0.05 >= 1.05 / (l + 0.05) ? '#000000' : '#ffffff';
}

/** The document page of the dark theme (`--color-page` in globals.css). */
export const DARK_PAGE = '#121212';
/** WCAG minimum contrast of body text. */
const MIN_CONTRAST = 4.5;
/** Under this spread between its channels, a colour counts as black or grey. */
const GREY_SPREAD = 32;

function contrast(a: string, b: string): number {
  const [first, second] = [luminance(a), luminance(b)];
  return (Math.max(first, second) + 0.05) / (Math.min(first, second) + 0.05);
}

/**
 * The text colour of the file, for text without a highlight (phase 14.2). A
 * colour that reads on the dark page is kept. A darker one gets a second value
 * for the dark theme: black and greys are inverted (black → white), other
 * colours are lightened until they read. `light-dark()` picks by the theme's
 * `color-scheme`, so changing the theme renders nothing again.
 *
 * @param color `#rrggbb`
 */
export function themedTextColor(color: string): string {
  if (contrast(color, DARK_PAGE) >= MIN_CONTRAST) return color;
  let channels = [1, 3, 5].map((i) => Number.parseInt(color.slice(i, i + 2), 16));
  if (Math.max(...channels) - Math.min(...channels) < GREY_SPREAD) {
    channels = channels.map((value) => 255 - value);
  }
  const hex = () => `#${channels.map((value) => value.toString(16).padStart(2, '0')).join('')}`;
  while (contrast(hex(), DARK_PAGE) < MIN_CONTRAST) {
    channels = channels.map((value) => Math.ceil(value + (255 - value) * 0.1));
  }
  return `light-dark(${color}, ${hex()})`;
}

/** Background and text colour of a `<mark>`. */
export function markColors(color: HighlightColor): CSSProperties {
  return { backgroundColor: highlightCss(color), color: textOnHighlight(color) };
}

/**
 * The style of a piece of text: the run's own formatting (styles only, see
 * `RunView`) plus the bold, italic and underline of its mark.
 * Inside a coloured mark, the text colour and any other highlight colour are
 * left out: the `<mark>` gives them (D-08), and an inline style would win.
 * Outside a mark, text on a highlight keeps the same colours in both themes;
 * other text follows the theme (phase 14.2).
 */
export function runStyle(
  run: RunView | undefined,
  inMark: boolean,
  mark?: MarkStyle,
): CSSProperties {
  const style: CSSProperties = {
    fontFamily: fontStack(run?.fontFamily),
    fontSize: docPt(run?.sizePt ?? DEFAULT_SIZE_PT),
  };
  if (run?.bold || mark?.bold) style.fontWeight = 700;
  if (run?.italic || mark?.italic) style.fontStyle = 'italic';
  if (run?.underline || mark?.underline) style.textDecorationLine = 'underline';
  if (!inMark) {
    const highlight = run?.highlight && HIGHLIGHT_COLORS[run.highlight];
    if (highlight) {
      style.backgroundColor = highlight;
      style.color = run.color ?? textOnHighlight(run.highlight!);
    } else if (run?.color) {
      style.color = themedTextColor(run.color);
    }
  }
  return style;
}

/**
 * Font family and size for a box that wraps several runs (a `<mark>`, or a word
 * cut in two): its background and tap area follow its own font, so it takes the
 * largest size inside it.
 */
export function boxStyle(runs: readonly (RunView | undefined)[]): CSSProperties {
  return {
    fontFamily: fontStack(runs[0]?.fontFamily),
    fontSize: docPt(Math.max(...runs.map((run) => run?.sizePt ?? DEFAULT_SIZE_PT))),
  };
}

/** Alignment, indentation and the base font of a paragraph. */
export function paragraphStyle(props: ParagraphProps, base: RunFormat): CSSProperties {
  const style: CSSProperties = {
    fontFamily: fontStack(base.fontFamily),
    fontSize: docPt(base.sizePt ?? DEFAULT_SIZE_PT),
  };
  if (props.alignment) style.textAlign = props.alignment;
  const { leftPt, rightPt, firstLinePt, hangingPt } = props.indent ?? {};
  if (leftPt !== undefined) style.marginLeft = docPt(leftPt);
  if (rightPt !== undefined) style.marginRight = docPt(rightPt);
  if (hangingPt !== undefined) style.textIndent = docPt(-hangingPt);
  else if (firstLinePt !== undefined) style.textIndent = docPt(firstLinePt);
  return style;
}

/** The list marker fills the hanging indent, so the text starts at the left indent. */
export function markerStyle(props: ParagraphProps, base: RunFormat): CSSProperties {
  const style: CSSProperties = runStyle({ start: 0, end: 0, ...base }, true);
  const hanging = props.indent?.hangingPt;
  if (hanging) style.minWidth = docPt(hanging);
  return style;
}
