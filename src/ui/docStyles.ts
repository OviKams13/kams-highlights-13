/**
 * Document formatting → CSS (feasibility report §5.2, a.ui-spec.md §4).
 *
 * Every document length goes through `--doc-scale` (globals.css), the length of
 * one document point on this screen: 4/3 px on a wide page, 17/16 px on a phone
 * (so 16 pt body text shows at 17 px). Relative sizes are kept.
 */
import type { CSSProperties } from 'react';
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
const HIGHLIGHT_COLORS: Record<string, string> = {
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
};

/**
 * The style of a piece of text. Inside a mark, the text colour and any other
 * highlight colour are left out: the mark shows black on Dark Yellow (D-08),
 * and an inline style would win over the `.hl-mark` rule.
 */
export function runStyle(run: RunView | undefined, inMark: boolean): CSSProperties {
  const style: CSSProperties = {
    fontFamily: fontStack(run?.fontFamily),
    fontSize: docPt(run?.sizePt ?? DEFAULT_SIZE_PT),
  };
  if (run?.bold) style.fontWeight = 700;
  if (run?.italic) style.fontStyle = 'italic';
  if (run?.underline) style.textDecorationLine = 'underline';
  if (!inMark) {
    if (run?.color) style.color = run.color;
    const highlight = run?.originalHighlight && HIGHLIGHT_COLORS[run.originalHighlight];
    if (highlight) style.backgroundColor = highlight;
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
