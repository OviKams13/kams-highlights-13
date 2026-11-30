/**
 * Test helpers for the styled marks (phase 11). Not used by the app.
 */
import { DARK_YELLOW, type MarkStyle, markStyle, type StyledRange } from './marks';

/** Dark Yellow alone: the V1 mark. */
export const DY: MarkStyle = markStyle({ highlightColor: DARK_YELLOW });

/** These units, all with `style` (Dark Yellow by default), in unit order. */
export function styled(units: readonly number[], style: MarkStyle = DY): Map<number, MarkStyle> {
  return new Map([...units].sort((a, b) => a - b).map((unit) => [unit, style]));
}

/** The units of some marks, in order (the V1 view). */
export function unitsOf(marks: ReadonlyMap<number, MarkStyle> | undefined): number[] {
  return [...(marks?.keys() ?? [])];
}

/** Plain ranges with one style (Dark Yellow by default). */
export function styledRanges(
  ranges: readonly (readonly [number, number])[],
  style: MarkStyle = DY,
): StyledRange[] {
  return ranges.map(([start, end]) => ({ start, end, style }));
}

/** Marks per paragraph, all Dark Yellow: `docMarks([0, [0, 1, 2]], [3, [4]])`. */
export function docMarks(
  ...entries: (readonly [number, readonly number[]])[]
): Map<number, Map<number, MarkStyle>> {
  return new Map(entries.map(([index, units]) => [index, styled(units)]));
}
