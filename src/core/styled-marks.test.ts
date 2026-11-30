// Phase 11.6: the V2 marks model (a mark is a style per unit).
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import {
  addStyle,
  allowedOutside,
  canStyleSpace,
  commonStyle,
  countHighlightedWords,
  darkYellowRanges,
  DEFAULT_PEN,
  exportRanges,
  highlightedRanges,
  includesStyle,
  isEmptyStyle,
  type MarkStyle,
  markStyle,
  NO_STYLE,
  normalizeStyled,
  outsideStyle,
  rangesFromStyledUnits,
  rangesFromUnits,
  removeStyle,
  sameStyledUnits,
  styledUnitsFromChars,
  styledUnitsFromRanges,
  tapUnit,
  unitsFromRanges,
} from './marks';
import { DY, styled, styledRanges, unitsOf } from './testing';
import { tokenize } from './tokenize';
import { joinableFromGaps, toggleMark } from './units';

const RED = markStyle({ highlightColor: 'red' });
const BOLD = markStyle({ bold: true });
const DY_BOLD = markStyle({ highlightColor: 'darkYellow', bold: true });
const RED_BOLD = markStyle({ highlightColor: 'red', bold: true });

// "Extremely pleased and excited." → Extremely=0, ␣=1, pleased=2, ␣=3, and=4, ␣=5, excited=6.
const TEXT = 'Extremely pleased and excited.';
const { words, gaps } = tokenize(TEXT);
const WORDS = words.length;

/** Plays taps in order, from no marks. */
function play(
  taps: readonly (readonly [number, MarkStyle])[],
  start: Map<number, MarkStyle> = new Map(),
) {
  return taps.reduce<Map<number, MarkStyle>>(
    (marks, [unit, pen]) => tapUnit(marks, unit, pen, WORDS),
    start,
  );
}

const styleArb = fc.record({
  highlightColor: fc.constantFrom(null, 'darkYellow', 'red', 'yellow', 'black'),
  bold: fc.boolean(),
  underline: fc.boolean(),
  italic: fc.boolean(),
});

describe('style helpers', () => {
  it('builds a full style and knows an empty one', () => {
    expect(markStyle({ bold: true })).toEqual({
      highlightColor: null,
      bold: true,
      underline: false,
      italic: false,
    });
    expect(isEmptyStyle(NO_STYLE)).toBe(true);
    expect(isEmptyStyle(BOLD)).toBe(false);
    expect(DEFAULT_PEN).toEqual(DY);
  });

  it('common, includes, add and remove', () => {
    expect(commonStyle(DY_BOLD, DY)).toEqual(DY);
    expect(commonStyle(DY_BOLD, RED_BOLD)).toEqual(BOLD);
    expect(includesStyle(DY_BOLD, DY)).toBe(true);
    expect(includesStyle(DY, DY_BOLD)).toBe(false);
    expect(includesStyle(RED, NO_STYLE)).toBe(true);
    expect(addStyle(DY_BOLD, RED)).toEqual(RED_BOLD);
    expect(addStyle(BOLD, DY)).toEqual(DY_BOLD);
    expect(removeStyle(DY_BOLD, DY)).toEqual(BOLD);
    expect(removeStyle(DY_BOLD, RED)).toEqual(DY_BOLD);
  });

  it('compares the marks of a paragraph by content', () => {
    expect(sameStyledUnits(styled([0, 2]), styled([0, 2]))).toBe(true);
    expect(sameStyledUnits(styled([0, 2]), styled([0, 2], RED))).toBe(false);
    expect(sameStyledUnits(styled([0]), undefined)).toBe(false);
    expect(sameStyledUnits(new Map(), undefined)).toBe(true);
  });

  it('counts only the words with a highlight colour', () => {
    const marks = new Map([
      [
        0,
        new Map<number, MarkStyle>([
          [0, DY],
          [1, DY],
          [2, BOLD],
          [4, RED],
        ]),
      ],
      [3, styled([0], markStyle({ highlightColor: 'yellow' }))],
    ]);
    expect(countHighlightedWords(marks)).toBe(3);
  });
});

describe('normalizeStyled', () => {
  it('drops empty styles, out-of-range and non-integer units, and sorts', () => {
    const out = normalizeStyled(
      [
        [4, DY],
        [0, NO_STYLE],
        [-2, DY],
        [8, DY],
        [1.5, DY],
        [2, BOLD],
      ],
      WORDS,
    );
    expect([...out]).toEqual([
      [2, BOLD],
      [4, DY],
    ]);
  });

  it('keeps a gap only with what it shares with both its words', () => {
    expect(
      normalizeStyled(
        [
          [2, DY_BOLD],
          [3, DY_BOLD],
          [4, DY],
        ],
        WORDS,
      ),
    ).toEqual(
      new Map([
        [2, DY_BOLD],
        [3, DY],
        [4, DY],
      ]),
    );
    expect(
      normalizeStyled(
        [
          [2, DY],
          [3, DY],
          [4, RED],
        ],
        WORDS,
      ).has(3),
    ).toBe(false);
    expect(
      normalizeStyled(
        [
          [2, DY],
          [3, DY],
        ],
        WORDS,
      ).has(3),
    ).toBe(false);
  });

  it('never keeps a gap that cannot be joined', () => {
    const joinable = (unit: number) => unit !== 3;
    expect(
      normalizeStyled(
        [
          [2, DY],
          [3, DY],
          [4, DY],
        ],
        WORDS,
        joinable,
      ).has(3),
    ).toBe(false);
  });
});

describe('tapUnit (the pen)', () => {
  it('gives a word the pen, and takes it away on a second tap', () => {
    expect(play([[2, RED_BOLD]])).toEqual(new Map([[2, RED_BOLD]]));
    expect(
      play([
        [2, RED_BOLD],
        [2, RED_BOLD],
      ]),
    ).toEqual(new Map());
  });

  it('adds to what a word has, the pen colour replacing the other one', () => {
    expect(play([[2, BOLD]], styled([2]))).toEqual(new Map([[2, DY_BOLD]]));
    expect(play([[2, RED]], styled([2], DY_BOLD))).toEqual(new Map([[2, RED_BOLD]]));
  });

  it('takes away only the properties of the pen', () => {
    expect(play([[2, DY]], styled([2], DY_BOLD))).toEqual(new Map([[2, BOLD]]));
    expect(play([[2, BOLD]], styled([2], DY_BOLD))).toEqual(new Map([[2, DY]]));
  });

  it('does nothing with an empty pen', () => {
    expect(play([[2, NO_STYLE]], styled([2]))).toEqual(styled([2]));
    expect(play([[2, NO_STYLE]])).toEqual(new Map());
  });

  it('never joins two words by itself', () => {
    expect(
      unitsOf(
        play([
          [2, DY],
          [4, DY],
        ]),
      ),
    ).toEqual([2, 4]);
  });

  it('a gap takes the pen only when both its words have all of it', () => {
    const twoDY = styled([2, 4]);
    expect(canStyleSpace(twoDY, 3, DY)).toBe(true);
    expect(canStyleSpace(twoDY, 3, RED)).toBe(false);
    expect(canStyleSpace(twoDY, 3, DY_BOLD)).toBe(false);
    expect(canStyleSpace(twoDY, 3, NO_STYLE)).toBe(false);
    expect(canStyleSpace(twoDY, 2, DY)).toBe(false);
    expect(play([[3, RED]], twoDY)).toEqual(twoDY);
    expect(play([[3, DY]], twoDY)).toEqual(styled([2, 3, 4]));
    expect(
      play(
        [
          [3, DY],
          [3, DY],
        ],
        twoDY,
      ),
    ).toEqual(twoDY);
  });

  it('a gap joined in bold gets the highlight added without losing its bold', () => {
    const start = new Map<number, MarkStyle>([
      [2, DY_BOLD],
      [3, BOLD],
      [4, DY_BOLD],
    ]);
    expect(play([[3, DY]], start).get(3)).toEqual(DY_BOLD);
  });

  it('taking the colour off a word takes it off the gaps beside it', () => {
    const joined = styled([2, 3, 4, 5, 6]);
    expect(play([[4, DY]], joined)).toEqual(styled([2, 6]));
    // A red word splits a Dark Yellow join.
    expect(play([[4, RED]], joined)).toEqual(
      new Map([
        [2, DY],
        [4, RED],
        [6, DY],
      ]),
    );
  });

  it('with the default pen and no B/U/I, it is exactly the V1 toggleMark', () => {
    const joinable = joinableFromGaps(gaps);
    fc.assert(
      fc.property(fc.array(fc.integer({ min: -1, max: 2 * WORDS })), (taps) => {
        let v1: number[] = [];
        let v2 = new Map<number, MarkStyle>();
        for (const unit of taps) {
          v1 = toggleMark(v1, unit, WORDS, joinable);
          v2 = tapUnit(v2, unit, DEFAULT_PEN, WORDS, joinable);
        }
        expect(v2).toEqual(styled(v1));
      }),
    );
  });

  it('always gives normalized marks', () => {
    fc.assert(
      fc.property(
        fc.array(fc.tuple(fc.integer({ min: 0, max: 2 * WORDS - 2 }), styleArb)),
        (taps) => {
          const marks = play(taps);
          expect(normalizeStyled(marks, WORDS)).toEqual(marks);
        },
      ),
    );
  });
});

describe('characters → marks (import)', () => {
  it('a word takes a property when one of its characters has it', () => {
    const at = (offset: number) => (offset === 10 ? BOLD : offset === 12 ? DY : undefined);
    expect(styledUnitsFromChars(at, words, gaps)).toEqual(new Map([[2, DY_BOLD]]));
  });

  it('a word takes the colour that covers most of its characters', () => {
    const at = (offset: number) => (offset < 3 ? RED : DY);
    expect(styledUnitsFromChars(at, words, gaps).get(0)).toEqual(DY);
    const tie = (offset: number) => (offset < 1 ? RED : offset < 2 ? DY : undefined);
    expect(styledUnitsFromChars(tie, words, gaps).get(0)).toEqual(RED);
  });

  it('with Dark Yellow only, it is exactly the V1 unitsFromRanges', () => {
    fc.assert(
      fc.property(
        fc.array(fc.tuple(fc.integer({ min: 0, max: 32 }), fc.integer({ min: 0, max: 32 }))),
        (raw) => {
          const plain = raw.map(([a, b]): [number, number] => [Math.min(a, b), Math.max(a, b)]);
          expect(styledUnitsFromRanges(darkYellowRanges(plain), words, gaps)).toEqual(
            styled(unitsFromRanges(plain, words, gaps)),
          );
        },
      ),
    );
  });
});

describe('marks ↔ styled ranges', () => {
  it('gives one range per unit, merging neighbours of the same style', () => {
    const marks = new Map<number, MarkStyle>([
      [2, DY],
      [3, DY],
      [4, DY],
      [6, RED],
    ]);
    expect(rangesFromStyledUnits(marks, words, gaps)).toEqual([
      { start: 10, end: 21, style: DY },
      { start: 22, end: 29, style: RED },
    ]);
  });

  it('with Dark Yellow only, the ranges are the V1 ranges', () => {
    expect(rangesFromStyledUnits(styled([2, 3, 4]), words, gaps)).toEqual(
      styledRanges(rangesFromUnits([2, 3, 4], words, gaps)),
    );
  });

  it('styledUnitsFromRanges(rangesFromStyledUnits(m)) = normalizeStyled(m)', () => {
    const joinable = joinableFromGaps(gaps);
    fc.assert(
      fc.property(
        fc.array(fc.tuple(fc.integer({ min: 0, max: 2 * WORDS - 2 }), styleArb)),
        (entries) => {
          const ranges = rangesFromStyledUnits(new Map(entries), words, gaps);
          expect(styledUnitsFromRanges(ranges, words, gaps)).toEqual(
            normalizeStyled(new Map(entries), WORDS, joinable),
          );
        },
      ),
    );
  });

  it('V1 rows: plain ranges are Dark Yellow; highlightedRanges keeps the coloured ones', () => {
    expect(darkYellowRanges([[3, 5]])).toEqual(styledRanges([[3, 5]]));
    expect(
      highlightedRanges([
        { start: 0, end: 3, style: BOLD },
        { start: 3, end: 5, style: RED },
        { start: 5, end: 9, style: DY },
      ]),
    ).toEqual([[3, 9]]);
  });
});

describe('export: the characters outside the words (phase 11.2)', () => {
  // "Name: John." → Name [0,4) gap ": " [4,6) John [6,10) "." [10,11)
  const label = tokenize('Name: John.');
  const allBold = () => BOLD;

  it('outsideStyle: colour from the joined gap only, own B/U/I when allowed', () => {
    const own = markStyle({ highlightColor: 'yellow', bold: true, underline: true });
    expect(outsideStyle(undefined, own, BOLD)).toEqual(BOLD);
    expect(outsideStyle(DY, own, NO_STYLE)).toEqual(DY);
    expect(outsideStyle(DY, undefined, BOLD)).toEqual(DY);
  });

  it('allowedOutside: what the words beside it have; everything without words', () => {
    const marks = new Map([
      [0, BOLD],
      [2, markStyle({ italic: true })],
    ]);
    expect(allowedOutside(marks, 2, 0, 1)).toEqual(markStyle({ bold: true, italic: true }));
    expect(allowedOutside(marks, 2, null, 0)).toEqual(BOLD);
    expect(allowedOutside(marks, 2, 1, null)).toEqual(markStyle({ italic: true }));
    expect(allowedOutside(new Map(), 0, null, null)).toEqual(
      markStyle({ bold: true, underline: true, italic: true }),
    );
  });

  it('a bold "Name:" keeps its bold colon; a bold final dot follows the last word', () => {
    const marks = new Map([[0, BOLD]]);
    expect(exportRanges(11, marks, label.words, label.gaps, allBold)).toEqual([
      { start: 0, end: 6, style: BOLD },
    ]);
    const both = new Map([
      [0, BOLD],
      [1, BOLD],
      [2, BOLD],
    ]);
    expect(exportRanges(11, both, label.words, label.gaps, allBold)).toEqual([
      { start: 0, end: 11, style: BOLD },
    ]);
  });

  it('a highlight outside the words and joined gaps is not kept (V1 rule)', () => {
    const all = () => DY;
    expect(exportRanges(11, styled([0, 2]), label.words, label.gaps, all)).toEqual([
      { start: 0, end: 4, style: DY },
      { start: 6, end: 10, style: DY },
    ]);
  });

  it('a space loses its underline when neither word keeps one', () => {
    const under = () => markStyle({ underline: true });
    expect(exportRanges(11, new Map(), label.words, label.gaps, under)).toEqual([]);
  });

  it('a paragraph without words keeps its own bold, underline and italic, not its colour', () => {
    const own = () => markStyle({ highlightColor: 'darkYellow', bold: true });
    expect(exportRanges(3, new Map(), [], [], own)).toEqual([{ start: 0, end: 3, style: BOLD }]);
  });

  it('marks the words exactly, whatever the file had', () => {
    // "Name" lost its bold and "John" is red only: no bold is left anywhere.
    const marks = new Map([[2, RED]]);
    expect(exportRanges(11, marks, label.words, label.gaps, allBold)).toEqual([
      { start: 6, end: 10, style: RED },
    ]);
  });
});
