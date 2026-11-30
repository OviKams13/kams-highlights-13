/**
 * One paragraph with its marks: the port of `DefinitionText`
 * (a.handoff-highlight.md §1.1), with no pencil toggle (D-12).
 *
 * A tap on a word gives it the pen (colour, bold, underline, italic), or takes
 * the pen away when the word already has all of it (phase 11.4). A tap on the
 * gap between two words that both have the pen joins them (a second tap splits
 * them again). Words are never joined by themselves, and taking the pen off a
 * word also takes it off the gaps beside it (D-04). A gap with a tab or a line
 * break can never be joined (D-05).
 *
 * `React.memo`: a tap re-renders only its own paragraph (phase 6.5). Changing
 * the pen re-renders them all, since it changes which gaps can be tapped.
 */
import {
  Fragment,
  type KeyboardEvent,
  memo,
  type ReactNode,
  useLayoutEffect,
  useMemo,
  useRef,
} from 'react';
import {
  allowedOutside,
  canStyleSpace,
  includesStyle,
  isEmptyStyle,
  type MarkStyle,
  outsideStyle,
  type StyledUnits,
} from '@/core/marks';
import { joinableFromGaps } from '@/core/units';
import type { ParagraphModel, RunFormat, RunView } from '@/docx/types';
import {
  boxStyle,
  markColors,
  markerStyle,
  paragraphStyle,
  runStyle,
  themedTextColor,
} from './docStyles';
import type { ToggleTarget } from './marksState';
import { groupByMark, type Segment, segmentParagraph } from './segments';

type HighlightParagraphProps = {
  paragraph: ParagraphModel;
  /** Marks of this paragraph (unit → style), normalized. */
  units: StyledUnits;
  /** The current pen: decides which gaps can be tapped. */
  pen: MarkStyle;
  /** Formatting of the paragraph itself (empty paragraphs, list marker). */
  base: RunFormat;
  onToggle: (paragraph: ToggleTarget, unit: number) => void;
};

function tagOf(level: number | undefined) {
  if (level === undefined) return 'p' as const;
  return level <= 6 ? (`h${level as 1 | 2 | 3 | 4 | 5 | 6}` as const) : ('div' as const);
}

export const HighlightParagraph = memo(function HighlightParagraph({
  paragraph,
  units,
  pen,
  base,
  onToggle,
}: HighlightParagraphProps) {
  const segments = useMemo(() => segmentParagraph(paragraph), [paragraph]);
  const joinable = useMemo(() => joinableFromGaps(paragraph.gaps), [paragraph]);

  // A unit that moves into or out of a <mark> is a new DOM node: give the
  // keyboard focus back to it.
  const element = useRef<HTMLElement>(null);
  const refocus = useRef<number | null>(null);
  useLayoutEffect(() => {
    if (refocus.current === null) return;
    element.current
      ?.querySelector<HTMLElement>(`[data-unit="${refocus.current}"]`)
      ?.focus({ preventScroll: true });
    refocus.current = null;
  }, [units]);

  function onKey(event: KeyboardEvent, unit: number) {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    event.preventDefault();
    refocus.current = unit;
    onToggle(paragraph, unit);
  }

  function wordText(unit: number): string {
    const word = paragraph.words[unit / 2];
    return word ? paragraph.text.slice(word.start, word.end) : '';
  }

  /** What the text outside the words may keep from the file (`allowedOutside`). */
  function allowedFor(segment: Segment): MarkStyle {
    const count = paragraph.words.length;
    const { unit } = segment;
    if (unit !== null) return allowedOutside(units, count, (unit - 1) / 2, (unit + 1) / 2);
    if (count === 0) return allowedOutside(units, 0, null, null);
    return segment.end <= paragraph.words[0]!.start
      ? allowedOutside(units, count, null, 0)
      : allowedOutside(units, count, count - 1, null);
  }

  function renderSegment(segment: Segment, inMark: boolean): ReactNode {
    const { unit, pieces } = segment;
    const mark = unit === null ? undefined : units.get(unit);
    // The same rule as the export (src/core/marks.ts): a word shows exactly its
    // mark; the text outside the words keeps part of its own formatting.
    const isWord = unit !== null && unit % 2 === 0;
    const allowed = isWord ? undefined : allowedFor(segment);
    const styleOf = (run: RunView | undefined) =>
      allowed ? outsideStyle(mark, run?.mark, allowed) : mark;
    const single = pieces.length === 1 ? pieces[0] : undefined;
    const content = single
      ? single.text
      : pieces.map((piece) => (
          <span key={piece.start} style={runStyle(piece.run, inMark, styleOf(piece.run))}>
            {piece.text}
          </span>
        ));
    const style = single
      ? runStyle(single.run, inMark, styleOf(single.run))
      : boxStyle(pieces.map((piece) => piece.run));

    if (unit === null) {
      return <span style={style}>{content}</span>;
    }

    if (unit % 2 === 0) {
      return (
        <span
          role="button"
          tabIndex={0}
          aria-pressed={mark !== undefined}
          data-unit={unit}
          onClick={() => onToggle(paragraph, unit)}
          onKeyDown={(event) => onKey(event, unit)}
          className="hl-word"
          style={style}
        >
          {content}
        </span>
      );
    }

    const tappable = canStyleSpace(units, unit, pen, joinable);
    // A tappable gap is "pressed" when it already has the pen: the next tap splits.
    const on =
      mark !== undefined && (!tappable || (!isEmptyStyle(pen) && includesStyle(mark, pen)));
    // The tint of a tappable gap must show, even over another highlight colour.
    // Without that highlight, the text is on the page: it follows the theme.
    if (tappable && style.backgroundColor) {
      delete style.backgroundColor;
      const color = single?.run?.color;
      style.color = color && themedTextColor(color);
    }
    return (
      <span
        role="button"
        tabIndex={tappable ? 0 : -1}
        aria-pressed={on}
        aria-disabled={!tappable}
        aria-label={`Space between “${wordText(unit - 1)}” and “${wordText(unit + 1)}”`}
        data-unit={unit}
        data-tappable={tappable ? '' : undefined}
        onClick={() => {
          if (tappable) onToggle(paragraph, unit);
        }}
        onKeyDown={(event) => {
          if (tappable) onKey(event, unit);
        }}
        className="hl-gap"
        style={style}
      >
        {content}
      </span>
    );
  }

  const { props } = paragraph;
  const Tag = tagOf(props.headingLevel);

  return (
    <Tag
      ref={(node: HTMLElement | null) => {
        element.current = node;
      }}
      className="doc-paragraph"
      data-paragraph={paragraph.index}
      style={paragraphStyle(props, base)}
      {...(Tag === 'div' ? { role: 'heading', 'aria-level': props.headingLevel } : {})}
    >
      {props.list && (
        <span className="doc-marker" style={markerStyle(props, base)}>
          {props.list.text}
        </span>
      )}
      {groupByMark(segments, units).map(({ color, segments: group }) =>
        color ? (
          <mark
            key={`m${group[0]!.start}`}
            className="hl-mark"
            data-color={color}
            style={{
              ...boxStyle(group.flatMap((segment) => segment.pieces.map((piece) => piece.run))),
              ...markColors(color),
            }}
          >
            {group.map((segment) => (
              <Fragment key={segment.start}>{renderSegment(segment, true)}</Fragment>
            ))}
          </mark>
        ) : (
          <Fragment key={group[0]!.start}>{renderSegment(group[0]!, false)}</Fragment>
        ),
      )}
      {segments.length === 0 && <br />}
    </Tag>
  );
});
