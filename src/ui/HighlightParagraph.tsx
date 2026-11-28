/**
 * One paragraph with its highlights: the port of `DefinitionText`
 * (a.handoff-highlight.md §1.1), with no pencil toggle (D-12).
 *
 * A tap on a word switches it; a tap on the gap between two highlighted words
 * joins them into one mark (a second tap splits them again). Words are never
 * joined by themselves, and un-highlighting a word also removes the gaps beside
 * it (D-04). A gap with a tab or a line break can never be joined (D-05).
 *
 * `React.memo`: a tap re-renders only its own paragraph (phase 6.5).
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
import { canMarkSpace, joinableFromGaps } from '@/core/units';
import type { ParagraphModel, RunFormat } from '@/docx/types';
import { boxStyle, markerStyle, paragraphStyle, runStyle } from './docStyles';
import type { ToggleTarget } from './marksState';
import { groupByMark, type Segment, segmentParagraph } from './segments';

type HighlightParagraphProps = {
  paragraph: ParagraphModel;
  /** Marked units of this paragraph, normalized. */
  units: readonly number[];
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
  base,
  onToggle,
}: HighlightParagraphProps) {
  const segments = useMemo(() => segmentParagraph(paragraph), [paragraph]);
  const joinable = useMemo(() => joinableFromGaps(paragraph.gaps), [paragraph]);
  const marked = new Set(units);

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

  function renderSegment(segment: Segment, inMark: boolean): ReactNode {
    const { unit, pieces } = segment;
    const single = pieces.length === 1 ? pieces[0] : undefined;
    const content = single
      ? single.text
      : pieces.map((piece) => (
          <span key={piece.start} style={runStyle(piece.run, inMark)}>
            {piece.text}
          </span>
        ));
    const style = single
      ? runStyle(single.run, inMark)
      : boxStyle(pieces.map((piece) => piece.run));

    if (unit === null) {
      return <span style={style}>{content}</span>;
    }

    const on = marked.has(unit);

    if (unit % 2 === 0) {
      return (
        <span
          role="button"
          tabIndex={0}
          aria-pressed={on}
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

    const tappable = on || canMarkSpace(marked, unit, joinable);
    // The tint of a tappable gap must show, even over another highlight colour.
    if (tappable) delete style.backgroundColor;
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
      {groupByMark(segments, marked).map(({ marked: inMark, segments: group }) =>
        inMark ? (
          <mark
            key={`m${group[0]!.start}`}
            className="hl-mark"
            style={boxStyle(group.flatMap((segment) => segment.pieces.map((piece) => piece.run)))}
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
