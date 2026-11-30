/**
 * The pen (phase 11.4): a highlight colour (Dark Yellow or Red) and the Bold,
 * Underline and Italic toggles. A tap on a word gives it this combination.
 *
 * The colours work like the toggles: tapping the chosen colour again leaves the
 * pen without colour (bold, underline or italic only). Dark Yellow alone is the
 * V1 pen.
 */
import { type HighlightColor, type MarkStyle, PEN_COLORS } from '@/core/marks';
import { highlightCss } from './docStyles';

const COLOR_NAMES: Readonly<Record<string, string>> = {
  darkYellow: 'Dark Yellow',
  red: 'Red',
};

const TOGGLES = [
  { key: 'bold', label: 'Bold', letter: 'B', className: 'font-bold' },
  { key: 'underline', label: 'Underline', letter: 'U', className: 'underline' },
  { key: 'italic', label: 'Italic', letter: 'I', className: 'italic font-serif' },
] as const;

const BUTTON =
  'inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center rounded-card text-base transition-colors';

type PenControlsProps = {
  pen: MarkStyle;
  onChange: (pen: MarkStyle) => void;
};

function colorName(color: HighlightColor): string {
  return COLOR_NAMES[color] ?? color;
}

export function PenControls({ pen, onChange }: PenControlsProps) {
  return (
    <div
      role="group"
      aria-label="Pen"
      className="flex w-full items-center justify-center gap-1 border-b border-line py-1 md:mr-2 md:w-auto md:border-0 md:py-0"
    >
      {PEN_COLORS.map((color) => {
        const on = pen.highlightColor === color;
        return (
          <button
            key={color}
            type="button"
            className={`${BUTTON} ${on ? 'bg-bg' : 'hover:bg-bg'}`}
            aria-pressed={on}
            aria-label={`${colorName(color)} highlight`}
            title={`${colorName(color)} highlight`}
            onClick={() => onChange({ ...pen, highlightColor: on ? null : color })}
          >
            <span
              aria-hidden="true"
              className={`block size-6 rounded-full border ${on ? 'border-text ring-2 ring-text ring-offset-2 ring-offset-bg' : 'border-line'}`}
              style={{ backgroundColor: highlightCss(color) }}
            />
          </button>
        );
      })}
      <span aria-hidden="true" className="mx-1 h-6 w-px bg-line" />
      {TOGGLES.map(({ key, label, letter, className }) => {
        const on = pen[key];
        return (
          <button
            key={key}
            type="button"
            className={`${BUTTON} ${className} ${on ? 'bg-text text-surface' : 'text-text hover:bg-bg'}`}
            aria-pressed={on}
            aria-label={label}
            title={label}
            onClick={() => onChange({ ...pen, [key]: !on })}
          >
            {letter}
          </button>
        );
      })}
    </div>
  );
}
