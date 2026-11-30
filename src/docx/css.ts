/**
 * The little CSS that clipboard HTML needs (phase 12.2): declarations of a
 * `style` attribute or of the <style> block that Word and WPS put in the
 * clipboard, and CSS colours → Word highlight colour names.
 */
import { HIGHLIGHT_HEX, type HighlightColor } from '@/core/marks';

/** Property (lowercase) → value, without `!important`. */
export type Declarations = ReadonlyMap<string, string>;

export function parseDeclarations(text: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const part of text.split(';')) {
    const colon = part.indexOf(':');
    if (colon < 0) continue;
    const property = part.slice(0, colon).trim().toLowerCase();
    const value = part
      .slice(colon + 1)
      .replace(/!\s*important\s*$/i, '')
      .trim();
    if (property && value) out.set(property, value);
  }
  return out;
}

/** A rule with a simple selector: `p`, `.name` or `p.name`. */
export type StyleRule = { tag?: string; className?: string; declarations: Declarations };

const SIMPLE_SELECTOR = /^([a-z][a-z0-9]*)?(?:\.([-_a-z0-9]+))?$/i;

/** The simple rules of a style sheet; at-rules and complex selectors are ignored. */
export function parseStyleSheet(text: string): StyleRule[] {
  const rules: StyleRule[] = [];
  const clean = text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/<!--|-->/g, '');
  for (const [, selectors = '', body = ''] of clean.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
    const declarations = parseDeclarations(body);
    if (declarations.size === 0) continue;
    for (const selector of selectors.split(',')) {
      const match = SIMPLE_SELECTOR.exec(selector.trim());
      if (!match || (!match[1] && !match[2])) continue;
      rules.push({ tag: match[1]?.toLowerCase(), className: match[2], declarations });
    }
  }
  return rules;
}

/**
 * The declarations that apply to `element`: the rules (tag, then class, then tag
 * and class) and then its `style` attribute.
 */
export function elementDeclarations(element: Element, rules: readonly StyleRule[]): Declarations {
  const tag = element.localName.toLowerCase();
  const weight = (rule: StyleRule) => (rule.tag ? 1 : 0) + (rule.className ? 2 : 0);
  const matching = rules
    .filter(
      (rule) =>
        (!rule.tag || rule.tag === tag) &&
        (!rule.className || element.classList.contains(rule.className)),
    )
    .sort((a, b) => weight(a) - weight(b));
  const out = new Map<string, string>();
  for (const { declarations } of matching) {
    for (const [property, value] of declarations) out.set(property, value);
  }
  for (const [property, value] of parseDeclarations(element.getAttribute('style') ?? '')) {
    out.set(property, value);
  }
  return out;
}

export type Rgb = readonly [number, number, number];

/** The colour names that Word, WPS and browsers write. */
const NAMED: Readonly<Record<string, string>> = {
  aqua: '#00ffff',
  black: '#000000',
  blue: '#0000ff',
  cyan: '#00ffff',
  fuchsia: '#ff00ff',
  gray: '#808080',
  green: '#008000',
  grey: '#808080',
  lime: '#00ff00',
  magenta: '#ff00ff',
  maroon: '#800000',
  navy: '#000080',
  olive: '#808000',
  orange: '#ffa500',
  purple: '#800080',
  red: '#ff0000',
  silver: '#c0c0c0',
  teal: '#008080',
  white: '#ffffff',
  yellow: '#ffff00',
};

/**
 * The colour of one CSS value (`#abc`, `#aabbcc`, `rgb()`, `rgba()` or a name),
 * or undefined: also for `transparent`, an almost transparent colour, and the
 * system colours such as `windowtext`.
 */
export function parseColor(value: string): Rgb | undefined {
  const text = value.trim().toLowerCase();
  const hex = NAMED[text] ?? text;
  const short = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(hex);
  if (short) {
    return [short[1]!, short[2]!, short[3]!].map((d) => Number.parseInt(d + d, 16)) as [
      number,
      number,
      number,
    ];
  }
  const long = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/.exec(hex);
  if (long) {
    return [long[1]!, long[2]!, long[3]!].map((d) => Number.parseInt(d, 16)) as [
      number,
      number,
      number,
    ];
  }
  const rgb = /^rgba?\(([^)]*)\)$/.exec(text);
  if (rgb) {
    const parts = rgb[1]!.split(/[\s,/]+/).filter(Boolean);
    const [r, g, b] = parts.slice(0, 3).map(Number);
    const alpha = parts[3];
    const opacity =
      alpha === undefined ? 1 : Number.parseFloat(alpha) / (alpha.endsWith('%') ? 100 : 1);
    if ([r, g, b].some((n) => n === undefined || !Number.isFinite(n)) || opacity < 0.5) {
      return undefined;
    }
    return [r!, g!, b!].map((n) => Math.min(255, Math.max(0, Math.round(n)))) as [
      number,
      number,
      number,
    ];
  }
  return undefined;
}

/** The first colour in a value such as `yellow none repeat scroll 0% 0%`. */
export function firstColor(value: string): Rgb | undefined {
  for (const token of value.match(/rgba?\([^)]*\)|[^\s]+/gi) ?? []) {
    const colour = parseColor(token);
    if (colour) return colour;
  }
  return undefined;
}

/** `RRGGBB`, the form of w:color. */
export function toHex(colour: Rgb): string {
  return colour.map((n) => n.toString(16).padStart(2, '0').toUpperCase()).join('');
}

/** Largest difference per channel for a colour to count as a highlight colour. */
const TOLERANCE = 24;

/** Colours that are common page backgrounds: only the exact value is a highlight. */
const EXACT_ONLY: readonly HighlightColor[] = ['black', 'darkGray', 'lightGray'];

/**
 * The highlight colour that a background colour stands for, or undefined. White
 * is never a highlight, and neither is a colour far from the Word palette (the
 * background of a web page or of a code block).
 */
export function backgroundHighlight(colour: Rgb): HighlightColor | undefined {
  let best: HighlightColor | undefined;
  let bestDistance = TOLERANCE + 1;
  for (const [name, hex] of Object.entries(HIGHLIGHT_HEX)) {
    if (name === 'white') continue;
    const target = parseColor(hex)!;
    const distance = Math.max(...target.map((n, i) => Math.abs(n - colour[i]!)));
    if (EXACT_ONLY.includes(name) && distance > 0) continue;
    if (distance < bestDistance) [best, bestDistance] = [name, distance];
  }
  return best;
}

/** The nearest highlight colour, for a value that says it is a highlight. */
function nearestHighlight(colour: Rgb): HighlightColor | undefined {
  let best: HighlightColor | undefined;
  let bestDistance = Number.POSITIVE_INFINITY;
  for (const [name, hex] of Object.entries(HIGHLIGHT_HEX)) {
    const target = parseColor(hex)!;
    const distance = target.reduce((sum, n, i) => sum + (n - colour[i]!) ** 2, 0);
    if (distance < bestDistance) [best, bestDistance] = [name, distance];
  }
  return best === 'white' ? undefined : best;
}

/**
 * The value of `mso-highlight` (Word, WPS): a CSS colour (`olive` is Dark
 * Yellow, `lime` is bright green) or a Word name (`darkYellow`). `null` when it
 * says there is no highlight.
 */
export function msoHighlight(value: string): HighlightColor | null {
  const text = value.trim().toLowerCase();
  // `green` is the CSS colour (Word's darkGreen), not the Word name.
  if (!NAMED[text]) {
    const name = Object.keys(HIGHLIGHT_HEX).find((key) => key.toLowerCase() === text);
    if (name) return name === 'white' ? null : name;
  }
  const colour = firstColor(text);
  return (colour && nearestHighlight(colour)) || null;
}
