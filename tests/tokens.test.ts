import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const css = readFileSync(join(root, 'src', 'app', 'globals.css'), 'utf8');
const html = readFileSync(join(root, 'index.html'), 'utf8');
/** The body of the dark theme rule. */
const dark = /:root\[data-theme='dark'\] \{([^}]*)\}/.exec(css)?.[1] ?? '';

/** Values from a.ui-spec.md §1 and phase 2.4. */
const TOKENS: Record<string, string> = {
  '--color-bg': '#f3f3f1',
  '--color-surface': '#ffffff',
  '--color-page': '#ffffff',
  '--color-page-text': '#111111',
  '--color-line': '#e2e2dd',
  '--color-text': '#1b1b1b',
  '--color-muted': '#6b6b66',
  '--color-accent': '#808000',
  '--color-accent-hover': '#6b6b00',
  '--color-on-accent': '#ffffff',
  '--color-marker': '#808000',
  '--color-marker-text': '#000000',
  '--color-gap-tint': 'rgb(128 128 0 / 0.33)',
  '--color-danger': '#b3261e',
  '--color-saved': '#3f8f3f',
  '--radius-card': '10px',
  '--radius-mark': '4px',
};

describe('design tokens (globals.css)', () => {
  it.each(Object.entries(TOKENS))('%s is %s', (name, value) => {
    expect(css).toContain(`${name}: ${value};`);
  });

  it('gives the dark theme a near-black page with white text (14.2)', () => {
    expect(dark).toContain('color-scheme: dark;');
    expect(dark).toContain('--color-page: #121212;');
    expect(dark).toContain('--color-page-text: #ffffff;');
  });

  it.each(['bg', 'surface', 'line', 'text', 'muted', 'danger'])(
    'changes --color-%s in the dark theme (14.3)',
    (name) => {
      expect(dark).toContain(`--color-${name}: #`);
    },
  );

  it.each(['marker', 'marker-text', 'gap-tint'])(
    'keeps --color-%s the same in the dark theme (14.2)',
    (name) => {
      expect(dark).not.toContain(`--color-${name}:`);
    },
  );

  it('applies the saved theme before the first paint (14.1)', () => {
    expect(html).toContain("localStorage.getItem('kh13-theme')");
    expect(html).toContain(".content = '#1c1c1c'");
  });

  it('sets touch-action: manipulation on the app root', () => {
    expect(css).toMatch(/#root\s*\{[^}]*touch-action:\s*manipulation;/);
  });
});
