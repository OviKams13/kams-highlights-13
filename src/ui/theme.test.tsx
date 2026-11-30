/** Phase 14: the theme button, its memory, and the colours of the document. */
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { RunView } from '@/docx/types';
import { markColors, runStyle, themedTextColor } from './docStyles';
import { applyTheme, chooseTheme, currentTheme, storedTheme, THEME_KEY } from './theme';
import { ThemeToggle } from './ThemeToggle';

beforeEach(() => {
  localStorage.clear();
  delete document.documentElement.dataset.theme;
});

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
});

describe('theme button (14.1)', () => {
  it('starts light when nothing was chosen', () => {
    expect(storedTheme()).toBe('light');
    render(<ThemeToggle />);
    expect(screen.getByRole('button', { name: 'Switch to dark theme' })).toBeTruthy();
  });

  it('switches both ways and remembers the choice', () => {
    render(<ThemeToggle />);

    fireEvent.click(screen.getByRole('button', { name: 'Switch to dark theme' }));
    expect(document.documentElement.dataset.theme).toBe('dark');
    expect(localStorage.getItem(THEME_KEY)).toBe('dark');

    fireEvent.click(screen.getByRole('button', { name: 'Switch to light theme' }));
    expect(document.documentElement.dataset.theme).toBe('light');
    expect(storedTheme()).toBe('light');
  });

  it('shows the remembered theme on the next visit', () => {
    localStorage.setItem(THEME_KEY, 'dark');
    applyTheme(storedTheme()); // as src/main.tsx does
    render(<ThemeToggle />);
    expect(screen.getByRole('button', { name: 'Switch to light theme' })).toBeTruthy();
  });

  it('colours the browser bar', () => {
    const meta = document.head.appendChild(document.createElement('meta'));
    meta.name = 'theme-color';
    chooseTheme('dark');
    expect(meta.content).toBe('#1c1c1c');
    chooseTheme('light');
    expect(meta.content).toBe('#f3f3f1');
    meta.remove();
  });

  it('still switches when the browser refuses storage', () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {});
    vi.spyOn(Storage.prototype, 'setItem').mockImplementation(() => {
      throw new Error('refused');
    });
    vi.spyOn(Storage.prototype, 'getItem').mockImplementation(() => {
      throw new Error('refused');
    });
    expect(storedTheme()).toBe('light');
    chooseTheme('dark');
    expect(currentTheme()).toBe('dark');
  });
});

describe('document colours (14.2)', () => {
  const run = (format: Partial<RunView>): RunView => ({ start: 0, end: 4, ...format });

  it('leaves unmarked text without a colour to the page', () => {
    expect(runStyle(run({}), false).color).toBeUndefined();
  });

  it.each([
    ['#000000', '#ffffff'],
    ['#111111', '#eeeeee'],
    ['#333333', '#cccccc'],
  ])('inverts %s in the dark theme', (light, dark) => {
    expect(themedTextColor(light)).toBe(`light-dark(${light}, ${dark})`);
  });

  it('lightens a dark colour and keeps its hue', () => {
    const match = /^light-dark\(#0000FF, #(..)(..)(..)\)$/.exec(themedTextColor('#0000FF'));
    const [red, green, blue] = match!.slice(1).map((value) => Number.parseInt(value, 16));
    expect(blue).toBe(255);
    expect(red).toBe(green);
    expect(red).toBeGreaterThan(0);
    expect(red).toBeLessThan(255);
  });

  it.each(['#FF0000', '#FFFF00', '#FFFFFF'])('keeps %s, readable on the dark page', (color) => {
    expect(themedTextColor(color)).toBe(color);
  });

  it('gives a highlight and its text the same colours in both themes', () => {
    expect(markColors('darkYellow')).toEqual({ backgroundColor: '#808000', color: '#000000' });
    expect(markColors('black')).toEqual({ backgroundColor: '#000000', color: '#ffffff' });
  });

  it.each([
    [{ highlight: 'yellow' }, '#000000'],
    [{ highlight: 'black' }, '#ffffff'],
    [{ highlight: 'yellow', color: '#0000FF' }, '#0000FF'],
  ])('does not theme text on a highlight from a style: %o', (format, color) => {
    expect(runStyle(run(format), false).color).toBe(color);
  });
});
