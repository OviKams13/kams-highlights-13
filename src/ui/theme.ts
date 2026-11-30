/**
 * Light or dark theme (phase 14.1). The theme in use is `data-theme` on <html>;
 * the colours follow from it (src/app/globals.css). The choice is remembered in
 * localStorage: it can be read before the first paint (index.html), which the
 * asynchronous IndexedDB cannot. Without a choice, the app is light.
 */
export type Theme = 'light' | 'dark';

/** Also written in the script of index.html. */
export const THEME_KEY = 'kh13-theme';

/** Colour of the browser or system bar in each theme. */
export const THEME_COLORS: Record<Theme, string> = { light: '#f3f3f1', dark: '#1c1c1c' };

const listeners = new Set<() => void>();

/** The remembered theme; light when there is none or storage is refused. */
export function storedTheme(): Theme {
  try {
    return localStorage.getItem(THEME_KEY) === 'dark' ? 'dark' : 'light';
  } catch {
    return 'light';
  }
}

/** The theme on screen. */
export function currentTheme(): Theme {
  return document.documentElement.dataset.theme === 'dark' ? 'dark' : 'light';
}

/** Shows a theme, without remembering it. */
export function applyTheme(theme: Theme): void {
  document.documentElement.dataset.theme = theme;
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', THEME_COLORS[theme]);
  listeners.forEach((listener) => listener());
}

/** The user's choice: shown at once, and remembered if the browser allows it. */
export function chooseTheme(theme: Theme): void {
  applyTheme(theme);
  try {
    localStorage.setItem(THEME_KEY, theme);
  } catch (error) {
    console.warn('The theme cannot be remembered on this device', error);
  }
}

export function subscribeTheme(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}
