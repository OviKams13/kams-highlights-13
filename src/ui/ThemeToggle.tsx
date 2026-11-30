/** The light / dark button of the Home and editor top bars (phase 14.1). */
import { useSyncExternalStore } from 'react';
import { MoonIcon, SunIcon } from './icons';
import { chooseTheme, currentTheme, subscribeTheme } from './theme';

export function ThemeToggle() {
  const dark = useSyncExternalStore(subscribeTheme, currentTheme) === 'dark';
  const label = dark ? 'Switch to light theme' : 'Switch to dark theme';

  return (
    <button
      type="button"
      className="inline-flex min-h-11 min-w-11 shrink-0 cursor-pointer items-center justify-center rounded-card text-text transition-colors hover:bg-bg"
      onClick={() => chooseTheme(dark ? 'light' : 'dark')}
      aria-label={label}
      title={label}
    >
      {dark ? <SunIcon /> : <MoonIcon />}
    </button>
  );
}
