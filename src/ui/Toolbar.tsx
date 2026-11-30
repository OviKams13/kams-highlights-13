/**
 * Editor toolbar (phase 6.4, a.ui-spec.md §3). One set of buttons, placed by CSS:
 * - PC (≥ 768px): everything in the sticky top bar;
 * - phone: back, file name and theme button (phase 14.1) on top; at the bottom (thumb zone), the pen on a
 *   first row (phase 11.4), then counter, Undo, ⋯ (Clear all), Copy (icon only,
 *   phase 13.1) and Download.
 */
import { useEffect, useRef, useState } from 'react';
import type { MarkStyle } from '@/core/marks';
import type { SaveState } from '@/storage/autosave';
import { BackIcon, CopyIcon, DownloadIcon, MoreIcon, UndoIcon } from './icons';
import { PenControls } from './PenControls';
import { SaveStatus } from './SaveStatus';
import { ThemeToggle } from './ThemeToggle';

type ToolbarProps = {
  fileName: string;
  wordCount: number;
  pen: MarkStyle;
  onPenChange: (pen: MarkStyle) => void;
  canUndo: boolean;
  canClear: boolean;
  onUndo: () => void;
  onClear: () => void;
  /** Without it (a copy is under way), the Copy button is disabled. */
  onCopy?: () => void;
  /** Without it (a file is being prepared), the Download button is disabled. */
  onDownload?: () => void;
  /** Without it, there is no back button. */
  onBack?: () => void;
  saveState?: SaveState;
};

const BUTTON =
  'inline-flex min-h-11 min-w-11 cursor-pointer items-center justify-center gap-1.5 rounded-card px-3 text-sm font-medium transition-colors disabled:cursor-default disabled:opacity-40';
const PLAIN = `${BUTTON} text-text enabled:hover:bg-bg`;

export function Toolbar({
  fileName,
  wordCount,
  pen,
  onPenChange,
  canUndo,
  canClear,
  onUndo,
  onClear,
  onCopy,
  onDownload,
  onBack,
  saveState,
}: ToolbarProps) {
  const [menuOpen, setMenuOpen] = useState(false);
  const menu = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!menuOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      if (!menu.current?.contains(event.target as Node)) setMenuOpen(false);
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setMenuOpen(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [menuOpen]);

  return (
    <header className="sticky top-0 z-10 flex min-h-14 items-center gap-2 border-b border-line bg-surface px-2 pt-[env(safe-area-inset-top)] md:px-4">
      {onBack && (
        <button type="button" className={PLAIN} onClick={onBack} aria-label="Back" title="Back">
          <BackIcon />
        </button>
      )}
      <div className="flex min-w-0 flex-1 items-center justify-between gap-2 pr-2 md:flex-col md:items-start md:justify-center md:gap-0">
        <h1 className="max-w-full min-w-0 truncate text-base font-semibold" title={fileName}>
          {fileName}
        </h1>
        {saveState && <SaveStatus state={saveState} />}
      </div>

      <div
        role="toolbar"
        aria-label="Highlighting"
        className="fixed inset-x-0 bottom-0 flex min-h-14 flex-wrap items-center gap-1 border-t border-line bg-surface px-3 pb-[max(0.25rem,env(safe-area-inset-bottom))] max-[22rem]:gap-0 max-[22rem]:px-1 md:static md:flex-nowrap md:gap-2 md:border-0 md:p-0"
      >
        <PenControls pen={pen} onChange={onPenChange} />
        <span className="mr-auto text-sm whitespace-nowrap text-muted md:mr-2" aria-live="polite">
          {wordCount} {wordCount === 1 ? 'word' : 'words'}
        </span>
        <button
          type="button"
          className={PLAIN}
          onClick={onUndo}
          disabled={!canUndo}
          title="Undo (Ctrl+Z)"
        >
          <UndoIcon />
          <span className="sr-only md:not-sr-only">Undo</span>
        </button>
        <div ref={menu} className="relative">
          <button
            type="button"
            className={`${PLAIN} md:hidden`}
            onClick={() => setMenuOpen((open) => !open)}
            aria-expanded={menuOpen}
            aria-label="More actions"
          >
            <MoreIcon />
          </button>
          <div
            className={`${menuOpen ? 'block' : 'hidden'} absolute right-0 bottom-full mb-2 rounded-card border border-line bg-surface p-1 shadow-lg md:static md:m-0 md:block md:border-0 md:p-0 md:shadow-none`}
          >
            <button
              type="button"
              className={`${BUTTON} whitespace-nowrap text-danger enabled:hover:bg-bg`}
              onClick={() => {
                setMenuOpen(false);
                onClear();
              }}
              disabled={!canClear}
            >
              Clear all
            </button>
          </div>
        </div>
        <button
          type="button"
          className={`${PLAIN} border border-line`}
          onClick={onCopy}
          disabled={!onCopy}
          title="Copy the whole document"
        >
          <CopyIcon />
          <span className="sr-only md:not-sr-only">Copy</span>
        </button>
        <button
          type="button"
          className={`${BUTTON} bg-accent text-on-accent enabled:hover:bg-accent-hover`}
          onClick={onDownload}
          disabled={!onDownload}
        >
          <DownloadIcon />
          Download
        </button>
      </div>
      {/* After the actions on PC. On a phone those are at the bottom: this stays on top. */}
      <ThemeToggle />
    </header>
  );
}
