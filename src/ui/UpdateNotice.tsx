/** Phase 9.1: a new version of the app is ready; the user chooses when. */
type UpdateNoticeProps = {
  onUpdate: () => void;
  onLater: () => void;
};

export function UpdateNotice({ onUpdate, onLater }: UpdateNoticeProps) {
  return (
    // Above the phone's bottom bar, and under the download message.
    <div className="pointer-events-none fixed inset-x-0 bottom-[calc(4.5rem+env(safe-area-inset-bottom))] z-10 flex justify-center px-4 md:bottom-6">
      <div
        role="status"
        className="pointer-events-auto flex max-w-md flex-wrap items-center justify-end gap-2 rounded-card border border-line bg-surface p-3 shadow-lg"
      >
        <p className="grow text-sm">A new version is available.</p>
        <button
          type="button"
          onClick={onLater}
          className="min-h-11 cursor-pointer rounded-card px-4 text-sm font-medium text-muted"
        >
          Later
        </button>
        <button
          type="button"
          onClick={onUpdate}
          className="min-h-11 cursor-pointer rounded-card bg-accent px-4 text-sm font-medium text-on-accent transition-colors hover:bg-accent-hover"
        >
          Update
        </button>
      </div>
    </div>
  );
}
