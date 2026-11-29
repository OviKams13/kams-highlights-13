/** Phase 8.5: shown when the highlights cannot be stored on the device. */
export function StorageBanner() {
  return (
    <p
      role="status"
      className="border-b border-line bg-surface px-4 py-2 text-center text-sm text-danger"
    >
      <strong>Not saved on this device.</strong> Your highlights are kept only while this page is
      open: download the file to keep them.
    </p>
  );
}
