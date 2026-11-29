/**
 * Registers the service worker (phase 9.1) and offers its new versions. The page
 * reloads only after "Update" (in this tab or another one), once the highlights
 * that wait are written.
 */
import { useRegisterSW } from 'virtual:pwa-register/react';
import { UpdateNotice } from '@/ui/UpdateNotice';

type UpdatePromptProps = {
  /** Must be stable: it is read when the service worker is registered. */
  beforeReload: () => Promise<void>;
};

export function UpdatePrompt({ beforeReload }: UpdatePromptProps) {
  const {
    needRefresh: [needRefresh, setNeedRefresh],
    updateServiceWorker,
  } = useRegisterSW({
    onNeedReload: () => void beforeReload().finally(() => window.location.reload()),
    onRegisterError: (error: unknown) => console.warn(error),
  });

  if (!needRefresh) return null;
  return (
    <UpdateNotice
      onUpdate={() => void updateServiceWorker()}
      onLater={() => setNeedRefresh(false)}
    />
  );
}
