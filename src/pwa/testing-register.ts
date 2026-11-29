/**
 * Stands for `virtual:pwa-register/react` in tests (see vite.config.ts): there
 * is no service worker, so there is never a new version. A test that needs one
 * mocks the module.
 */
import { useState } from 'react';

export function useRegisterSW() {
  return {
    needRefresh: useState(false),
    offlineReady: useState(false),
    updateServiceWorker: async () => {},
  };
}
