/**
 * The service worker (phase 9). It keeps the whole app on the device, so it
 * opens offline, and receives shared files. Documents and highlights are not its
 * business: they are in IndexedDB.
 *
 * Built by vite-plugin-pwa (`injectManifest`), typed by tsconfig.sw.json.
 */
import {
  cleanupOutdatedCaches,
  createHandlerBoundToURL,
  type PrecacheEntry,
  precacheAndRoute,
} from 'workbox-precaching';
import { NavigationRoute, registerRoute } from 'workbox-routing';
import { receiveShare, SHARE_ACTION } from './share';

declare const self: ServiceWorkerGlobalScope & {
  /** The files of the build, written in at build time. */
  __WB_MANIFEST: (PrecacheEntry | string)[];
};

cleanupOutdatedCaches();
precacheAndRoute(self.__WB_MANIFEST);
// Every page address, with any query, is the app.
registerRoute(new NavigationRoute(createHandlerBoundToURL('index.html')));

registerRoute(
  ({ url, sameOrigin }) => sameOrigin && url.pathname === SHARE_ACTION,
  ({ request }) => receiveShare(request, self.caches),
  'POST',
);

// A new version waits until the user accepts it (src/app/UpdatePrompt.tsx).
self.addEventListener('message', (event) => {
  if ((event.data as { type?: string } | null)?.type === 'SKIP_WAITING') void self.skipWaiting();
});
