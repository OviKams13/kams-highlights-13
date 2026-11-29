/**
 * A .docx shared to the installed app (phase 9.2, Android). The system sends it
 * as a form POST, which only the service worker can receive: it puts the file in
 * the Cache Storage and redirects to the app, which takes it from there.
 *
 * Used by the service worker (./sw.ts) and by the page, so it needs neither the
 * DOM nor the worker globals.
 */

/** `share_target.action` of the manifest. */
export const SHARE_ACTION = '/share-target';
/** The form field of the file, as named in the manifest. */
export const SHARE_FIELD = 'file';
/** Query parameter of the address the app is opened at after a share. */
export const SHARE_PARAM = 'share-target';

const CACHE = 'kh13-shared';
const KEY = '/shared-file';
const NAME_HEADER = 'x-file-name';

/**
 * Service worker side: keeps the shared file for the page.
 *
 * @returns always the redirect to the app, which says so when no file is there.
 */
export async function receiveShare(request: Request, storage: CacheStorage): Promise<Response> {
  try {
    const cache = await storage.open(CACHE);
    // A file of an earlier share must never be opened instead of this one.
    await cache.delete(KEY);
    const file = (await request.formData()).get(SHARE_FIELD);
    if (file && typeof file !== 'string') {
      const headers = { [NAME_HEADER]: encodeURIComponent(file.name) };
      await cache.put(KEY, new Response(file, { headers }));
    }
  } catch (error) {
    console.error(error);
  }
  // 303: the browser follows with a GET, and a reload does not post again.
  return Response.redirect(new URL(`/?${SHARE_PARAM}`, request.url).href, 303);
}

/** Page side: the shared file, removed from the cache; null when there is none. */
export async function takeSharedFile(storage: CacheStorage): Promise<File | null> {
  const cache = await storage.open(CACHE);
  const response = await cache.match(KEY);
  if (!response) return null;
  const name = decodeURIComponent(response.headers.get(NAME_HEADER) ?? '');
  const blob = await response.blob();
  await cache.delete(KEY);
  return new File([blob], name || 'shared.docx');
}
