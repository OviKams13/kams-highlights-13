/**
 * Asks the browser not to delete the stored work when it needs room, or after a
 * long time without a visit. Best effort: Chrome, Edge and Safari decide
 * silently, Firefox asks the user, and any of them may refuse.
 *
 * @returns true when the storage of the app is now persistent.
 */
export async function requestPersistence(
  storage: Partial<StorageManager> | undefined = globalThis.navigator?.storage,
): Promise<boolean> {
  try {
    if (!storage?.persist) return false;
    if (await storage.persisted?.()) return true;
    return await storage.persist();
  } catch (error) {
    console.warn(error);
    return false;
  }
}
