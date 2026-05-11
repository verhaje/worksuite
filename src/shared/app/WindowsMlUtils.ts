/**
 * Cached promise for Windows ML hardware availability.
 * Resolved once per page load so repeated toolbar refreshes don't re-query.
 */
let _cachedAvailability: Promise<boolean> | null = null;

/**
 * Returns whether Windows ML summarisation is supported by the current hardware.
 * Always resolves to `false` when not running inside the Electron shell.
 */
export function getWindowsMlHardwareAvailable(): Promise<boolean> {
  const api = window.electronAPI;
  if (!api?.getWindowsMlStatus) {
    return Promise.resolve(false);
  }
  if (!_cachedAvailability) {
    _cachedAvailability = api.getWindowsMlStatus()
      .then((s) => s.supported)
      .catch(() => false);
  }
  return _cachedAvailability;
}
