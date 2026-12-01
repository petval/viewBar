import { Log } from '@microsoft/sp-core-library';

const LOG_SOURCE: string = 'ViewBarApplicationCustomizer';

/**
 * Returns true when SPFx debug query parameters or ?viewBarDebug are active in the URL.
 */
export function isDebugLoggingEnabled(): boolean {
  try {
    const search: string = window.location.search.toLowerCase();
    return (
      search.indexOf('debugmanifestsfile') !== -1 ||
      search.indexOf('loadspfx') !== -1 ||
      search.indexOf('viewbardebug') !== -1
    );
  } catch {
    return false;
  }
}

/**
 * Writes diagnostic messages to SPFx TraceLogger and, in debug mode, to the browser console.
 */
export function logDebug(message: string, details?: unknown): void {
  Log.info(LOG_SOURCE, message);

  if (isDebugLoggingEnabled()) {
    if (details !== undefined) {
      console.info('[ViewBar]', message, details);
    } else {
      console.info('[ViewBar]', message);
    }
  }
}

/**
 * Writes errors to both SPFx TraceLogger and the browser console.
 */
export function logError(message: string, error: unknown): void {
  const errObj: Error = error instanceof Error ? error : new Error(String(error));
  Log.error(LOG_SOURCE, errObj);
  console.error('[ViewBar]', message, error);
}
