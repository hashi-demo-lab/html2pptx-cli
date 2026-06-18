/** Whether an error originated from Playwright / browser infrastructure. */
export function isBrowserError(err: unknown): boolean {
  const message = err instanceof Error ? err.message : String(err);
  const name = err instanceof Error ? err.name : '';
  return (
    /playwright|chromium|browser|#stage not found|target (page|closed)|navigation/i.test(message)
    || /timeout.*exceeded|Executable doesn't exist|Failed to launch|browserType\.launch/i.test(message)
    || name === 'TimeoutError'
  );
}

/** Playwright timeout / navigation failures that may succeed on retry. */
export function isTransientSlideError(err: unknown): boolean {
  const message = err instanceof Error ? err.message : String(err);
  const name = err instanceof Error ? err.name : '';
  return (
    name === 'TimeoutError'
    || /timeout.*exceeded/i.test(message)
    || /navigation (failed|timeout|interrupted)/i.test(message)
    || /net::ERR_/i.test(message)
    || /target (page|context|closed)/i.test(message)
  );
}

/** LibreOffice / Ghostscript subprocess failures that may succeed on retry. */
export function isTransientLibreOfficeError(err: unknown): boolean {
  const message = err instanceof Error ? err.message : String(err);
  const code = (err as NodeJS.ErrnoException).code;
  return (
    code === 'ETIMEDOUT'
    || code === 'ESRCH'
    || /LibreOffice failed converting/i.test(message)
    || /Ghostscript failed rendering/i.test(message)
    || /LibreOffice did not produce expected PDF/i.test(message)
    || /Ghostscript did not produce PNG output/i.test(message)
    || /Unexpected PNG dimensions/i.test(message)
  );
}

/** Errors that must not trigger cockatiel retry or circuit-breaker handling. */
export function isPermanentResilienceError(err: unknown): boolean {
  return !isTransientSlideError(err) && !isTransientLibreOfficeError(err);
}
