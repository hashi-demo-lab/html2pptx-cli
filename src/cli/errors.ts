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
