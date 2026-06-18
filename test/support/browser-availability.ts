import { BrowserSession } from '../../src/browser/context.js';

let browserAvailable: Promise<boolean> | undefined;

export function isBrowserAvailable(): Promise<boolean> {
  browserAvailable ??= (async () => {
    const session = new BrowserSession();
    try {
      await session.launch();
      return true;
    } catch {
      return false;
    } finally {
      await session.close();
    }
  })();
  return browserAvailable;
}
