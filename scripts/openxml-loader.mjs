/**
 * Node ESM loader: openxmlsdkts dist imports omit .js extensions.
 * Vitest/vite resolves them; plain Node needs this shim.
 */
export async function resolve(specifier, context, nextResolve) {
  if (
    context.parentURL?.includes('/openxmlsdkts/dist/') &&
    specifier.startsWith('./') &&
    !specifier.endsWith('.js')
  ) {
    try {
      return await nextResolve(`${specifier}.js`, context);
    } catch {
      // fall through
    }
  }
  return nextResolve(specifier, context);
}
