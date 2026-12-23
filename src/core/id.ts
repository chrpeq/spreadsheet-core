/**
 * Random identifier for workbooks and sheets created by an importer when the
 * caller supplies none. Web Crypto keeps it usable in Node, workers and
 * browsers; the fallback only runs where `crypto.randomUUID` is absent.
 */
export function randomId(prefix = 'id'): string {
  if (globalThis.crypto && typeof globalThis.crypto.randomUUID === 'function') {
    return globalThis.crypto.randomUUID()
  }
  return `${prefix}-${Math.random().toString(36).slice(2)}-${Date.now()}`
}
