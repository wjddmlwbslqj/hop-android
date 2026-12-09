/**
 * Test-only: typed access to node's zlib without pulling Node typings into the browser type-check
 * (same trick as `loadRhwp`). Vitest runs in node; the app bundle never imports this file.
 */
interface ZlibOptions {
  level?: number;
  strategy?: number;
}

interface ZlibModule {
  deflateRawSync(data: Uint8Array, options?: ZlibOptions): Uint8Array;
  inflateRawSync(data: Uint8Array): Uint8Array;
  constants: { Z_FIXED: number; Z_HUFFMAN_ONLY: number };
}

const zlib = (await import(/* @vite-ignore */ 'node:zlib' as string)) as ZlibModule;

export const nodeDeflateRaw = (data: Uint8Array, options?: ZlibOptions): Uint8Array =>
  new Uint8Array(zlib.deflateRawSync(data, options));

export const nodeInflateRaw = (data: Uint8Array): Uint8Array => new Uint8Array(zlib.inflateRawSync(data));

export const ZLIB_STRATEGY = zlib.constants;

/** Reference base64url (RFC 4648 section 5, no padding) built on btoa, independent of the code under test. */
export function referenceBase64Url(bytes: Uint8Array): string {
  let binary = '';
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
