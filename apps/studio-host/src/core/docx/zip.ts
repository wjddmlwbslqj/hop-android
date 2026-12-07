import { unzipSync, zipSync, type Zippable } from 'fflate';

/** Path inside the archive -> uncompressed bytes, in archive order. */
export type ZipEntries = Map<string, Uint8Array>;

export interface ZipEntryInput {
  path: string;
  data: Uint8Array;
  /** Store without compression (required for the HWPX/ODF `mimetype` entry). */
  store?: boolean;
}

const MAX_ENTRY_BYTES = 512 * 1024 * 1024;
const MAX_TOTAL_BYTES = 1024 * 1024 * 1024;
const ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];

export function hasZipMagic(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && ZIP_MAGIC.every((byte, index) => bytes[index] === byte);
}

/** Lists entry names without inflating anything. Returns [] for non-ZIP input. */
export function listZipEntries(bytes: Uint8Array): string[] {
  if (!hasZipMagic(bytes)) return [];
  const names: string[] = [];
  try {
    unzipSync(bytes, {
      filter: (file) => {
        names.push(file.name);
        return false;
      },
    });
  } catch {
    return [];
  }
  return names;
}

/** Inflates the archive. Entries whose declared size is absurd are rejected (zip bombs). */
export function readZip(bytes: Uint8Array, wanted?: (path: string) => boolean): ZipEntries {
  if (!hasZipMagic(bytes)) throw new Error('ZIP_INVALID');
  let total = 0;
  const files = unzipSync(bytes, {
    filter: (file) => {
      if (file.name.endsWith('/')) return false;
      if (wanted && !wanted(file.name)) return false;
      if (file.originalSize > MAX_ENTRY_BYTES) throw new Error('ZIP_ENTRY_TOO_LARGE');
      total += file.originalSize;
      if (total > MAX_TOTAL_BYTES) throw new Error('ZIP_TOO_LARGE');
      return true;
    },
  });
  return new Map(Object.entries(files));
}

/** Writes entries in the given order. */
export function writeZip(entries: readonly ZipEntryInput[]): Uint8Array {
  const files: Zippable = {};
  for (const entry of entries) {
    files[entry.path] = [entry.data, { level: entry.store ? 0 : 6 }];
  }
  return zipSync(files, { mtime: new Date(1980, 0, 1) });
}

const utf8Decoder = new TextDecoder('utf-8');
const utf8Encoder = new TextEncoder();

export function decodeXmlBytes(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  return utf8Decoder.decode(bytes);
}

export function encodeUtf8(text: string): Uint8Array {
  return utf8Encoder.encode(text);
}
