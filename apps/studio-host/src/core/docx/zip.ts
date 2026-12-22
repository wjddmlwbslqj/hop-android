import { mapLimited } from '../map-limited';
import {
  compressDeflateRaw,
  concatChunks,
  inflateRawBounded,
  InflateBudget,
  MAX_ENTRY_UNCOMPRESSED_BYTES,
  MAX_TOTAL_UNCOMPRESSED_BYTES,
  ZipLimitError,
} from './zip-streams';

export { MAX_ENTRY_UNCOMPRESSED_BYTES, MAX_TOTAL_UNCOMPRESSED_BYTES, ZipLimitError };

export interface ZipEntryInput {
  name: string;
  data: Uint8Array;
}

const LOCAL_FILE_SIG = 0x04034b50;
const CENTRAL_DIR_SIG = 0x02014b50;
const EOCD_SIG = 0x06054b50;
const UTF8_FLAG = 0x0800;
const EOCD_SIZE = 22;
const CD_HEADER_SIZE = 46;
const LOCAL_HEADER_SIZE = 30;
const MAX_COMMENT_SIZE = 0xffff;
const ZIP_CONCURRENCY = 6;

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i += 1) {
    let c = i;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

const encoder = new TextEncoder();
const decoder = new TextDecoder('utf-8');

export function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

export function isZipBytes(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  );
}

interface CentralDirectory {
  offset: number;
  end: number;
  totalEntries: number;
}

interface CentralEntry {
  name: string;
  method: number;
  compressedSize: number;
  uncompressedSize: number;
  localOffset: number;
}

function corrupt(detail: string): Error {
  return new Error(`Invalid ZIP archive: ${detail}`);
}

function directoryAt(view: DataView, offset: number): CentralDirectory | null {
  if (view.getUint32(offset, true) !== EOCD_SIG) return null;
  const commentLen = view.getUint16(offset + 20, true);
  if (offset + EOCD_SIZE + commentLen !== view.byteLength) return null;
  const totalEntries = view.getUint16(offset + 10, true);
  const cdSize = view.getUint32(offset + 12, true);
  const cdOffset = view.getUint32(offset + 16, true);
  if (cdOffset + cdSize > offset) return null;
  if (totalEntries > 0 && (cdOffset + 4 > offset || view.getUint32(cdOffset, true) !== CENTRAL_DIR_SIG)) return null;
  return { offset: cdOffset, end: cdOffset + cdSize, totalEntries };
}

function findCentralDirectory(view: DataView): CentralDirectory {
  const minOffset = Math.max(0, view.byteLength - EOCD_SIZE - MAX_COMMENT_SIZE);
  for (let offset = view.byteLength - EOCD_SIZE; offset >= minOffset; offset -= 1) {
    const directory = directoryAt(view, offset);
    if (directory) return directory;
  }
  throw corrupt('end of central directory not found');
}

function readCentralEntries(bytes: Uint8Array, view: DataView, directory: CentralDirectory): CentralEntry[] {
  const entries: CentralEntry[] = [];
  let cursor = directory.offset;
  for (let i = 0; i < directory.totalEntries; i += 1) {
    if (cursor + CD_HEADER_SIZE > directory.end || view.getUint32(cursor, true) !== CENTRAL_DIR_SIG) {
      throw corrupt('corrupt central directory header');
    }
    const nameLen = view.getUint16(cursor + 28, true);
    const next = cursor + CD_HEADER_SIZE + nameLen + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true);
    if (next > directory.end) throw corrupt('central directory entry overruns the directory');
    entries.push({
      name: decoder.decode(bytes.subarray(cursor + CD_HEADER_SIZE, cursor + CD_HEADER_SIZE + nameLen)),
      method: view.getUint16(cursor + 10, true),
      compressedSize: view.getUint32(cursor + 20, true),
      uncompressedSize: view.getUint32(cursor + 24, true),
      localOffset: view.getUint32(cursor + 42, true),
    });
    cursor = next;
  }
  return entries;
}

function assertDeclaredSizes(entries: readonly CentralEntry[]): void {
  let total = 0;
  for (const entry of entries) {
    total += entry.uncompressedSize;
    if (entry.uncompressedSize > MAX_ENTRY_UNCOMPRESSED_BYTES || total > MAX_TOTAL_UNCOMPRESSED_BYTES) {
      throw new ZipLimitError(entry.name);
    }
  }
}

function entryPayload(bytes: Uint8Array, view: DataView, entry: CentralEntry, dataEnd: number): Uint8Array {
  const { localOffset, name } = entry;
  if (localOffset + LOCAL_HEADER_SIZE > dataEnd || view.getUint32(localOffset, true) !== LOCAL_FILE_SIG) {
    throw corrupt(`corrupt local header for ${name}`);
  }
  const dataStart = localOffset + LOCAL_HEADER_SIZE + view.getUint16(localOffset + 26, true) + view.getUint16(localOffset + 28, true);
  if (dataStart + entry.compressedSize > dataEnd) throw corrupt(`data of ${name} overruns the archive`);
  return bytes.subarray(dataStart, dataStart + entry.compressedSize);
}

async function entryData(payload: Uint8Array, entry: CentralEntry, budget: InflateBudget): Promise<Uint8Array> {
  if (entry.method === 0) {
    if (payload.byteLength > MAX_ENTRY_UNCOMPRESSED_BYTES) throw new ZipLimitError(entry.name);
    budget.take(entry.name, payload.byteLength);
    return payload.slice();
  }
  if (entry.method === 8) return inflateRawBounded(payload, entry.name, budget);
  throw new Error(`Unsupported ZIP compression method ${entry.method} for ${entry.name}`);
}

export async function readZipEntries(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
  const entries = new Map<string, Uint8Array>();
  if (bytes.length < EOCD_SIZE) return entries;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const directory = findCentralDirectory(view);
  const files = readCentralEntries(bytes, view, directory).filter((entry) => !entry.name.endsWith('/'));
  assertDeclaredSizes(files);
  const payloads = files.map((entry) => entryPayload(bytes, view, entry, directory.offset));
  const budget = new InflateBudget();
  const contents = await mapLimited(files, ZIP_CONCURRENCY, (entry, index) => entryData(payloads[index], entry, budget));
  files.forEach((entry, index) => entries.set(entry.name, contents[index]));
  return entries;
}

function localHeader(nameBytes: Uint8Array, method: number, crc: number, payloadSize: number, size: number): Uint8Array {
  const local = new Uint8Array(LOCAL_HEADER_SIZE + nameBytes.length);
  const lv = new DataView(local.buffer);
  lv.setUint32(0, LOCAL_FILE_SIG, true);
  lv.setUint16(4, 20, true);
  lv.setUint16(6, UTF8_FLAG, true);
  lv.setUint16(8, method, true);
  lv.setUint16(10, 0x0000, true);
  lv.setUint16(12, 0x5421, true);
  lv.setUint32(14, crc, true);
  lv.setUint32(18, payloadSize, true);
  lv.setUint32(22, size, true);
  lv.setUint16(26, nameBytes.length, true);
  local.set(nameBytes, LOCAL_HEADER_SIZE);
  return local;
}

function centralHeader(local: Uint8Array, nameBytes: Uint8Array, localOffset: number): Uint8Array {
  const cd = new Uint8Array(CD_HEADER_SIZE + nameBytes.length);
  const cv = new DataView(cd.buffer);
  const lv = new DataView(local.buffer, local.byteOffset, local.byteLength);
  cv.setUint32(0, CENTRAL_DIR_SIG, true);
  cv.setUint16(4, 20, true);
  cv.setUint16(6, 20, true);
  cv.setUint16(8, UTF8_FLAG, true);
  cv.setUint16(10, lv.getUint16(8, true), true);
  cv.setUint16(12, 0x0000, true);
  cv.setUint16(14, 0x5421, true);
  cv.setUint32(16, lv.getUint32(14, true), true);
  cv.setUint32(20, lv.getUint32(18, true), true);
  cv.setUint32(24, lv.getUint32(22, true), true);
  cv.setUint16(28, nameBytes.length, true);
  cv.setUint32(42, localOffset, true);
  cd.set(nameBytes, CD_HEADER_SIZE);
  return cd;
}

export async function writeZipEntries(entries: readonly ZipEntryInput[]): Promise<Uint8Array> {
  const deflated = await mapLimited(entries, ZIP_CONCURRENCY, (entry) => compressDeflateRaw(entry.data));
  const localChunks: Uint8Array[] = [];
  const cdChunks: Uint8Array[] = [];
  let localOffset = 0;
  let cdLength = 0;

  entries.forEach((entry, index) => {
    const nameBytes = encoder.encode(entry.name);
    const payload = deflated[index] ?? entry.data;
    const method = deflated[index] ? 8 : 0;
    const local = localHeader(nameBytes, method, crc32(entry.data), payload.byteLength, entry.data.byteLength);
    const cd = centralHeader(local, nameBytes, localOffset);
    localChunks.push(local, payload);
    cdChunks.push(cd);
    cdLength += cd.byteLength;
    localOffset += local.byteLength + payload.byteLength;
  });

  const eocd = new Uint8Array(EOCD_SIZE);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, EOCD_SIG, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdLength, true);
  ev.setUint32(16, localOffset, true);

  return concatChunks([...localChunks, ...cdChunks, eocd], localOffset + cdLength + EOCD_SIZE);
}
