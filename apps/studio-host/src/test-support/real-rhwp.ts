/**
 * Test-only access to the real rhwp WASM engine (vendor/rhwp-core) from Vitest.
 *
 * `createBridgeLike` mirrors the parsed-JSON surface of upstream `WasmBridge` for the methods HOP
 * object code calls, and keeps the raw `doc` reachable the same way the bridge does at runtime.
 */
import { HwpDocument, initSync } from '@wasm/rhwp.js';

let initialized = false;

export async function loadRhwp(): Promise<void> {
  if (initialized) return;
  // node:fs is loaded dynamically so the browser type-check does not need Node typings.
  const fs = (await import(/* @vite-ignore */ 'node:fs' as string)) as {
    readFileSync(path: URL): Uint8Array;
  };
  const wasmUrl = new URL('../../vendor/rhwp-core/rhwp_bg.wasm', import.meta.url);
  initSync({ module: fs.readFileSync(wasmUrl) });
  initialized = true;
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let k = 0; k < 8; k += 1) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function u32(value: number): number[] {
  return [(value >>> 24) & 0xff, (value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff];
}

function pngChunk(type: string, data: number[]): number[] {
  const body = [...Array.from(type, (c) => c.charCodeAt(0)), ...data];
  return [...u32(data.length), ...body, ...u32(crc32(Uint8Array.from(body)))];
}

/** A tiny valid RGB PNG (zlib stored block, no compression). */
export function makePng(width: number, height: number): Uint8Array {
  const raw: number[] = [];
  for (let y = 0; y < height; y += 1) raw.push(0, ...new Array(width * 3).fill(128));
  let a = 1;
  let b = 0;
  for (const byte of raw) {
    a = (a + byte) % 65521;
    b = (b + a) % 65521;
  }
  const len = raw.length;
  const zlib = [0x78, 0x01, 0x01, len & 0xff, len >>> 8, ~len & 0xff, (~len >>> 8) & 0xff, ...raw, ...u32(((b << 16) | a) >>> 0)];
  const ihdr = [...u32(width), ...u32(height), 8, 2, 0, 0, 0];
  return Uint8Array.from([
    137, 80, 78, 71, 13, 10, 26, 10,
    ...pngChunk('IHDR', ihdr), ...pngChunk('IDAT', zlib), ...pngChunk('IEND', []),
  ]);
}

const parse = (value: unknown) => (typeof value === 'string' ? JSON.parse(value) : value);

export function createBlankDocument(): HwpDocument {
  const doc = HwpDocument.createEmpty();
  doc.createBlankDocument();
  return doc;
}

export function createBridgeLike(doc: HwpDocument) {
  return {
    doc,
    get pageCount() { return doc.pageCount(); },
    getParagraphCount: (sec: number) => doc.getParagraphCount(sec),
    getParagraphLength: (sec: number, para: number) => doc.getParagraphLength(sec, para),
    getPageInfo: (page: number) => parse(doc.getPageInfo(page)),
    getPageControlLayout: (page: number) => parse(doc.getPageControlLayout(page)),
    getControlTextPositions: (sec: number, para: number) => parse(doc.getControlTextPositions(sec, para)) as number[],
    getPictureProperties: (sec: number, ppi: number, ci: number) => parse(doc.getPictureProperties(sec, ppi, ci)),
    setPictureProperties: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) =>
      parse(doc.setPictureProperties(sec, ppi, ci, JSON.stringify(props))),
    getShapeProperties: (sec: number, ppi: number, ci: number) => parse(doc.getShapeProperties(sec, ppi, ci)),
    setShapeProperties: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) =>
      parse(doc.setShapeProperties(sec, ppi, ci, JSON.stringify(props))),
    getTableProperties: (sec: number, ppi: number, ci: number) => parse(doc.getTableProperties(sec, ppi, ci)),
    setTableProperties: (sec: number, ppi: number, ci: number, props: Record<string, unknown>) =>
      parse(doc.setTableProperties(sec, ppi, ci, JSON.stringify(props))),
    applyShapeZOrderPairs: (sec: number, pairsJson: string) => parse(doc.applyShapeZOrderPairs(sec, pairsJson)),
    relocateFloatingPicture: (...args: [number, number, string, number, number, number, number, string, number, number]) =>
      parse(doc.relocateFloatingPicture(...args)),
  };
}

export type BridgeLike = ReturnType<typeof createBridgeLike>;
