// DOCX <-> HWPX conversion. The rhwp engine has no DOCX parser, so DOCX is
// converted to an HWPX package in TypeScript (via the format-neutral model in
// ./model.ts) and the engine loads that package like any other HWPX file.
// Saving as DOCX goes the other way: engine HWPX -> model -> DOCX.

import { readDocx } from './docx-reader';
import { writeDocx } from './docx-writer';
import { readHwpx } from './hwpx-reader';
import { writeHwpx } from './hwpx-writer';
import { listZipEntries } from './zip';

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export interface DocxConversionResult {
  bytes: Uint8Array;
  /** Short, content-free codes such as 'docx:footnotes-flattened'. */
  warnings: string[];
}

/** Case-insensitive `.docx` extension check (query/fragment suffixes ignored). */
export function isDocxFileName(name: string): boolean {
  const clean = name.trim().split(/[?#]/, 1)[0] ?? '';
  return clean.toLowerCase().endsWith('.docx');
}

/** True for a ZIP archive that contains `word/document.xml`. */
export function isDocxBytes(bytes: Uint8Array): boolean {
  return listZipEntries(bytes).includes('word/document.xml');
}

/**
 * Converts DOCX bytes into HWPX bytes that load with `wasm.loadDocument(bytes, name)`.
 * Synchronous; the rhwp WASM module must already be initialized because the
 * engine's blank document is the HWPX template. Throws on non-DOCX input.
 */
export function convertDocxToHwpx(docx: Uint8Array): DocxConversionResult {
  const { model, warnings } = readDocx(docx);
  return { bytes: writeHwpx(model), warnings: warnings.list() };
}

/**
 * Converts HWPX bytes (from `wasm.exportHwpx()`) into a DOCX package.
 * Synchronous and engine-independent; objects Word cannot represent
 * (equations, charts, OLE, drawing shapes) are reported in `warnings`.
 * Throws on non-HWPX input.
 */
export function convertHwpxToDocx(hwpx: Uint8Array): DocxConversionResult {
  const { model, warnings } = readHwpx(hwpx);
  return { bytes: writeDocx(model, warnings), warnings: warnings.list() };
}
