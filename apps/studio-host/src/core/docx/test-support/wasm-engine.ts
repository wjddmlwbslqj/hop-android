// Test-only loader for the vendored rhwp WASM engine (Vitest runs in Node).

import { HwpDocument, initSync } from '@wasm/rhwp.js';

const NODE_FS = 'node:fs';
let initialized = false;

/** Initializes the real vendored engine once per test worker. */
export async function initRhwpEngine(): Promise<void> {
  if (initialized) return;
  // Dynamic specifier keeps Node typings out of the browser tsconfig.
  const fs = (await import(/* @vite-ignore */ NODE_FS)) as { readFileSync(path: URL): Uint8Array };
  const wasmUrl = new URL('../../../../vendor/rhwp-core/rhwp_bg.wasm', import.meta.url);
  initSync({ module: fs.readFileSync(wasmUrl) });
  initialized = true;
}

/** Loads HWP/HWPX bytes with the real engine (format detected from the bytes). */
export function loadEngineDocument(bytes: Uint8Array): HwpDocument {
  return new HwpDocument(bytes);
}

export function json<T = Record<string, unknown>>(value: string): T {
  return JSON.parse(value) as T;
}

/** Plain text of a body paragraph. */
export function paragraphText(doc: HwpDocument, section: number, para: number): string {
  const length = doc.getParagraphLength(section, para);
  if (length === 0) return '';
  return doc.getTextRange(section, para, 0, length);
}

/** Texts of every body paragraph in a section. */
export function sectionTexts(doc: HwpDocument, section: number): string[] {
  const texts: string[] = [];
  const count = doc.getParagraphCount(section);
  for (let index = 0; index < count; index += 1) texts.push(paragraphText(doc, section, index));
  return texts;
}

export { HwpDocument };
