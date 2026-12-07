/**
 * Test-only helpers that build real rhwp documents in Node (vitest).
 *
 * Not imported by production code. The WASM bytes are read with a dynamic `node:fs`
 * import so the browser type environment does not need Node typings.
 */
import { HwpDocument, initSync } from '@wasm/rhwp.js';

let initialized = false;

export async function initRhwpForTests(): Promise<void> {
  if (initialized) return;
  const fsModule = 'node:fs';
  const fs = (await import(/* @vite-ignore */ fsModule)) as {
    readFileSync(path: URL): Uint8Array;
  };
  const wasmUrl = new URL('../../../vendor/rhwp-core/rhwp_bg.wasm', import.meta.url);
  initSync({ module: fs.readFileSync(wasmUrl) as BufferSource });
  initialized = true;
}

function blankDocument(): HwpDocument {
  const doc = HwpDocument.createEmpty();
  doc.createBlankDocument();
  return doc;
}

function paragraphsHtml(lines: readonly string[]): string {
  return lines.map((line) => `<p>${line}</p>`).join('');
}

/** Breaks the page before `para` the way a user's Ctrl+Enter at a paragraph start would. */
function breakBefore(doc: HwpDocument, para: number): void {
  doc.insertPageBreak(0, para, 0);
  doc.deleteParagraph(0, para);
}

/** One section whose pages are separated by explicit page breaks. */
export function hardPagedDocument(pages: readonly (readonly string[])[]): HwpDocument {
  const doc = blankDocument();
  doc.pasteHtml(0, 0, 0, paragraphsHtml(pages.flat()));
  const starts: number[] = [];
  let para = 0;
  for (const page of pages) {
    starts.push(para);
    para += page.length;
  }
  for (const start of starts.slice(1).reverse()) breakBefore(doc, start);
  return doc;
}

/** Pages produced only by text overflow: every boundary is soft and mid-paragraph. */
export function overflowDocument(paragraphs = 40): HwpDocument {
  const doc = blankDocument();
  const lines = Array.from(
    { length: paragraphs },
    (_, index) => `${'Lorem ipsum dolor sit amet '.repeat(8)}#${index}`,
  );
  doc.pasteHtml(0, 0, 0, paragraphsHtml(lines));
  return doc;
}

/** Page 0 holds a paragraph and a table; page 1 holds plain text. */
export function tableDocument(): HwpDocument {
  const doc = blankDocument();
  doc.pasteHtml(
    0,
    0,
    0,
    '<p>X1 intro</p><table border=1><tr><td>CellA</td><td>CellB</td></tr></table><p>Y1 next</p>',
  );
  breakBefore(doc, 2);
  return doc;
}

/** `getPageText` answers a JSON string literal. */
function rawPageText(doc: HwpDocument, page: number): string {
  return JSON.parse(doc.getPageText(page)) as string;
}

export function pageLines(doc: HwpDocument): string[][] {
  const pages: string[][] = [];
  for (let page = 0; page < doc.pageCount(); page += 1) {
    pages.push(rawPageText(doc, page).split(/\r?\n/).map((line) => line.trim()).filter(Boolean));
  }
  return pages;
}

export function pageText(doc: HwpDocument, page: number): string {
  return rawPageText(doc, page).replace(/\s+/g, ' ').trim();
}

interface ControlEntry {
  ctrlId: string;
  para: number;
}

export function controlsOf(doc: HwpDocument, ids: readonly string[]): ControlEntry[] {
  return (JSON.parse(doc.getControls()) as ControlEntry[]).filter((control) => ids.includes(control.ctrlId));
}
