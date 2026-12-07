/**
 * Minimal structural view of the rhwp `HwpDocument` that page operations need.
 *
 * Page operations run against the raw WASM handle so the same code is exercised by
 * the Node tests (real `HwpDocument`) and by the editor (the handle owned by the
 * upstream `WasmBridge`). JSON-returning methods keep their raw string signature.
 */
export interface PageEngine {
  pageCount(): number;
  getPositionOfPage(globalPage: number): string;
  getPageOfPosition(sectionIdx: number, paraIdx: number): string;
  getPageTextLayout(pageNum: number): string;
  getParagraphCount(sectionIdx: number): number;
  getParagraphLength(sectionIdx: number, paraIdx: number): number;
  getControlTextPositions(sectionIdx: number, paraIdx: number): string;
  getParaPropertiesAt(sectionIdx: number, paraIdx: number): string;
  insertPageBreak(sectionIdx: number, paraIdx: number, charOffset: number): string;
  insertParagraph(sectionIdx: number, paraIdx: number): string;
  deleteParagraph(sectionIdx: number, paraIdx: number): string;
  mergeParagraph(sectionIdx: number, paraIdx: number): string;
  setParaShapeId(sectionIdx: number, paraIdx: number, paraShapeId: number): string;
  applyTemplateOperation(optionsJson: string): string;
  copySelection(
    sectionIdx: number,
    startPara: number,
    startOffset: number,
    endPara: number,
    endOffset: number,
  ): string;
  pasteInternal(sectionIdx: number, paraIdx: number, charOffset: number): string;
  clearClipboard(): void;
  beginBatch?(): string;
  endBatch?(): string;
}

const REQUIRED_METHODS: readonly (keyof PageEngine)[] = [
  'pageCount',
  'getPositionOfPage',
  'getPageOfPosition',
  'getPageTextLayout',
  'getParagraphCount',
  'getParagraphLength',
  'getControlTextPositions',
  'getParaPropertiesAt',
  'insertPageBreak',
  'insertParagraph',
  'deleteParagraph',
  'mergeParagraph',
  'setParaShapeId',
  'applyTemplateOperation',
  'copySelection',
  'pasteInternal',
  'clearClipboard',
];

export function isPageEngine(candidate: unknown): candidate is PageEngine {
  if (!candidate || typeof candidate !== 'object') return false;
  const record = candidate as Record<string, unknown>;
  return REQUIRED_METHODS.every((name) => typeof record[name] === 'function');
}

/**
 * Returns the raw document handle behind an upstream `WasmBridge`.
 *
 * The bridge keeps the handle in a TypeScript-private `doc` field and has no public
 * wrappers for several page APIs, so upstream commands read it the same way
 * (`(services.wasm as any).doc`). Returns null when no document is loaded or the
 * vendored WASM predates one of the required APIs.
 */
export function pageEngineOf(bridge: unknown): PageEngine | null {
  if (!bridge || typeof bridge !== 'object') return null;
  const doc = (bridge as { doc?: unknown }).doc;
  return isPageEngine(doc) ? doc : null;
}

/** Runs paragraph mutations with pagination deferred to one final pass when supported. */
export function runInEngineBatch<T>(engine: PageEngine, run: () => T): T {
  if (typeof engine.beginBatch !== 'function' || typeof engine.endBatch !== 'function') {
    return run();
  }
  engine.beginBatch();
  try {
    return run();
  } finally {
    engine.endBatch();
  }
}

export function parseJson<T>(raw: string): T {
  return JSON.parse(raw) as T;
}
