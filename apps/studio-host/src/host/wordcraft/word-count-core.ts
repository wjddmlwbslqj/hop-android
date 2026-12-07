export interface DocumentStats {
  pages: number;
  words: number;
  charsWithSpaces: number;
  charsWithoutSpaces: number;
  paragraphs: number;
  readingMinutes: number;
}

export interface WordCountWasmLike {
  doc?: WordCountWasmLike;
  pageCount: number;
  getSectionCount?(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  getTextRange(sec: number, para: number, start: number, count: number): string;
  getPageControlLayout?(page: number): unknown;
  getTableCellBboxes?(sec: number, para: number, ci: number): unknown;
  getCellParagraphCount?(sec: number, para: number, ci: number, cellIdx: number): number;
  getCellParagraphLength?(sec: number, para: number, ci: number, cellIdx: number, cellPara: number): number;
  getTextInCell?(sec: number, para: number, ci: number, cellIdx: number, cellPara: number, start: number, count: number): string;
}

function parseJsonValue<T>(raw: unknown, fallback: T): T {
  if (raw === undefined || raw === null) return fallback;
  if (typeof raw === 'string') {
    try {
      return JSON.parse(raw) as T;
    } catch {
      return fallback;
    }
  }
  return raw as T;
}

function cleanText(raw: string): string {
  return raw.replace(/[\u0000-\u0008\u000b-\u001f\ufffc]/g, '');
}

function accumulateTextStats(
  text: string,
  acc: { words: number; charsWithSpaces: number; charsWithoutSpaces: number },
): void {
  const cleaned = cleanText(text);
  if (!cleaned) return;
  acc.charsWithSpaces += cleaned.length;
  const noSpaces = cleaned.replace(/\s+/g, '');
  acc.charsWithoutSpaces += noSpaces.length;
  const tokens = cleaned.trim().split(/\s+/).filter(Boolean);
  acc.words += tokens.length;
}

export function computeDocumentStats(wasm: WordCountWasmLike): DocumentStats {
  const pages = Math.max(0, wasm.pageCount || 0);
  if (pages === 0) {
    return {
      pages: 0,
      words: 0,
      charsWithSpaces: 0,
      charsWithoutSpaces: 0,
      paragraphs: 0,
      readingMinutes: 0,
    };
  }

  const doc = wasm.doc ?? wasm;
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);
  const acc = { words: 0, charsWithSpaces: 0, charsWithoutSpaces: 0 };
  let paragraphs = 0;

  for (let sec = 0; sec < sectionCount; sec += 1) {
    const paraCount = doc.getParagraphCount?.(sec) ?? 0;
    for (let para = 0; para < paraCount; para += 1) {
      paragraphs += 1;
      const len = doc.getParagraphLength?.(sec, para) ?? 0;
      if (len > 0) {
        accumulateTextStats(doc.getTextRange?.(sec, para, 0, len) ?? '', acc);
      }
    }
  }

  if (typeof doc.getPageControlLayout === 'function' && typeof doc.getTableCellBboxes === 'function') {
    const seenTables = new Set<string>();
    for (let page = 0; page < pages; page += 1) {
      const layout = parseJsonValue<{
        controls?: Array<{
          type?: string;
          secIdx?: number;
          paraIdx?: number;
          controlIdx?: number;
          cellPath?: unknown[];
          headerFooter?: unknown;
        }>;
      }>(doc.getPageControlLayout(page), {});
      for (const ctrl of layout.controls ?? []) {
        if (ctrl.type !== 'table' || ctrl.headerFooter || (ctrl.cellPath && ctrl.cellPath.length > 0)) continue;
        if (typeof ctrl.secIdx !== 'number' || typeof ctrl.paraIdx !== 'number' || typeof ctrl.controlIdx !== 'number') {
          continue;
        }
        const key = `${ctrl.secIdx}:${ctrl.paraIdx}:${ctrl.controlIdx}`;
        if (seenTables.has(key)) continue;
        seenTables.add(key);

        const bboxes = parseJsonValue<unknown[]>(doc.getTableCellBboxes(ctrl.secIdx, ctrl.paraIdx, ctrl.controlIdx), []);
        for (let cellIdx = 0; cellIdx < bboxes.length; cellIdx += 1) {
          const cpCount = doc.getCellParagraphCount?.(ctrl.secIdx, ctrl.paraIdx, ctrl.controlIdx, cellIdx) ?? 0;
          for (let cp = 0; cp < cpCount; cp += 1) {
            const cpLen = doc.getCellParagraphLength?.(ctrl.secIdx, ctrl.paraIdx, ctrl.controlIdx, cellIdx, cp) ?? 0;
            if (cpLen > 0) {
              accumulateTextStats(
                doc.getTextInCell?.(ctrl.secIdx, ctrl.paraIdx, ctrl.controlIdx, cellIdx, cp, 0, cpLen) ?? '',
                acc,
              );
            }
          }
        }
      }
    }
  }

  const hasContent = acc.words > 0 || acc.charsWithoutSpaces > 0;
  const readingMinutes = hasContent
    ? Math.max(1, Math.ceil(Math.max(acc.words / 220, acc.charsWithoutSpaces / 500)))
    : 0;

  return {
    pages,
    words: acc.words,
    charsWithSpaces: acc.charsWithSpaces,
    charsWithoutSpaces: acc.charsWithoutSpaces,
    paragraphs,
    readingMinutes,
  };
}
