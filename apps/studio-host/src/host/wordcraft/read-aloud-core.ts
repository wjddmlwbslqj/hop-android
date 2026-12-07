export interface ReadAloudSentence {
  index: number;
  sectionIndex: number;
  paragraphIndex: number;
  text: string;
}

export interface ReadAloudWasmLike {
  doc?: ReadAloudWasmLike;
  pageCount: number;
  getSectionCount?(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  getTextRange(sec: number, para: number, start: number, count: number): string;
}

const SENTENCE_SPLIT_RE = /[^.?!。！？\n]+[.?!。！？]*/g;

function cleanParagraphText(raw: string): string {
  return raw
    .replace(/[\u0000-\u0008\u000b-\u001f\ufffc]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function extractDocumentSentences(wasm: ReadAloudWasmLike): ReadAloudSentence[] {
  if ((wasm.pageCount || 0) === 0) return [];
  const doc = wasm.doc ?? wasm;
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);
  const sentences: ReadAloudSentence[] = [];

  for (let sec = 0; sec < sectionCount; sec += 1) {
    const paraCount = doc.getParagraphCount?.(sec) ?? 0;
    for (let para = 0; para < paraCount; para += 1) {
      const len = doc.getParagraphLength?.(sec, para) ?? 0;
      if (len <= 0) continue;
      const text = cleanParagraphText(doc.getTextRange?.(sec, para, 0, len) ?? '');
      if (!text) continue;

      const chunks = text.match(SENTENCE_SPLIT_RE) ?? [text];
      for (const rawChunk of chunks) {
        const chunk = rawChunk.trim();
        if (!chunk) continue;
        sentences.push({
          index: sentences.length,
          sectionIndex: sec,
          paragraphIndex: para,
          text: chunk,
        });
      }
    }
  }

  return sentences;
}
