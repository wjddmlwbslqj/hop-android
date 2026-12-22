import { writeOle2 } from '../ole2-write';
import { FC_LCB, FIB, fcLcbOffset, type DocParagraph } from './doc-model';
import { FKP_SIZE, buildChpxFkps, buildPapxFkps, type FcRun } from './doc-write-fkp';
import { buildClx, buildFontTable, buildStyleSheet } from './doc-write-table';

const FIB_SIZE = 0x400;
const FC_TEXT = FIB_SIZE;
const PAGE_BREAK = '\x0c';

interface LaidOutText {
  text: string;
  runs: FcRun[];
  paragraphRanges: [number, number][];
}

function sanitize(text: string): string {
  return text.replace(/[\x00-\x08\x0a-\x1f]/g, ' ');
}

function sameProps(a: FcRun['props'], b: FcRun['props']): boolean {
  return Boolean(a.bold) === Boolean(b.bold) && Boolean(a.italic) === Boolean(b.italic) && Boolean(a.underline) === Boolean(b.underline);
}

function pushRun(runs: FcRun[], fcStart: number, length: number, props: FcRun['props']): void {
  const last = runs[runs.length - 1];
  if (last && last.fcEnd === fcStart && sameProps(last.props, props)) last.fcEnd += length * 2;
  else runs.push({ fcStart, fcEnd: fcStart + length * 2, props });
}

function layOutText(paragraphs: DocParagraph[]): LaidOutText {
  const source = paragraphs.length > 0 ? paragraphs : [{ runs: [] }];
  const runs: FcRun[] = [];
  const paragraphRanges: [number, number][] = [];
  let text = '';
  for (const paragraph of source) {
    const paraStart = FC_TEXT + text.length * 2;
    if (paragraph.pageBreakBefore) {
      pushRun(runs, FC_TEXT + text.length * 2, 1, {});
      text += PAGE_BREAK;
    }
    for (const run of paragraph.runs) {
      const clean = sanitize(run.text);
      if (!clean) continue;
      pushRun(runs, FC_TEXT + text.length * 2, clean.length, { bold: run.bold, italic: run.italic, underline: run.underline });
      text += clean;
    }
    pushRun(runs, FC_TEXT + text.length * 2, 1, {});
    text += '\r';
    paragraphRanges.push([paraStart, FC_TEXT + text.length * 2]);
  }
  return { text, runs, paragraphRanges };
}

function encodeUtf16(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  const view = new DataView(out.buffer);
  for (let i = 0; i < text.length; i += 1) view.setUint16(i * 2, text.charCodeAt(i), true);
  return out;
}

function writeFib(word: Uint8Array, ccpText: number, tableEntries: [number, number, number][]): void {
  const view = new DataView(word.buffer);
  view.setUint16(0, FIB.ident, true);
  view.setUint16(2, FIB.nFib, true);
  view.setUint16(6, 0x0409, true);
  view.setUint16(FIB.flagsOffset, FIB.whichTableStream | FIB.extChar, true);
  view.setUint16(0x0c, FIB.nFibBack, true);
  view.setUint16(FIB.cswOffset, 14, true);
  view.setUint16(FIB.cslwOffset, 22, true);
  view.setUint32(FIB.cslwOffset + 2, word.byteLength, true);
  view.setUint32(FIB.ccpTextOffset, ccpText, true);
  view.setUint16(FIB.cbRgFcLcbOffset, FIB.rgFcLcbCount, true);
  for (const [index, fc, lcb] of tableEntries) {
    view.setUint32(fcLcbOffset(index), fc, true);
    view.setUint32(fcLcbOffset(index) + 4, lcb, true);
  }
}

function concat(parts: Uint8Array[]): { bytes: Uint8Array; offsets: number[] } {
  const offsets: number[] = [];
  let total = 0;
  for (const part of parts) { offsets.push(total); total += part.byteLength; }
  const bytes = new Uint8Array(total);
  parts.forEach((part, i) => bytes.set(part, offsets[i]!));
  return { bytes, offsets };
}

/**
 * Writes a genuine Word 97-2003 binary (.doc): WordDocument + 1Table streams in OLE2, one UTF-16 piece,
 * the Normal style only, and bold / italic / underline as direct character formatting.
 */
export function writeDoc(paragraphs: DocParagraph[]): Uint8Array {
  const laid = layOutText(paragraphs);
  const textBytes = encodeUtf16(laid.text);
  const firstFkpPage = Math.ceil((FC_TEXT + textBytes.byteLength) / FKP_SIZE);
  const chpx = buildChpxFkps(laid.runs, firstFkpPage);
  const papx = buildPapxFkps(laid.paragraphRanges, firstFkpPage + chpx.pages.length);
  const word = new Uint8Array((firstFkpPage + chpx.pages.length + papx.pages.length) * FKP_SIZE);
  word.set(textBytes, FC_TEXT);
  [...chpx.pages, ...papx.pages].forEach((page, i) => word.set(page, (firstFkpPage + i) * FKP_SIZE));
  const tableParts = [buildStyleSheet(), buildClx(laid.text.length, FC_TEXT), chpx.plcBte, papx.plcBte, buildFontTable()];
  const table = concat(tableParts);
  const indexes = [FC_LCB.stshf, FC_LCB.clx, FC_LCB.plcfBteChpx, FC_LCB.plcfBtePapx, FC_LCB.sttbfFfn];
  const entries = indexes.map((index, i): [number, number, number] => [index, table.offsets[i]!, tableParts[i]!.byteLength]);
  entries.push([0, table.offsets[0]!, tableParts[0]!.byteLength]);
  writeFib(word, laid.text.length, entries);
  return writeOle2([
    { name: 'WordDocument', data: word },
    { name: '1Table', data: table.bytes },
  ]);
}
