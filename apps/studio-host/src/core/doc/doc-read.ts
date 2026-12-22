import { findOleStream, parseOleDirectory } from '../ole2';
import { FC_LCB, FIB, fcLcbOffset, type DocParagraph, type DocReadStats } from './doc-model';
import { splitDocText } from './doc-text';

/** Why a file that looks like .doc could not be read; the caller maps this to a user-facing message. */
export class DocReadError extends Error {
  constructor(readonly reason: 'notWord97' | 'encrypted' | 'corrupt') {
    super(`Cannot read Word 97-2003 document: ${reason}`);
    this.name = 'DocReadError';
  }
}

export interface DocReadResult {
  paragraphs: DocParagraph[];
  stats: DocReadStats;
}

const CLXT_PRC = 0x01;
const CLXT_PCDT = 0x02;
const FC_COMPRESSED = 0x40000000;
const cp1252 = new TextDecoder('windows-1252');
const utf16 = new TextDecoder('utf-16le');

/** True when the bytes are an OLE2 file with a WordDocument stream. */
export function isDocBytes(bytes: Uint8Array): boolean {
  const ole = parseOleDirectory(bytes);
  return Boolean(ole?.entries.some((entry) => entry.type === 2 && entry.name === 'WordDocument'));
}

function viewOf(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

function findPlcPcd(table: Uint8Array, fcClx: number, lcbClx: number): Uint8Array {
  const view = viewOf(table);
  let pos = fcClx;
  const end = Math.min(table.byteLength, fcClx + lcbClx);
  while (pos < end) {
    const clxt = table[pos];
    if (clxt === CLXT_PRC) {
      pos += 3 + view.getUint16(pos + 1, true);
    } else if (clxt === CLXT_PCDT) {
      const lcb = view.getUint32(pos + 1, true);
      return table.subarray(pos + 5, Math.min(end, pos + 5 + lcb));
    } else {
      break;
    }
  }
  throw new DocReadError('corrupt');
}

function readPieces(word: Uint8Array, plcPcd: Uint8Array, ccpLimit: number): string {
  const view = viewOf(plcPcd);
  const count = (plcPcd.byteLength - 4) / 12;
  if (!Number.isInteger(count) || count < 1) throw new DocReadError('corrupt');
  const parts: string[] = [];
  for (let i = 0; i < count; i += 1) {
    const cpStart = view.getUint32(i * 4, true);
    if (cpStart >= ccpLimit) break;
    const cpEnd = Math.min(view.getUint32((i + 1) * 4, true), ccpLimit);
    const fcRaw = view.getUint32((count + 1) * 4 + i * 8 + 2, true);
    const chars = cpEnd - cpStart;
    if ((fcRaw & FC_COMPRESSED) !== 0) {
      const fc = (fcRaw & ~FC_COMPRESSED) / 2;
      parts.push(cp1252.decode(word.subarray(fc, fc + chars)));
    } else {
      parts.push(utf16.decode(word.subarray(fcRaw, fcRaw + chars * 2)));
    }
  }
  return parts.join('');
}

/** Reads the main-document text of a Word 97-2003 (.doc) file through its piece table. */
export function readDocText(bytes: Uint8Array): { text: string; hasHeadersOrNotes: boolean } {
  const ole = parseOleDirectory(bytes);
  const word = ole && findOleStream(ole, 'WordDocument');
  if (!ole || !word || word.byteLength < 0x200) throw new DocReadError('notWord97');
  const view = viewOf(word);
  if (view.getUint16(0, true) !== FIB.ident || view.getUint16(2, true) < 0x00c1) throw new DocReadError('notWord97');
  const flags = view.getUint16(FIB.flagsOffset, true);
  if ((flags & FIB.encrypted) !== 0) throw new DocReadError('encrypted');
  const table = findOleStream(ole, (flags & FIB.whichTableStream) !== 0 ? '1Table' : '0Table');
  if (!table) throw new DocReadError('corrupt');
  const fcClx = view.getUint32(fcLcbOffset(FC_LCB.clx), true);
  const lcbClx = view.getUint32(fcLcbOffset(FC_LCB.clx) + 4, true);
  const ccpText = view.getUint32(FIB.ccpTextOffset, true);
  const subDocOffsets = [FIB.ccpFtnOffset, FIB.ccpHddOffset, FIB.ccpAtnOffset, FIB.ccpEdnOffset];
  const hasHeadersOrNotes = subDocOffsets.some((offset) => view.getUint32(offset, true) > 0);
  const text = readPieces(word, findPlcPcd(table, fcClx, lcbClx), ccpText);
  return { text, hasHeadersOrNotes };
}

/** Reads a .doc into plain paragraphs plus counts of what could not be carried over. */
export function readDoc(bytes: Uint8Array): DocReadResult {
  const { text, hasHeadersOrNotes } = readDocText(bytes);
  const { paragraphs, stats } = splitDocText(text);
  return { paragraphs, stats: { ...stats, hasHeadersOrNotes } };
}
