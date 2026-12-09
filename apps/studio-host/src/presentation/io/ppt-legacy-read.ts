import { createSlideFromLayout, createTextElement, type PresentationDeck, type Slide, type TextParagraph } from '../model/slide-model';
import { t } from '../../hop-i18n';
import { getSlideTheme } from '../model/themes';

const OLE2_SIG = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN = 0xfffffffe;
const FREE_SECT = 0xffffffff;

interface OleDirectoryEntry {
  name: string;
  type: number;
  startSector: number;
  size: number;
}

interface OleContext {
  view: DataView;
  bytes: Uint8Array;
  sectorSize: number;
  miniSectorSize: number;
  miniCutoff: number;
  fat: number[];
  miniFat: number[];
  rootStream: Uint8Array;
  entries: OleDirectoryEntry[];
}

function readUtf16LeString(bytes: Uint8Array, offset: number, byteLen: number): string {
  const chars: string[] = [];
  const end = Math.min(bytes.byteLength, offset + byteLen);
  for (let i = offset; i + 1 < end; i += 2) {
    const code = bytes[i] | (bytes[i + 1] << 8);
    if (code === 0) break;
    chars.push(String.fromCharCode(code));
  }
  return chars.join('');
}

function sectorOffset(sector: number, sectorSize: number): number {
  return (sector + 1) * sectorSize;
}

function readChain(bytes: Uint8Array, fat: number[], startSector: number, sectorSize: number, maxBytes?: number): Uint8Array {
  const chunks: Uint8Array[] = [];
  const visited = new Set<number>();
  let cur = startSector;
  let total = 0;
  while (cur >= 0 && cur < fat.length && cur !== END_OF_CHAIN && cur !== FREE_SECT && !visited.has(cur)) {
    visited.add(cur);
    const off = sectorOffset(cur, sectorSize);
    if (off >= bytes.byteLength) break;
    const len = Math.min(sectorSize, bytes.byteLength - off);
    chunks.push(bytes.subarray(off, off + len));
    total += len;
    if (maxBytes !== undefined && total >= maxBytes) break;
    cur = fat[cur] ?? END_OF_CHAIN;
  }
  const finalLen = maxBytes !== undefined ? Math.min(total, maxBytes) : total;
  const out = new Uint8Array(finalLen);
  let pos = 0;
  for (const chunk of chunks) {
    const copyLen = Math.min(chunk.byteLength, finalLen - pos);
    if (copyLen <= 0) break;
    out.set(chunk.subarray(0, copyLen), pos);
    pos += copyLen;
  }
  return out;
}

function parseOleDirectory(bytes: Uint8Array): OleContext | null {
  if (bytes.byteLength < 512) return null;
  for (let i = 0; i < OLE2_SIG.length; i += 1) {
    if (bytes[i] !== OLE2_SIG[i]) return null;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(30, true);
  const miniShift = view.getUint16(32, true);
  if (sectorShift < 7 || sectorShift > 16) return null;
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << Math.max(4, Math.min(12, miniShift));
  const dirStart = view.getInt32(48, true);
  const miniCutoff = view.getUint32(56, true) || 4096;
  const miniFatStart = view.getInt32(60, true);
  const difatStart = view.getInt32(68, true);

  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i += 1) {
    const sec = view.getInt32(76 + i * 4, true);
    if (sec >= 0 && sec !== -1) fatSectors.push(sec);
  }
  let difatCur = difatStart;
  let guard = 0;
  while (difatCur >= 0 && guard < 128) {
    guard += 1;
    const off = sectorOffset(difatCur, sectorSize);
    if (off + sectorSize > bytes.byteLength) break;
    const entriesPerSec = (sectorSize - 4) >> 2;
    for (let i = 0; i < entriesPerSec; i += 1) {
      const sec = view.getInt32(off + i * 4, true);
      if (sec >= 0 && sec !== -1) fatSectors.push(sec);
    }
    difatCur = view.getInt32(off + sectorSize - 4, true);
  }

  const fat: number[] = [];
  for (const sec of fatSectors) {
    const off = sectorOffset(sec, sectorSize);
    if (off + sectorSize > bytes.byteLength) continue;
    for (let p = 0; p < sectorSize; p += 4) {
      fat.push(view.getUint32(off + p, true));
    }
  }

  const dirBytes = readChain(bytes, fat, dirStart, sectorSize);
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  const entries: OleDirectoryEntry[] = [];
  for (let off = 0; off + 128 <= dirBytes.byteLength; off += 128) {
    const nameLen = dirView.getUint16(off + 64, true);
    const type = dirBytes[off + 66];
    const startSector = dirView.getInt32(off + 116, true);
    const size = dirView.getUint32(off + 120, true);
    if (type === 0) continue;
    const name = readUtf16LeString(dirBytes, off, Math.min(64, nameLen));
    entries.push({ name, type, startSector, size });
  }

  const miniFat: number[] = [];
  if (miniFatStart >= 0) {
    const mfBytes = readChain(bytes, fat, miniFatStart, sectorSize);
    const mfView = new DataView(mfBytes.buffer, mfBytes.byteOffset, mfBytes.byteLength);
    for (let p = 0; p + 4 <= mfBytes.byteLength; p += 4) {
      miniFat.push(mfView.getUint32(p, true));
    }
  }

  const rootEntry = entries.find((e) => e.type === 5);
  const rootStream = rootEntry && rootEntry.startSector >= 0
    ? readChain(bytes, fat, rootEntry.startSector, sectorSize, rootEntry.size)
    : new Uint8Array();

  return { view, bytes, sectorSize, miniSectorSize, miniCutoff, fat, miniFat, rootStream, entries };
}

function readOleStream(ctx: OleContext, entry: OleDirectoryEntry): Uint8Array {
  if (entry.size <= 0 || entry.startSector < 0) return new Uint8Array();
  if (entry.size < ctx.miniCutoff && ctx.miniFat.length > 0 && ctx.rootStream.byteLength > 0) {
    const chunks: Uint8Array[] = [];
    const visited = new Set<number>();
    let cur = entry.startSector;
    let total = 0;
    while (cur >= 0 && cur < ctx.miniFat.length && cur !== END_OF_CHAIN && cur !== FREE_SECT && !visited.has(cur)) {
      visited.add(cur);
      const off = cur * ctx.miniSectorSize;
      if (off >= ctx.rootStream.byteLength) break;
      const len = Math.min(ctx.miniSectorSize, ctx.rootStream.byteLength - off);
      chunks.push(ctx.rootStream.subarray(off, off + len));
      total += len;
      if (total >= entry.size) break;
      cur = ctx.miniFat[cur] ?? END_OF_CHAIN;
    }
    const finalLen = Math.min(total, entry.size);
    const out = new Uint8Array(finalLen);
    let pos = 0;
    for (const chunk of chunks) {
      const copyLen = Math.min(chunk.byteLength, finalLen - pos);
      if (copyLen <= 0) break;
      out.set(chunk.subarray(0, copyLen), pos);
      pos += copyLen;
    }
    return out;
  }
  return readChain(ctx.bytes, ctx.fat, entry.startSector, ctx.sectorSize, entry.size);
}

export function hasPowerPointDocumentStream(bytes: Uint8Array): boolean {
  const ctx = parseOleDirectory(bytes);
  return Boolean(ctx?.entries.some((entry) => entry.name === 'PowerPoint Document'));
}

const PPT_RT_DOCUMENT = 0x03e8;
const PPT_RT_SLIDE = 0x03ee;
const PPT_RT_MAIN_MASTER = 0x03f8;
const PPT_RT_TEXT_CHARS_ATOM = 0x0fa0;
const PPT_RT_TEXT_BYTES_ATOM = 0x0fa8;

function cleanPptText(raw: string): string {
  return raw
    .replace(/\u000b/g, '\n')
    .replace(/\r\n?/g, '\n')
    .replace(/[\u0000-\u0008\u000c-\u001f]/g, '')
    .trim();
}

function collectTextsInRange(
  stream: Uint8Array,
  view: DataView,
  start: number,
  end: number,
  slideGroups: string[][],
  activeGroup: string[] | null,
  inMaster: boolean,
): void {
  let cursor = start;
  while (cursor + 8 <= end) {
    const verInst = view.getUint16(cursor, true);
    const ver = verInst & 0x0f;
    const recType = view.getUint16(cursor + 2, true);
    const recLen = view.getUint32(cursor + 4, true);
    const bodyStart = cursor + 8;
    const bodyEnd = Math.min(end, bodyStart + recLen);

    if (recLen > end - bodyStart && ver !== 0x0f) break;

    if (recType === PPT_RT_TEXT_CHARS_ATOM && !inMaster) {
      const chars: string[] = [];
      for (let p = bodyStart; p + 1 < bodyEnd; p += 2) {
        chars.push(String.fromCharCode(view.getUint16(p, true)));
      }
      const cleaned = cleanPptText(chars.join(''));
      if (cleaned) {
        if (activeGroup) activeGroup.push(cleaned);
        else {
          if (slideGroups.length === 0) slideGroups.push([]);
          slideGroups[slideGroups.length - 1].push(cleaned);
        }
      }
    } else if (recType === PPT_RT_TEXT_BYTES_ATOM && !inMaster) {
      let str = '';
      for (let p = bodyStart; p < bodyEnd; p += 1) {
        str += String.fromCharCode(stream[p]);
      }
      const cleaned = cleanPptText(str);
      if (cleaned) {
        if (activeGroup) activeGroup.push(cleaned);
        else {
          if (slideGroups.length === 0) slideGroups.push([]);
          slideGroups[slideGroups.length - 1].push(cleaned);
        }
      }
    } else if (ver === 0x0f) {
      if (recType === PPT_RT_MAIN_MASTER) {
        collectTextsInRange(stream, view, bodyStart, bodyEnd, slideGroups, activeGroup, true);
      } else if (recType === PPT_RT_SLIDE || recType === PPT_RT_DOCUMENT) {
        const group: string[] = [];
        if (recType === PPT_RT_SLIDE) slideGroups.push(group);
        collectTextsInRange(
          stream,
          view,
          bodyStart,
          bodyEnd,
          slideGroups,
          recType === PPT_RT_SLIDE ? group : activeGroup,
          inMaster,
        );
      } else {
        collectTextsInRange(stream, view, bodyStart, bodyEnd, slideGroups, activeGroup, inMaster);
      }
    }

    if (bodyEnd <= cursor) break;
    cursor = bodyEnd;
  }
}

export function readLegacyPptBytes(bytes: Uint8Array, fileName = 'presentation.ppt'): PresentationDeck {
  const ctx = parseOleDirectory(bytes);
  const pptEntry = ctx?.entries.find((e) => e.name === 'PowerPoint Document');
  if (!ctx || !pptEntry) {
    throw new Error('유효한 PPT(PowerPoint Document) 바이너리 스트림을 찾지 못했습니다.');
  }
  const stream = readOleStream(ctx, pptEntry);
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  const slideGroups: string[][] = [];
  collectTextsInRange(stream, view, 0, stream.byteLength, slideGroups, null, false);

  const nonEmptyGroups = slideGroups.filter((group) => group.length > 0);
  const theme = getSlideTheme('clean');
  const slides: Slide[] = nonEmptyGroups.length > 0
    ? nonEmptyGroups.map((texts, idx) => {
        const title = texts[0].split('\n')[0] || t('hop.brandingLeaks.importedSlideTitle', { n: idx + 1 });
        const bodyLines = texts.slice(1).flatMap((chunk) => chunk.split('\n').filter(Boolean));
        const bodyParagraphs: TextParagraph[] = bodyLines.map((line) => ({
          align: 'left',
          bullet: 'bullet',
          lineHeight: 1.25,
          runs: [{ text: line, fontSize: 18, fontFamily: '맑은 고딕', color: theme.bodyColor }],
        }));
        const elements = [
          createTextElement({
            x: 64, y: 40, w: 832, h: 64, zIndex: 1, name: t('hop.brandingLeaks.importedTitle'),
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: title, fontSize: 28, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
        ];
        if (bodyParagraphs.length > 0) {
          elements.push(
            createTextElement({
              x: 64, y: 124, w: 832, h: 360, zIndex: 2, name: t('hop.brandingLeaks.importedBody'),
              paragraphs: bodyParagraphs,
            }),
          );
        }
        return {
          id: `legacy-sld-${idx + 1}`,
          title: title.slice(0, 40),
          layout: bodyParagraphs.length > 0 ? 'title-content' : 'title',
          transition: 'fade',
          transitionMs: 350,
          notes: '',
          elements,
        };
      })
    : [createSlideFromLayout('title', theme, 'ko', 960, 540)];

  const stem = fileName.replace(/\.ppt$/i, '') || 'presentation';
  return {
    title: `${stem}.pptx`,
    aspectRatio: '16:9',
    slideWidthPt: 960,
    slideHeightPt: 540,
    themeId: theme.id,
    slides,
    activeSlideIndex: 0,
  };
}
