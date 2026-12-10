import { createSlideFromLayout, createTextElement, type PresentationDeck, type Slide, type TextParagraph } from '../model/slide-model';
import { t } from '../../hop-i18n';
import { getSlideTheme } from '../model/themes';
import { parseOleDirectory, readOleStream, readUtf16LeString } from '../../core/ole2';

export function hasPowerPointDocumentStream(bytes: Uint8Array): boolean {
  const ctx = parseOleDirectory(bytes);
  return Boolean(ctx?.entries.some((entry) => entry.name === 'PowerPoint Document'));
}

const PPT_RT_DOCUMENT = 0x03e8;
const PPT_RT_SLIDE = 0x03ee;
const PPT_RT_MAIN_MASTER = 0x03f8;
const PPT_RT_NOTES = 0x03f0;
const PPT_RT_HANDOUT = 0x0fc9;
const NON_SLIDE_CONTAINERS = new Set([PPT_RT_MAIN_MASTER, PPT_RT_NOTES, PPT_RT_HANDOUT]);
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
      if (NON_SLIDE_CONTAINERS.has(recType)) {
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
