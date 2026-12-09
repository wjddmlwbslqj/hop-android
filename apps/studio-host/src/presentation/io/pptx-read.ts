import { getLocale } from '../../hop-i18n';
/**
 * PPTX bytes -> `PresentationDeck` (pure; the browser APIs used are `TextDecoder` and `btoa`).
 *
 * `readPptxWithReport` also says what could not be kept one-to-one (see `PptxImportReport`), so the caller can tell the
 * user once instead of silently showing a different deck. `readPptxBytes` is the deck alone.
 */
import { attr, childElements, firstChild, parseXml } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import {
  createSlideFromLayout,
  emuToPt,
  type PresentationDeck,
  type Slide,
  type SlideAspectRatio,
} from '../model/slide-model';
import { readDeckMarker } from './pptx-hop-ext';
import { emptyImportReport, type PptxImportReport, type ReadContext } from './pptx-read-context';
import {
  decodeUtf8,
  firstRelationshipTarget,
  readRelationships,
  REL_TYPE_NOTES_SLIDE,
  relationshipMap,
  type Relationship,
} from './pptx-read-package';
import { readSlide } from './pptx-read-slide';
import { deckTheme, PartCache, slideEnvironment } from './pptx-read-theme';

export type { PptxImportReport } from './pptx-read-context';

export interface PptxReadResult {
  deck: PresentationDeck;
  report: PptxImportReport;
}

const DEFAULT_WIDTH_EMU = 12192000;
const DEFAULT_HEIGHT_EMU = 6858000;

function numberAttr(node: Parameters<typeof attr>[0], name: string, fallback: number): number {
  const n = Number.parseFloat(attr(node, name) ?? '');
  return Number.isFinite(n) && n > 0 ? n : fallback;
}

/** Slide parts in presentation order; a file without a usable `p:sldIdLst` falls back to `slideN.xml` in numeric order. */
function slidePathsOf(presRoot: ReturnType<typeof parseXml>, presRels: readonly Relationship[], entries: Map<string, Uint8Array>): string[] {
  const byId = relationshipMap(presRels);
  const paths: string[] = [];
  for (const sldId of childElements(firstChild(presRoot, 'sldIdLst'), 'sldId')) {
    const rId = attr(sldId, 'r:id') ?? attr(sldId, 'id');
    const path = rId ? byId.get(rId) : undefined;
    if (path && entries.has(path)) paths.push(path);
  }
  if (paths.length > 0) return paths;
  const slideNumber = (key: string): number => Number(/slide(\d+)\.xml$/i.exec(key)?.[1] ?? 0);
  return [...entries.keys()]
    .filter((key) => /^ppt\/slides\/slide\d+\.xml$/i.test(key))
    .sort((a, b) => slideNumber(a) - slideNumber(b));
}

export async function readPptxWithReport(bytes: Uint8Array, fileName = 'presentation.pptx'): Promise<PptxReadResult> {
  const entries = await readZipEntries(bytes);
  const presBytes = entries.get('ppt/presentation.xml');
  if (!presBytes) throw new Error('ppt/presentation.xml을 찾을 수 없는 PPTX 파일입니다.');

  const presRoot = parseXml(decodeUtf8(presBytes));
  const presRels = readRelationships(entries, 'ppt/presentation.xml');
  const sldSz = firstChild(presRoot, 'sldSz');
  const slideWidthPt = Math.max(320, Math.round(emuToPt(numberAttr(sldSz, 'cx', DEFAULT_WIDTH_EMU))));
  const slideHeightPt = Math.max(240, Math.round(emuToPt(numberAttr(sldSz, 'cy', DEFAULT_HEIGHT_EMU))));
  const aspectRatio: SlideAspectRatio = Math.abs(slideWidthPt / slideHeightPt - 4 / 3) < 0.08 ? '4:3' : '16:9';

  const cache = new PartCache(entries);
  const { theme } = deckTheme(cache, presRels, readDeckMarker(presRoot).themeId);
  const report = emptyImportReport();

  const slides: Slide[] = slidePathsOf(presRoot, presRels, entries).map((slidePath, index) => {
    const root = parseXml(decodeUtf8(entries.get(slidePath)!));
    const slideRels = readRelationships(entries, slidePath);
    const env = slideEnvironment(cache, root, slideRels);
    const ctx: ReadContext = {
      entries,
      rels: relationshipMap(slideRels),
      scheme: env.scheme,
      theme,
      placeholderXfrm: env.placeholderXfrm,
      placeholderText: env.placeholderText,
      report,
    };
    return readSlide({ root, index, notesPath: firstRelationshipTarget(slideRels, REL_TYPE_NOTES_SLIDE) }, ctx, env.chain);
  });

  const deck: PresentationDeck = {
    title: fileName,
    aspectRatio,
    slideWidthPt,
    slideHeightPt,
    themeId: theme.id,
    slides: slides.length > 0 ? slides : [createSlideFromLayout('title', theme, getLocale(), slideWidthPt, slideHeightPt)],
    activeSlideIndex: 0,
  };
  return { deck, report };
}

export async function readPptxBytes(bytes: Uint8Array, fileName = 'presentation.pptx'): Promise<PresentationDeck> {
  return (await readPptxWithReport(bytes, fileName)).deck;
}
