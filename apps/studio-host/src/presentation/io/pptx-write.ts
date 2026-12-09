import { escapeXml } from '../../core/docx/xml';
import { writeZipEntries } from '../../core/docx/zip';
import type { ImageElement, PresentationDeck, Slide, SlideElement } from '../model/slide-model';
import { buildChartXml } from './pptx-chart-xml';
import { slideMarkerXml } from './pptx-hop-ext';
import { browserImageRasterizer } from './pptx-image-raster';
import { type ImageRasterizer, type MediaExt, prepareImagePart } from './pptx-media';
import {
  buildAppPropsXml,
  buildContentTypesXml,
  buildCorePropsXml,
  buildNotesSlideXml,
  buildPresentationXml,
  buildRelsXml,
  buildThemeXml,
  hex6,
  STATIC_NOTES_MASTER_XML,
  STATIC_PRES_PROPS_XML,
  STATIC_SLIDE_LAYOUT_XML,
  STATIC_SLIDE_MASTER_XML,
  STATIC_TABLE_STYLES_XML,
  STATIC_VIEW_PROPS_XML,
  themeForDeck,
} from './pptx-parts-xml';
import { cssToDrawingMlAngle } from './pptx-write-fill';
import { serializeChartFrame, serializeImageElement, serializeShapeElement, serializeTextElement } from './pptx-write-shapes';
import { serializeTableElement } from './pptx-write-table';

export interface PptxWriteOptions {
  /** Draws SVG (and other non-native) pictures as PNG. Default: the browser canvas; without one such pictures are skipped. */
  rasterizeImage?: ImageRasterizer;
}

export interface PptxWriteReport {
  /** Pictures that could not be stored in the file (undecodable data, a format nothing can rasterize). */
  skippedImages: number;
}

interface MediaPart {
  name: string;
  ext: MediaExt;
}

interface PartRel {
  id: string;
  type: string;
  target: string;
}

type AddText = (path: string, text: string) => void;

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAX_RASTER_SIDE_PX = 2400;

/** `p:bg` of a slide that sets its own background (gradient or colour); nothing when it inherits the master's. */
function buildSlideBackgroundXml(slide: Slide): string {
  if (slide.bgGradient) {
    const g = slide.bgGradient;
    const stops = `<a:gs pos="0"><a:srgbClr val="${hex6(g.from, 'FFFFFF')}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex6(g.to, 'E2E8F0')}"/></a:gs>`;
    const fill = `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst><a:lin ang="${cssToDrawingMlAngle(g.angleDeg)}" scaled="0"/></a:gradFill>`;
    return `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`;
  }
  if (!slide.bg) return '';
  return `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${hex6(slide.bg, 'FFFFFF')}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
}

function buildTransitionXml(slide: Slide): string {
  if (slide.transition === 'fade' || slide.transition === 'morph') return '<p:transition spd="med"><p:fade/></p:transition>';
  if (slide.transition === 'push') return '<p:transition spd="med"><p:push dir="l"/></p:transition>';
  if (slide.transition === 'wipe') return '<p:transition spd="med"><p:wipe dir="r"/></p:transition>';
  if (slide.transition === 'zoom') return '<p:transition spd="med"><p:zoom dir="in"/></p:transition>';
  return '';
}

/** Media parts of the whole deck, written once per distinct picture; `skipped` counts the pictures that could not be stored. */
class MediaStore {
  readonly entries = new Map<string, Uint8Array>();
  readonly extensions = new Set<string>();
  skipped = 0;
  private readonly byUrl = new Map<string, MediaPart | null>();

  constructor(private readonly rasterize: ImageRasterizer | undefined) {}

  async partFor(el: ImageElement): Promise<MediaPart | null> {
    const known = this.byUrl.get(el.dataUrl);
    if (known !== undefined) return known;
    const side = (pt: number) => Math.min(MAX_RASTER_SIDE_PX, Math.max(1, Math.ceil(pt * 2)));
    const stored = await prepareImagePart(el.dataUrl, { widthPx: side(el.w), heightPx: side(el.h) }, this.rasterize);
    if (!stored) {
      this.skipped += 1;
      this.byUrl.set(el.dataUrl, null);
      return null;
    }
    const part = { name: `image${this.byUrl.size + 1}.${stored.ext}`, ext: stored.ext };
    this.entries.set(`ppt/media/${part.name}`, stored.bytes);
    this.extensions.add(stored.ext);
    this.byUrl.set(el.dataUrl, part);
    return part;
  }
}

interface ShapesBuild {
  xml: string;
  rels: PartRel[];
  charts: Array<[number, string]>;
}

async function buildShapes(slide: Slide, media: MediaStore, firstChart: number): Promise<ShapesBuild> {
  const rels: PartRel[] = [{ id: 'rId1', type: `${REL}/slideLayout`, target: '../slideLayouts/slideLayout1.xml' }];
  const charts: Array<[number, string]> = [];
  const mediaRel = new Map<string, string>();
  const parts: string[] = [];
  const sorted: SlideElement[] = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
  for (const [eIdx, el] of sorted.entries()) {
    const spId = eIdx + 2;
    if (el.kind === 'text') parts.push(serializeTextElement(el, spId));
    else if (el.kind === 'shape') parts.push(serializeShapeElement(el, spId));
    else if (el.kind === 'table') parts.push(serializeTableElement(el, spId));
    else if (el.kind === 'image') {
      const part = await media.partFor(el);
      if (!part) continue;
      let rId = mediaRel.get(part.name);
      if (!rId) {
        rId = `rId${rels.length + 1}`;
        mediaRel.set(part.name, rId);
        rels.push({ id: rId, type: `${REL}/image`, target: `../media/${part.name}` });
      }
      parts.push(serializeImageElement(el, spId, rId));
    } else {
      const chartNum = firstChart + charts.length;
      charts.push([chartNum, buildChartXml(el)]);
      const rId = `rId${rels.length + 1}`;
      rels.push({ id: rId, type: `${REL}/chart`, target: `../charts/chart${chartNum}.xml` });
      parts.push(serializeChartFrame(el, spId, rId));
    }
  }
  return { xml: parts.join(''), rels, charts };
}

function slideXml(slide: Slide, shapesXml: string): string {
  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    `<p:cSld name="${escapeXml(slide.title)}">${buildSlideBackgroundXml(slide)}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapesXml}</p:spTree></p:cSld>`,
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
    buildTransitionXml(slide),
    slideMarkerXml(slide),
    '</p:sld>',
  ].join('');
}

function addNotes(slide: Slide, slideNum: number, rels: PartRel[], addText: AddText): boolean {
  if (!slide.notes.trim()) return false;
  rels.push({ id: `rId${rels.length + 1}`, type: `${REL}/notesSlide`, target: `../notesSlides/notesSlide${slideNum}.xml` });
  addText(`ppt/notesSlides/notesSlide${slideNum}.xml`, buildNotesSlideXml(slide.notes));
  addText(`ppt/notesSlides/_rels/notesSlide${slideNum}.xml.rels`, buildRelsXml([
    { id: 'rId1', type: `${REL}/notesMaster`, target: '../notesMasters/notesMaster1.xml' },
    { id: 'rId2', type: `${REL}/slide`, target: `../slides/slide${slideNum}.xml` },
  ]));
  return true;
}

function addMasterParts(deck: PresentationDeck, hasNotesMaster: boolean, addText: AddText): void {
  if (hasNotesMaster) {
    addText('ppt/notesMasters/notesMaster1.xml', STATIC_NOTES_MASTER_XML);
    addText('ppt/notesMasters/_rels/notesMaster1.xml.rels', buildRelsXml([
      { id: 'rId1', type: `${REL}/theme`, target: '../theme/theme1.xml' },
    ]));
  }
  addText('ppt/theme/theme1.xml', buildThemeXml(themeForDeck(deck)));
  addText('ppt/slideMasters/slideMaster1.xml', STATIC_SLIDE_MASTER_XML);
  addText('ppt/slideMasters/_rels/slideMaster1.xml.rels', buildRelsXml([
    { id: 'rId1', type: `${REL}/slideLayout`, target: '../slideLayouts/slideLayout1.xml' },
    { id: 'rId2', type: `${REL}/theme`, target: '../theme/theme1.xml' },
  ]));
  addText('ppt/slideLayouts/slideLayout1.xml', STATIC_SLIDE_LAYOUT_XML);
  addText('ppt/slideLayouts/_rels/slideLayout1.xml.rels', buildRelsXml([
    { id: 'rId1', type: `${REL}/slideMaster`, target: '../slideMasters/slideMaster1.xml' },
  ]));
  addText('ppt/presProps.xml', STATIC_PRES_PROPS_XML);
  addText('ppt/viewProps.xml', STATIC_VIEW_PROPS_XML);
  addText('ppt/tableStyles.xml', STATIC_TABLE_STYLES_XML);
}

function addPackageParts(deck: PresentationDeck, hasNotesMaster: boolean, addText: AddText): void {
  const presRels: PartRel[] = [
    { id: 'rId1', type: `${REL}/slideMaster`, target: 'slideMasters/slideMaster1.xml' },
    { id: 'rId2', type: `${REL}/presProps`, target: 'presProps.xml' },
    { id: 'rId3', type: `${REL}/viewProps`, target: 'viewProps.xml' },
    { id: 'rId5', type: `${REL}/tableStyles`, target: 'tableStyles.xml' },
    ...(hasNotesMaster ? [{ id: 'rId6', type: `${REL}/notesMaster`, target: 'notesMasters/notesMaster1.xml' }] : []),
    ...deck.slides.map((_s, idx) => ({ id: `rId${idx + 10}`, type: `${REL}/slide`, target: `slides/slide${idx + 1}.xml` })),
  ];
  addText('ppt/presentation.xml', buildPresentationXml(deck, hasNotesMaster));
  addText('ppt/_rels/presentation.xml.rels', buildRelsXml(presRels));
  addText('docProps/core.xml', buildCorePropsXml(deck.title));
  addText('docProps/app.xml', buildAppPropsXml(deck.slides.length));
  addText('_rels/.rels', buildRelsXml([
    { id: 'rId1', type: `${REL}/officeDocument`, target: 'ppt/presentation.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
    { id: 'rId3', type: `${REL}/extended-properties`, target: 'docProps/app.xml' },
  ]));
}

/** The PPTX of `deck` and a report of what could not be stored (see `PptxWriteReport`). */
export async function writePptxWithReport(
  deck: PresentationDeck,
  options: PptxWriteOptions = {},
): Promise<{ bytes: Uint8Array; report: PptxWriteReport }> {
  const enc = new TextEncoder();
  const entries = new Map<string, Uint8Array>();
  const addText: AddText = (path, text) => entries.set(path, enc.encode(text));
  const media = new MediaStore(options.rasterizeImage ?? browserImageRasterizer);
  const notesIndices: number[] = [];
  let chartCount = 0;

  for (const [sIdx, slide] of deck.slides.entries()) {
    const slideNum = sIdx + 1;
    const built = await buildShapes(slide, media, chartCount + 1);
    for (const [num, chartXml] of built.charts) addText(`ppt/charts/chart${num}.xml`, chartXml);
    chartCount += built.charts.length;
    if (addNotes(slide, slideNum, built.rels, addText)) notesIndices.push(slideNum);
    addText(`ppt/slides/slide${slideNum}.xml`, slideXml(slide, built.xml));
    addText(`ppt/slides/_rels/slide${slideNum}.xml.rels`, buildRelsXml(built.rels));
  }
  for (const [name, data] of media.entries) entries.set(name, data);

  addMasterParts(deck, notesIndices.length > 0, addText);
  addPackageParts(deck, notesIndices.length > 0, addText);
  addText('[Content_Types].xml', buildContentTypesXml({
    slideCount: deck.slides.length,
    chartCount,
    notesSlideIndices: notesIndices,
    mediaExtensions: [...media.extensions],
  }));

  const bytes = await writeZipEntries(Array.from(entries, ([name, data]) => ({ name, data })));
  return { bytes, report: { skippedImages: media.skipped } };
}

export async function writePptxBytes(deck: PresentationDeck, options: PptxWriteOptions = {}): Promise<Uint8Array> {
  return (await writePptxWithReport(deck, options)).bytes;
}
