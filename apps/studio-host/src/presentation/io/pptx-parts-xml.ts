import { CHART_PALETTE } from '../../charts/chart-palette';
import { escapeXml } from '../../core/docx/xml';
import { buildAppPropertiesXml } from '../../core/ooxml/app-properties';
import { type PresentationDeck, ptToEmu } from '../model/slide-model';
import { getSlideTheme, type SlideTheme } from '../model/themes';
import { deckMarkerXml } from './pptx-hop-ext';
import { MEDIA_CONTENT_TYPES, type MediaExt } from './pptx-media';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** `RRGGBB` of the shared chart palette entry (theme accent fallbacks and accent4-6). */
const paletteHex = (index: number): string => CHART_PALETTE[index].slice(1).toUpperCase();

export function hex6(color: string | undefined, fallback = '000000'): string {
  const clean = (color ?? '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : fallback;
}

export function buildRelsXml(rels: Array<{ id: string; type: string; target: string }>): string {
  const items = rels
    .map((r) => `<Relationship Id="${escapeXml(r.id)}" Type="${escapeXml(r.type)}" Target="${escapeXml(r.target)}"/>`)
    .join('');
  return `${XML_HEADER}<Relationships xmlns="${REL_NS}">${items}</Relationships>`;
}

export function buildContentTypesXml(opts: {
  slideCount: number;
  chartCount: number;
  notesSlideIndices: number[];
  mediaExtensions: string[];
}): string {
  const defaults = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    ...opts.mediaExtensions
      .filter((ext, idx, all): ext is MediaExt => Object.hasOwn(MEDIA_CONTENT_TYPES, ext) && all.indexOf(ext) === idx)
      .map((ext) => `<Default Extension="${ext}" ContentType="${MEDIA_CONTENT_TYPES[ext]}"/>`),
  ].join('');

  const overrides = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
    '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
    '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    ...Array.from({ length: opts.slideCount }, (_v, i) =>
      `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`),
    ...Array.from({ length: opts.chartCount }, (_v, i) =>
      `<Override PartName="/ppt/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`),
    ...(opts.notesSlideIndices.length > 0
      ? [
          '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
          ...opts.notesSlideIndices.map((n) =>
            `<Override PartName="/ppt/notesSlides/notesSlide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`),
        ]
      : []),
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
  ].join('');

  return `${XML_HEADER}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${overrides}</Types>`;
}

export function buildPresentationXml(deck: PresentationDeck, hasNotesMaster: boolean): string {
  const sldIds = deck.slides
    .map((_s, idx) => `<p:sldId id="${256 + idx}" r:id="rId${idx + 10}"/>`)
    .join('');
  const cx = ptToEmu(deck.slideWidthPt);
  const cy = ptToEmu(deck.slideHeightPt);
  const sizeType = deck.aspectRatio === '4:3' ? 'screen4x3' : 'screen16x9';
  const notesMasterXml = hasNotesMaster
    ? '<p:notesMasterIdLst><p:notesMasterId r:id="rId6"/></p:notesMasterIdLst>'
    : '';
  return [
    XML_HEADER,
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">',
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>',
    notesMasterXml,
    `<p:sldIdLst>${sldIds}</p:sldIdLst>`,
    `<p:sldSz cx="${cx}" cy="${cy}" type="${sizeType}"/>`,
    '<p:notesSz cx="6858000" cy="9144000"/>',
    '<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr></p:defaultTextStyle>',
    deckMarkerXml(getSlideTheme(deck.themeId).id),
    '</p:presentation>',
  ].join('');
}

export function buildThemeXml(theme: SlideTheme): string {
  return [
    XML_HEADER,
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXml(theme.nameEn)}">`,
    '<a:themeElements>',
    '<a:clrScheme name="HOP">',
    `<a:dk1><a:srgbClr val="${hex6(theme.titleColor, '0F172A')}"/></a:dk1>`,
    `<a:lt1><a:srgbClr val="${hex6(theme.bg, 'FFFFFF')}"/></a:lt1>`,
    `<a:dk2><a:srgbClr val="${hex6(theme.bodyColor, '334155')}"/></a:dk2>`,
    `<a:lt2><a:srgbClr val="${hex6(theme.surface, 'F8FAFC')}"/></a:lt2>`,
    `<a:accent1><a:srgbClr val="${hex6(theme.accent1, paletteHex(0))}"/></a:accent1>`,
    `<a:accent2><a:srgbClr val="${hex6(theme.accent2, paletteHex(1))}"/></a:accent2>`,
    `<a:accent3><a:srgbClr val="${hex6(theme.accent3, paletteHex(2))}"/></a:accent3>`,
    `<a:accent4><a:srgbClr val="${paletteHex(3)}"/></a:accent4>`,
    `<a:accent5><a:srgbClr val="${paletteHex(4)}"/></a:accent5>`,
    `<a:accent6><a:srgbClr val="${paletteHex(5)}"/></a:accent6>`,
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>',
    '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>',
    '</a:clrScheme>',
    '<a:fontScheme name="HOP"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:minorFont></a:fontScheme>',
    '<a:fmtScheme name="HOP"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>',
    '</a:themeElements>',
    '<a:objectDefaults/><a:extraClrSchemeLst/>',
    '</a:theme>',
  ].join('');
}

export const STATIC_SLIDE_MASTER_XML = `${XML_HEADER}<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="lt1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`;
export const STATIC_SLIDE_LAYOUT_XML = `${XML_HEADER}<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
// The root elements are `p:presentationPr` / `p:viewPr` (ISO 29500-4 pml.xsd); the part NAMES are presProps / viewProps.
export const STATIC_PRES_PROPS_XML = `${XML_HEADER}<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`;
export const STATIC_VIEW_PROPS_XML = `${XML_HEADER}<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr></p:viewPr>`;
export const STATIC_TABLE_STYLES_XML = `${XML_HEADER}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;
export const STATIC_NOTES_MASTER_XML = `${XML_HEADER}<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:notesMaster>`;

export function buildNotesSlideXml(notesText: string): string {
  const paras = notesText
    .split(/\r?\n/)
    .map((line) => `<a:p><a:r><a:rPr lang="ko-KR" sz="1200"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`)
    .join('');
  return [
    XML_HEADER,
    '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>',
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>',
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras || '<a:p/>'}</p:txBody></p:sp>`,
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>',
  ].join('');
}

export function buildCorePropsXml(title: string): string {
  const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
  return [
    XML_HEADER,
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    `<dc:title>${escapeXml(title)}</dc:title>`,
    '<dc:creator>HOP Slides</dc:creator>',
    '<cp:lastModifiedBy>HOP Slides</cp:lastModifiedBy>',
    `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>`,
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>`,
    '</cp:coreProperties>',
  ].join('');
}

export function buildAppPropsXml(slideCount: number): string {
  return buildAppPropertiesXml({ slides: slideCount });
}

export function themeForDeck(deck: PresentationDeck): SlideTheme {
  return getSlideTheme(deck.themeId);
}
