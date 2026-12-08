import { escapeXml } from '../../core/docx/xml';
import { writeZipEntries } from '../../core/docx/zip';
import {
  type ImageElement,
  type PresentationDeck,
  ptToEmu,
  type ShapeElement,
  type ShapePreset,
  type Slide,
  type SlideElement,
  type TableElement,
  type TextElement,
  type TextParagraph,
} from '../model/slide-model';
import { buildChartXml } from './pptx-chart-xml';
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

const PRST_MAP: Record<ShapePreset, string> = {
  rect: 'rect',
  roundRect: 'roundRect',
  ellipse: 'ellipse',
  triangle: 'triangle',
  diamond: 'diamond',
  rightArrow: 'rightArrow',
  leftArrow: 'leftArrow',
  upArrow: 'upArrow',
  downArrow: 'downArrow',
  star5: 'star5',
  callout: 'wedgeRoundRectCallout',
  line: 'line',
  arrowLine: 'line',
};

const ALGN_MAP = { left: 'l', center: 'ctr', right: 'r' } as const;
const ANCHOR_MAP = { top: 't', middle: 'ctr', bottom: 'b' } as const;

function decodeDataUrl(dataUrl: string): { ext: string; bytes: Uint8Array } | null {
  const match = /^data:image\/([a-zA-Z0-9+.-]+);base64,(.+)$/.exec(dataUrl.trim());
  if (!match) return null;
  const rawExt = match[1].toLowerCase().replace('svg+xml', 'png');
  const ext = rawExt === 'jpg' ? 'jpeg' : rawExt;
  const bin = atob(match[2]);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return { ext, bytes };
}

function serializeParagraphs(paragraphs: TextParagraph[], defaultFont = '맑은 고딕', defaultColor = '1E293B'): string {
  if (paragraphs.length === 0) return '<a:p><a:endParaRPr lang="ko-KR"/></a:p>';
  return paragraphs.map((p) => {
    const algn = p.align ? ` algn="${ALGN_MAP[p.align]}"` : '';
    const spc = p.lineHeight ? `<a:lnSpc><a:spcPct val="${Math.round(p.lineHeight * 100000)}"/></a:lnSpc>` : '';
    const bulletXml = p.bullet === 'bullet'
      ? '<a:buFont typeface="맑은 고딕"/><a:buChar char="•"/>'
      : p.bullet === 'number'
        ? '<a:buAutoNum type="arabicPeriod"/>'
        : '<a:buNone/>';
    const pPr = `<a:pPr${algn}>${spc}${bulletXml}</a:pPr>`;
    const runsXml = p.runs.map((r) => {
      const sz = Math.round((r.fontSize ?? 16) * 100);
      const attrs = [
        'lang="ko-KR"',
        `sz="${sz}"`,
        r.bold ? 'b="1"' : '',
        r.italic ? 'i="1"' : '',
        r.underline ? 'u="sng"' : '',
        r.strikethrough ? 'strike="sngStrike"' : '',
      ].filter(Boolean).join(' ');
      const ff = r.fontFamily || defaultFont;
      const color = hex6(r.color, defaultColor);
      return `<a:r><a:rPr ${attrs}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="${escapeXml(ff)}"/><a:ea typeface="${escapeXml(ff)}"/></a:rPr><a:t>${escapeXml(r.text)}</a:t></a:r>`;
    }).join('');
    return `<a:p>${pPr}${runsXml || '<a:endParaRPr lang="ko-KR"/>'}</a:p>`;
  }).join('');
}

function xfrmXml(el: SlideElement): string {
  const rot = el.rotation ? ` rot="${Math.round(el.rotation * 60000)}"` : '';
  return `<a:xfrm${rot}><a:off x="${ptToEmu(el.x)}" y="${ptToEmu(el.y)}"/><a:ext cx="${Math.max(12700, ptToEmu(el.w))}" cy="${Math.max(12700, ptToEmu(el.h))}"/></a:xfrm>`;
}

function serializeTextElement(el: TextElement, spId: number): string {
  const fillXml = el.fill && el.fill !== 'none'
    ? `<a:solidFill><a:srgbClr val="${hex6(el.fill, 'FFFFFF')}"/></a:solidFill>`
    : '<a:noFill/>';
  const strokeXml = el.stroke && el.stroke !== 'none' && (el.strokeWidth ?? 0) > 0
    ? `<a:ln w="${Math.round((el.strokeWidth ?? 1) * 12700)}"><a:solidFill><a:srgbClr val="${hex6(el.stroke, 'CBD5E1')}"/></a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  const anchor = ANCHOR_MAP[el.verticalAlign] ?? 't';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${spId}" name="${escapeXml(el.name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}${strokeXml}</p:spPr><p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${serializeParagraphs(el.paragraphs)}</p:txBody></p:sp>`;
}

function serializeShapeElement(el: ShapeElement, spId: number): string {
  if (el.preset === 'line' || el.preset === 'arrowLine') {
    const tail = el.preset === 'arrowLine' ? '<a:tailEnd type="triangle"/>' : '';
    const lnW = Math.round(Math.max(1, el.strokeWidth) * 12700);
    return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${spId}" name="${escapeXml(el.name)}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrmXml(el)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${lnW}"><a:solidFill><a:srgbClr val="${hex6(el.stroke, '2563EB')}"/></a:solidFill>${tail}</a:ln></p:spPr></p:cxnSp>`;
  }
  const fillXml = el.fillGradient
    ? `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex6(el.fillGradient.from, '2563EB')}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex6(el.fillGradient.to, '1E40AF')}"/></a:gs></a:gsLst><a:lin ang="${Math.round(el.fillGradient.angleDeg * 60000)}" scaled="1"/></a:gradFill>`
    : el.fill === 'none'
      ? '<a:noFill/>'
      : `<a:solidFill><a:srgbClr val="${hex6(el.fill, '2563EB')}"/></a:solidFill>`;
  const strokeXml = el.stroke && el.stroke !== 'none' && el.strokeWidth > 0
    ? `<a:ln w="${Math.round(el.strokeWidth * 12700)}"><a:solidFill><a:srgbClr val="${hex6(el.stroke, '1E3A8A')}"/></a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>';
  const effectXml = el.shadow
    ? '<a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="2700000"><a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr></a:outerShdw></a:effectLst>'
    : '';
  const anchor = ANCHOR_MAP[el.verticalAlign] ?? 'ctr';
  const txBody = el.paragraphs.length > 0
    ? `<p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${serializeParagraphs(el.paragraphs, '맑은 고딕', 'FFFFFF')}</p:txBody>`
    : '<p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/><a:p/></p:txBody>';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${spId}" name="${escapeXml(el.name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml(el)}<a:prstGeom prst="${PRST_MAP[el.preset]}"><a:avLst/></a:prstGeom>${fillXml}${strokeXml}${effectXml}</p:spPr>${txBody}</p:sp>`;
}

function serializeImageElement(el: ImageElement, spId: number, rId: string): string {
  return `<p:pic><p:nvPicPr><p:cNvPr id="${spId}" name="${escapeXml(el.alt || el.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrmXml(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

function serializeTableElement(el: TableElement, spId: number): string {
  const colsXml = el.colWidths
    .map((w) => `<a:gridCol w="${Math.max(127000, ptToEmu(w))}"/>`)
    .join('');
  const borderHex = hex6(el.borderColor, 'CBD5E1');
  const rowsXml = el.rows.map((row) => {
    const hEmu = Math.max(254000, ptToEmu(row.height ?? 42));
    const cellsXml = row.cells.map((cell) => {
      const algn = cell.align ? ALGN_MAP[cell.align] : 'ctr';
      const fillXml = cell.fill ? `<a:solidFill><a:srgbClr val="${hex6(cell.fill, 'FFFFFF')}"/></a:solidFill>` : '<a:noFill/>';
      const borders = ['lnL', 'lnR', 'lnT', 'lnB']
        .map((ln) => `<a:${ln} w="12700"><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:${ln}>`)
        .join('');
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="ko-KR" sz="1200"${cell.bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${hex6(cell.color, '1E293B')}"/></a:solidFill><a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/></a:rPr><a:t>${escapeXml(cell.text)}</a:t></a:r></a:p></a:txBody><a:tcPr anchor="ctr">${borders}${fillXml}</a:tcPr></a:tc>`;
    }).join('');
    return `<a:tr h="${hEmu}">${cellsXml}</a:tr>`;
  }).join('');
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${spId}" name="${escapeXml(el.name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${ptToEmu(el.x)}" y="${ptToEmu(el.y)}"/><a:ext cx="${Math.max(12700, ptToEmu(el.w))}" cy="${Math.max(12700, ptToEmu(el.h))}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${colsXml}</a:tblGrid>${rowsXml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

function serializeChartFrame(el: SlideElement, spId: number, rId: string): string {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${spId}" name="${escapeXml(el.name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${ptToEmu(el.x)}" y="${ptToEmu(el.y)}"/><a:ext cx="${Math.max(12700, ptToEmu(el.w))}" cy="${Math.max(12700, ptToEmu(el.h))}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;
}

function buildSlideBackgroundXml(slide: Slide, themeBg: string): string {
  if (slide.bgGradient) {
    return `<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex6(slide.bgGradient.from, 'FFFFFF')}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex6(slide.bgGradient.to, 'E2E8F0')}"/></a:gs></a:gsLst><a:lin ang="${Math.round(slide.bgGradient.angleDeg * 60000)}" scaled="1"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`;
  }
  const color = hex6(slide.bg ?? themeBg, 'FFFFFF');
  return `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
}

function buildTransitionXml(slide: Slide): string {
  if (slide.transition === 'fade' || slide.transition === 'morph') return '<p:transition spd="med"><p:fade/></p:transition>';
  if (slide.transition === 'push') return '<p:transition spd="med"><p:push dir="l"/></p:transition>';
  if (slide.transition === 'wipe') return '<p:transition spd="med"><p:wipe dir="r"/></p:transition>';
  if (slide.transition === 'zoom') return '<p:transition spd="med"><p:zoom dir="in"/></p:transition>';
  return '';
}

export async function writePptxBytes(deck: PresentationDeck): Promise<Uint8Array> {
  const theme = themeForDeck(deck);
  const enc = new TextEncoder();
  const entries = new Map<string, Uint8Array>();
  const addText = (path: string, text: string) => entries.set(path, enc.encode(text));

  let chartIdx = 0;
  let mediaIdx = 0;
  const mediaExts = new Set<string>();
  const notesIndices: number[] = [];

  deck.slides.forEach((slide, sIdx) => {
    const slideNum = sIdx + 1;
    const rels: Array<{ id: string; type: string; target: string }> = [
      { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout', target: '../slideLayouts/slideLayout1.xml' },
    ];
    let nextRelNum = 2;

    const sorted = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
    const shapesXml = sorted.map((el, eIdx) => {
      const spId = eIdx + 2;
      if (el.kind === 'text') return serializeTextElement(el, spId);
      if (el.kind === 'shape') return serializeShapeElement(el, spId);
      if (el.kind === 'table') return serializeTableElement(el, spId);
      if (el.kind === 'image') {
        const decoded = decodeDataUrl(el.dataUrl);
        if (!decoded) return '';
        mediaIdx += 1;
        mediaExts.add(decoded.ext);
        const mediaName = `image${mediaIdx}.${decoded.ext}`;
        entries.set(`ppt/media/${mediaName}`, decoded.bytes);
        const rId = `rId${nextRelNum++}`;
        rels.push({ id: rId, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: `../media/${mediaName}` });
        return serializeImageElement(el, spId, rId);
      }
      chartIdx += 1;
      addText(`ppt/charts/chart${chartIdx}.xml`, buildChartXml(el));
      const rId = `rId${nextRelNum++}`;
      rels.push({ id: rId, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', target: `../charts/chart${chartIdx}.xml` });
      return serializeChartFrame(el, spId, rId);
    }).join('');

    if (slide.notes.trim()) {
      notesIndices.push(slideNum);
      const rId = `rId${nextRelNum++}`;
      rels.push({ id: rId, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide', target: `../notesSlides/notesSlide${slideNum}.xml` });
      addText(`ppt/notesSlides/notesSlide${slideNum}.xml`, buildNotesSlideXml(slide.notes));
      addText(`ppt/notesSlides/_rels/notesSlide${slideNum}.xml.rels`, buildRelsXml([
        { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster', target: '../notesMasters/notesMaster1.xml' },
        { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide', target: `../slides/slide${slideNum}.xml` },
      ]));
    }

    const slideXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">',
      `<p:cSld name="${escapeXml(slide.title)}">${buildSlideBackgroundXml(slide, theme.bg)}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapesXml}</p:spTree></p:cSld>`,
      '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
      buildTransitionXml(slide),
      '</p:sld>',
    ].join('');
    addText(`ppt/slides/slide${slideNum}.xml`, slideXml);
    addText(`ppt/slides/_rels/slide${slideNum}.xml.rels`, buildRelsXml(rels));
  });

  const hasNotesMaster = notesIndices.length > 0;
  if (hasNotesMaster) {
    addText('ppt/notesMasters/notesMaster1.xml', STATIC_NOTES_MASTER_XML);
    addText('ppt/notesMasters/_rels/notesMaster1.xml.rels', buildRelsXml([
      { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme', target: '../theme/theme1.xml' },
    ]));
  }

  addText('ppt/theme/theme1.xml', buildThemeXml(theme));
  addText('ppt/slideMasters/slideMaster1.xml', STATIC_SLIDE_MASTER_XML);
  addText('ppt/slideMasters/_rels/slideMaster1.xml.rels', buildRelsXml([
    { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout', target: '../slideLayouts/slideLayout1.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme', target: '../theme/theme1.xml' },
  ]));
  addText('ppt/slideLayouts/slideLayout1.xml', STATIC_SLIDE_LAYOUT_XML);
  addText('ppt/slideLayouts/_rels/slideLayout1.xml.rels', buildRelsXml([
    { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster', target: '../slideMasters/slideMaster1.xml' },
  ]));
  addText('ppt/presProps.xml', STATIC_PRES_PROPS_XML);
  addText('ppt/viewProps.xml', STATIC_VIEW_PROPS_XML);
  addText('ppt/tableStyles.xml', STATIC_TABLE_STYLES_XML);

  const presRels = [
    { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster', target: 'slideMasters/slideMaster1.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps', target: 'presProps.xml' },
    { id: 'rId3', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps', target: 'viewProps.xml' },
    { id: 'rId5', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles', target: 'tableStyles.xml' },
    ...(hasNotesMaster ? [{ id: 'rId6', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster', target: 'notesMasters/notesMaster1.xml' }] : []),
    ...deck.slides.map((_s, idx) => ({
      id: `rId${idx + 10}`,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
      target: `slides/slide${idx + 1}.xml`,
    })),
  ];
  addText('ppt/presentation.xml', buildPresentationXml(deck, hasNotesMaster));
  addText('ppt/_rels/presentation.xml.rels', buildRelsXml(presRels));
  addText('docProps/core.xml', buildCorePropsXml(deck.title));
  addText('docProps/app.xml', buildAppPropsXml(deck.slides.length));
  addText('_rels/.rels', buildRelsXml([
    { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', target: 'ppt/presentation.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
    { id: 'rId3', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties', target: 'docProps/app.xml' },
  ]));
  addText('[Content_Types].xml', buildContentTypesXml({
    slideCount: deck.slides.length,
    chartCount: chartIdx,
    notesSlideIndices: notesIndices,
    mediaExtensions: [...mediaExts],
  }));

  return writeZipEntries(Array.from(entries, ([name, data]) => ({ name, data })));
}
