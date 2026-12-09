import { buildAppPropertiesXml } from '../ooxml/app-properties';
import { escapeXml, stripIllegalXmlChars } from './xml';
import { writeZipEntries, type ZipEntryInput } from './zip';
import { EMU_PER_HWP, TWIP_TO_HWP, imageExtensionFromTarget } from './docx-model';
import {
  normalizeSixHexUpper,
  parseJsonValue,
  serializeCellRuns,
  serializeParagraphRuns,
  type PictureSlot,
} from './docx-export-runs';

export interface DocxExportWasm {
  doc?: DocxExportNativeDoc;
  pageCount: number;
  getSectionCount(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  getTextRange(sec: number, para: number, start: number, count: number): string;
  getCharShapeRuns(sec: number, para: number, start: number, end: number): unknown;
  getCharPropertiesAt(sec: number, para: number, offset: number): unknown;
  getParaPropertiesAt(sec: number, para: number): unknown;
  getParaShapeSet?(listId: number, paraInList: number): unknown;
  getPageDef(sec: number): unknown;
  getPageControlLayout(page: number): unknown;
  getPageCaretStarts?(): unknown;
  getControlTextPositions?(sec: number, para: number): unknown;
  getPictureProperties(sec: number, para: number, ci: number): unknown;
  getControlImageData(sec: number, para: number, cellPathJson: string, ci: number): Uint8Array;
  getControlImageMime(sec: number, para: number, cellPathJson: string, ci: number): string;
  getTableCellBboxes(sec: number, para: number, ci: number): unknown;
  getCellProperties?(sec: number, para: number, ci: number, cellIdx: number): unknown;
  getCellParagraphCount(sec: number, para: number, ci: number, cellIdx: number): number;
  getCellParagraphLength(sec: number, para: number, ci: number, cellIdx: number, cellPara: number): number;
  getTextInCell(sec: number, para: number, ci: number, cellIdx: number, cellPara: number, start: number, count: number): string;
  getCellParaPropertiesAt?(sec: number, para: number, ci: number, cellIdx: number, cellPara: number): unknown;
  getCellCharPropertiesAt?(sec: number, para: number, ci: number, cellIdx: number, cellPara: number, offset: number): unknown;
}

type DocxExportNativeDoc = DocxExportWasm;

interface MediaAsset {
  rId: string;
  fileName: string;
  ext: string;
  bytes: Uint8Array;
}

interface LayoutControl {
  type: string;
  secIdx?: number;
  paraIdx?: number;
  controlIdx?: number;
  cellPath?: unknown[];
  headerFooter?: unknown;
}

interface DocxExportState {
  usesNumbering: boolean;
}

function sourceDocOf(wasm: DocxExportWasm): DocxExportNativeDoc {
  const candidate = wasm as unknown as {
    borrowDocumentHandle?: () => DocxExportNativeDoc | null;
    doc?: DocxExportNativeDoc;
  };
  return candidate.borrowDocumentHandle?.() ?? candidate.doc ?? wasm;
}

function ooxmlAlignment(val: unknown): string | null {
  const lower = String(val ?? '').toLowerCase();
  if (lower === 'center') return 'center';
  if (lower === 'right') return 'right';
  if (lower === 'justify' || lower === 'distribute' || lower === 'split') return 'both';
  if (lower === 'left') return 'left';
  return null;
}

function serializeParaProps(
  props: Record<string, unknown>,
  shapeSet: Record<string, unknown> | null,
  forcePageBreakBefore: boolean,
  exportState: DocxExportState,
): string {
  // ECMA-376 CT_PPrBase element order:
  // keepNext -> keepLines -> pageBreakBefore -> widowControl -> numPr -> shd -> spacing -> ind -> jc
  const parts: string[] = [];
  if (props.keepWithNext === true) parts.push('<w:keepNext/>');
  if (props.keepLines === true) parts.push('<w:keepLines/>');
  if (forcePageBreakBefore || props.pageBreakBefore === true || Number(shapeSet?.PagebreakBefore ?? 0) === 1) {
    parts.push('<w:pageBreakBefore/>');
  }
  if (props.widowOrphan === true) parts.push('<w:widowControl/>');

  const headType = String(props.headType ?? '');
  if (headType === 'Bullet' || headType === 'Number' || headType === 'Outline') {
    const ilvl = Math.max(0, Math.min(6, Math.trunc(Number(props.paraLevel ?? 0) || 0)));
    const numId = headType === 'Bullet' ? 1 : 2;
    parts.push(`<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`);
    exportState.usesNumbering = true;
  }

  const paraFill = normalizeSixHexUpper(props.fillColor);
  if (props.fillType === 'solid' && paraFill && paraFill !== 'FFFFFF') {
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${paraFill}"/>`);
  }

  const beforeHu = shapeSet ? Number(shapeSet.PrevSpacing ?? 0) : Math.round(Number(props.spacingBefore ?? 0) * 75);
  const afterHu = shapeSet ? Number(shapeSet.NextSpacing ?? 0) : Math.round(Number(props.spacingAfter ?? 0) * 75);
  const linePct = Number(props.lineSpacing ?? 0);
  const spacingAttrs: string[] = [];
  if (beforeHu > 0) spacingAttrs.push(`w:before="${Math.round(beforeHu / TWIP_TO_HWP)}"`);
  if (afterHu > 0) spacingAttrs.push(`w:after="${Math.round(afterHu / TWIP_TO_HWP)}"`);
  if (linePct > 0) spacingAttrs.push(`w:line="${Math.round((linePct * 240) / 100)}" w:lineRule="auto"`);
  if (spacingAttrs.length > 0) parts.push(`<w:spacing ${spacingAttrs.join(' ')}/>`);

  const leftHu = shapeSet ? Math.round(Number(shapeSet.LeftMargin ?? 0) / 2) : Math.round(Number(props.marginLeft ?? 0) * 75);
  const rightHu = shapeSet ? Math.round(Number(shapeSet.RightMargin ?? 0) / 2) : Math.round(Number(props.marginRight ?? 0) * 75);
  const indentHu = shapeSet ? Math.round(Number(shapeSet.Indentation ?? 0) / 2) : Math.round(Number(props.indent ?? 0) * 75);
  const indAttrs: string[] = [];
  if (leftHu > 0) indAttrs.push(`w:left="${Math.round(leftHu / TWIP_TO_HWP)}"`);
  if (rightHu > 0) indAttrs.push(`w:right="${Math.round(rightHu / TWIP_TO_HWP)}"`);
  if (indentHu > 0) indAttrs.push(`w:firstLine="${Math.round(indentHu / TWIP_TO_HWP)}"`);
  else if (indentHu < 0) indAttrs.push(`w:hanging="${Math.round(-indentHu / TWIP_TO_HWP)}"`);
  if (indAttrs.length > 0) parts.push(`<w:ind ${indAttrs.join(' ')}/>`);

  const jc = ooxmlAlignment(props.alignment);
  if (jc) parts.push(`<w:jc w:val="${jc}"/>`);

  return parts.length > 0 ? `<w:pPr>${parts.join('')}</w:pPr>` : '';
}

/** Attribute-safe text: newlines survive XML attribute-value normalisation only as character references. */
function escapeAttribute(text: string): string {
  return escapeXml(text.replace(/\r\n?/g, '\n')).replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
}

/**
 * `description` is the picture's alt text. HOP stores the re-edit spec of slide/diagram/chart images
 * there (graphic-spec-codec), so it must reach `wp:docPr@descr`, which the importer reads back.
 */
function serializeImageRun(
  asset: MediaAsset,
  widthHu: number,
  heightHu: number,
  docPrId: number,
  description = '',
): string {
  const cx = Math.max(91440, Math.round(widthHu * EMU_PER_HWP));
  const cy = Math.max(91440, Math.round(heightHu * EMU_PER_HWP));
  const descr = description ? ` descr="${escapeAttribute(description)}"` : '';
  return [
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">',
    `<wp:extent cx="${cx}" cy="${cy}"/>`,
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
    `<wp:docPr id="${docPrId}" name="${escapeXml(asset.fileName)}"${descr}/>`,
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>',
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXml(asset.fileName)}"${descr}/><pic:cNvPicPr/></pic:nvPicPr>`,
    `<pic:blipFill><a:blip r:embed="${asset.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`,
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`,
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
  ].join('');
}

function serializeTable(
  doc: DocxExportNativeDoc,
  sec: number,
  para: number,
  ci: number,
  contentWidthTwips: number,
  exportState: DocxExportState,
): string {
  const bboxes = parseJsonValue<Array<{
    cellIdx: number; row: number; col: number; rowSpan?: number; colSpan?: number;
  }>>(doc.getTableCellBboxes(sec, para, ci), []);
  if (bboxes.length === 0) return '';

  const maxRow = Math.max(...bboxes.map((b) => b.row + (b.rowSpan ?? 1) - 1));
  const maxCol = Math.max(...bboxes.map((b) => b.col + (b.colSpan ?? 1) - 1));
  const colCount = maxCol + 1;
  const grid = Array.from({ length: maxRow + 1 }, () =>
    Array<{ origin: boolean; cellIdx: number; rowSpan: number; colSpan: number; vMerge?: 'restart' | 'continue' } | null>(
      colCount,
    ).fill(null),
  );

  const cellPropsByIdx = new Map<number, {
    width?: number;
    fillType?: string;
    fillColor?: string;
    verticalAlign?: number;
    isHeader?: boolean;
  }>();

  for (const box of bboxes) {
    if (!cellPropsByIdx.has(box.cellIdx)) {
      cellPropsByIdx.set(
        box.cellIdx,
        parseJsonValue(doc.getCellProperties?.(sec, para, ci, box.cellIdx), {}),
      );
    }
    const rSpan = box.rowSpan ?? 1;
    const cSpan = box.colSpan ?? 1;
    for (let r = box.row; r < box.row + rSpan; r += 1) {
      for (let c = box.col; c < box.col + cSpan; c += 1) {
        if (c > box.col) continue;
        grid[r][c] = {
          origin: r === box.row,
          cellIdx: box.cellIdx,
          rowSpan: rSpan,
          colSpan: cSpan,
          vMerge: rSpan > 1 ? (r === box.row ? 'restart' : 'continue') : undefined,
        };
      }
    }
  }

  const rawColWidths = new Array<number>(colCount).fill(0);
  for (const box of bboxes) {
    if ((box.colSpan ?? 1) !== 1 || rawColWidths[box.col] > 0) continue;
    const widthHu = Number(cellPropsByIdx.get(box.cellIdx)?.width ?? 0);
    if (widthHu > 0) {
      rawColWidths[box.col] = Math.max(360, Math.round(widthHu / TWIP_TO_HWP));
    }
  }

  const defaultColTwips = Math.max(360, Math.round(contentWidthTwips / Math.max(1, colCount)));
  const filledWidths = rawColWidths.map((w) => (w > 0 ? w : defaultColTwips));
  const rawTotal = filledWidths.reduce((sum, w) => sum + w, 0);
  const colWidths = filledWidths.map((w) =>
    Math.max(360, Math.round((w * contentWidthTwips) / Math.max(1, rawTotal))),
  );
  if (colWidths.length > 0) {
    const sumExceptLast = colWidths.slice(0, -1).reduce((s, w) => s + w, 0);
    const remainder = contentWidthTwips - sumExceptLast;
    if (remainder >= 360) colWidths[colWidths.length - 1] = remainder;
  }
  const totalTableTwips = colWidths.reduce((sum, w) => sum + w, 0);

  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  const tblPr =
    `<w:tblPr><w:tblW w:w="${totalTableTwips}" w:type="dxa"/><w:tblBorders>` +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '</w:tblBorders>' +
    '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
    '</w:tblPr>';

  const rowXmls: string[] = [];
  for (let r = 0; r <= maxRow; r += 1) {
    let rowIsHeader = false;
    const tcXmls: string[] = [];
    for (let c = 0; c <= maxCol; c += 1) {
      const slot = grid[r][c];
      if (!slot) continue;

      let spanWidthTwips = 0;
      for (let k = c; k < Math.min(colCount, c + slot.colSpan); k += 1) {
        spanWidthTwips += colWidths[k] ?? defaultColTwips;
      }

      // ECMA-376 CT_TcPrInner element order: tcW -> gridSpan -> vMerge -> shd -> vAlign
      const tcPrParts: string[] = [`<w:tcW w:w="${spanWidthTwips}" w:type="dxa"/>`];
      if (slot.colSpan > 1) tcPrParts.push(`<w:gridSpan w:val="${slot.colSpan}"/>`);
      if (slot.vMerge === 'restart') tcPrParts.push('<w:vMerge w:val="restart"/>');
      else if (slot.vMerge === 'continue') tcPrParts.push('<w:vMerge/>');

      if (slot.origin) {
        const cellProps = cellPropsByIdx.get(slot.cellIdx) ?? {};
        if (cellProps.isHeader === true) rowIsHeader = true;
        const fillHex = normalizeSixHexUpper(cellProps.fillColor);
        if (cellProps.fillType === 'solid' && fillHex && fillHex !== 'FFFFFF') {
          tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>`);
        }
        const vAlign = cellProps.verticalAlign;
        if (vAlign === 0 || vAlign === 1 || vAlign === 2) {
          const valStr = vAlign === 0 ? 'top' : vAlign === 1 ? 'center' : 'bottom';
          tcPrParts.push(`<w:vAlign w:val="${valStr}"/>`);
        }
      }
      const tcPr = `<w:tcPr>${tcPrParts.join('')}</w:tcPr>`;

      if (!slot.origin) {
        tcXmls.push(`<w:tc>${tcPr}<w:p/></w:tc>`);
        continue;
      }

      const paraCount = Math.max(1, doc.getCellParagraphCount(sec, para, ci, slot.cellIdx));
      const pXmls: string[] = [];
      for (let p = 0; p < paraCount; p += 1) {
        const len = doc.getCellParagraphLength(sec, para, ci, slot.cellIdx, p);
        const text = len > 0 ? doc.getTextInCell(sec, para, ci, slot.cellIdx, p, 0, len) : '';
        const paraProps = parseJsonValue<Record<string, unknown>>(
          doc.getCellParaPropertiesAt?.(sec, para, ci, slot.cellIdx, p),
          {},
        );
        const pPr = serializeParaProps(paraProps, null, false, exportState);
        const rXml = serializeCellRuns(
          text,
          typeof doc.getCellCharPropertiesAt === 'function'
            ? (offset) =>
                parseJsonValue<Record<string, unknown>>(
                  doc.getCellCharPropertiesAt!(sec, para, ci, slot.cellIdx, p, offset),
                  {},
                )
            : undefined,
        );
        pXmls.push(`<w:p>${pPr}${rXml}</w:p>`);
      }
      tcXmls.push(`<w:tc>${tcPr}${pXmls.join('')}</w:tc>`);
    }
    const trPr = rowIsHeader ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    rowXmls.push(`<w:tr>${trPr}${tcXmls.join('')}</w:tr>`);
  }

  return `<w:tbl>${tblPr}${tblGrid}${rowXmls.join('')}</w:tbl>`;
}

function buildStylesXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults>' +
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">' +
    '<w:name w:val="Normal"/><w:qFormat/>' +
    '</w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading1">' +
    '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/><w:b/><w:bCs/><w:color w:val="1B365D"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>' +
    '</w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading2">' +
    '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/><w:b/><w:bCs/><w:color w:val="2B579A"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>' +
    '</w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading3">' +
    '<w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
    '<w:pPr><w:keepNext/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr>' +
    '<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/><w:b/><w:bCs/><w:color w:val="1F4E79"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>' +
    '</w:style>' +
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
    '<w:name w:val="Normal Table"/>' +
    '<w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    '</w:style>' +
    '</w:styles>'
  );
}

function buildSettingsXml(): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:defaultTabStop w:val="720"/>' +
    '<w:characterSpacingControl w:val="doNotCompress"/>' +
    '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
    '</w:settings>'
  );
}

function buildNumberingXml(): string {
  const bulletGlyphs = ['•', '◦', '▪', '•', '◦', '▪', '•'];
  const bulletLvls = Array.from({ length: 7 }, (_, lvl) => {
    const left = (lvl + 1) * 360;
    const glyph = bulletGlyphs[lvl] ?? '•';
    return (
      `<w:lvl w:ilvl="${lvl}">` +
      '<w:start w:val="1"/><w:numFmt w:val="bullet"/>' +
      `<w:lvlText w:val="${glyph}"/><w:lvlJc w:val="left"/>` +
      `<w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
      '<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/></w:rPr>' +
      '</w:lvl>'
    );
  }).join('');

  const decimalLvls = Array.from({ length: 7 }, (_, lvl) => {
    const left = (lvl + 1) * 360;
    return (
      `<w:lvl w:ilvl="${lvl}">` +
      '<w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
      `<w:lvlText w:val="%${lvl + 1}."/><w:lvlJc w:val="left"/>` +
      `<w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
      '</w:lvl>'
    );
  }).join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${bulletLvls}</w:abstractNum>` +
    `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${decimalLvls}</w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
    '</w:numbering>'
  );
}

function buildCorePropsXml(): string {
  const nowIso = '2026-01-01T00:00:00Z';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
    'xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" ' +
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>Document</dc:title>' +
    '<dc:creator>HOP</dc:creator>' +
    '<cp:lastModifiedBy>HOP</cp:lastModifiedBy>' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>` +
    '</cp:coreProperties>'
  );
}

function buildAppPropsXml(): string {
  return buildAppPropertiesXml();
}

export async function exportWasmToDocx(wasm: DocxExportWasm): Promise<Uint8Array> {
  const doc = sourceDocOf(wasm);
  const pageCount = Math.max(1, wasm.pageCount || 1);
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);

  const pageDef = parseJsonValue<Record<string, unknown>>(doc.getPageDef(0), {});
  const wTwips = Math.round(Number(pageDef.width ?? 59528) / TWIP_TO_HWP);
  const hTwips = Math.round(Number(pageDef.height ?? 84188) / TWIP_TO_HWP);
  const mlTwips = Math.round(Number(pageDef.marginLeft ?? 7200) / TWIP_TO_HWP);
  const mrTwips = Math.round(Number(pageDef.marginRight ?? 7200) / TWIP_TO_HWP);
  const mtTwips = Math.round(Number(pageDef.marginTop ?? 7200) / TWIP_TO_HWP);
  const mbTwips = Math.round(Number(pageDef.marginBottom ?? 7200) / TWIP_TO_HWP);
  const mhTwips = Math.round(Number(pageDef.marginHeader ?? 3600) / TWIP_TO_HWP);
  const mfTwips = Math.round(Number(pageDef.marginFooter ?? 3600) / TWIP_TO_HWP);
  const orientAttr = pageDef.landscape === true || wTwips > hTwips ? ' w:orient="landscape"' : '';
  const contentWidthTwips = Math.max(3600, wTwips - mlTwips - mrTwips);

  const controlsByPara = new Map<string, LayoutControl[]>();
  const seenControls = new Set<string>();
  for (let page = 0; page < pageCount; page += 1) {
    const layout = parseJsonValue<{ controls?: LayoutControl[] }>(doc.getPageControlLayout(page), {});
    for (const ctrl of layout.controls ?? []) {
      if (ctrl.headerFooter || (Array.isArray(ctrl.cellPath) && ctrl.cellPath.length > 0)) continue;
      if (typeof ctrl.secIdx !== 'number' || typeof ctrl.paraIdx !== 'number' || typeof ctrl.controlIdx !== 'number') {
        continue;
      }
      const key = `${ctrl.secIdx}:${ctrl.paraIdx}:${ctrl.controlIdx}:${ctrl.type}`;
      if (seenControls.has(key)) continue;
      seenControls.add(key);
      const paraKey = `${ctrl.secIdx}:${ctrl.paraIdx}`;
      const list = controlsByPara.get(paraKey) ?? [];
      list.push(ctrl);
      controlsByPara.set(paraKey, list);
    }
  }

  const pageStarts = new Set<string>();
  const caretStarts = parseJsonValue<Array<{ list?: number; para?: number; pos?: number }>>(
    doc.getPageCaretStarts?.(),
    [],
  );
  for (let i = 1; i < caretStarts.length; i += 1) {
    const entry = caretStarts[i];
    if (typeof entry.para === 'number') pageStarts.add(`0:${entry.para}`);
  }

  const mediaAssets: MediaAsset[] = [];
  const bodyBlocks: string[] = [];
  const exportState: DocxExportState = { usesNumbering: false };
  let docPrId = 1;
  let globalParaIdx = 0;
  let prevHadTable = false;

  for (let sec = 0; sec < sectionCount; sec += 1) {
    const paraCount = doc.getParagraphCount(sec);
    for (let para = 0; para < paraCount; para += 1) {
      const len = doc.getParagraphLength(sec, para);
      const text = len > 0 ? doc.getTextRange(sec, para, 0, len) : '';
      const controls = controlsByPara.get(`${sec}:${para}`) ?? [];
      const images = controls.filter((c) => c.type === 'image');
      const tables = controls.filter((c) => c.type === 'table');

      const isTrailingAfterTable =
        para === paraCount - 1 && prevHadTable && len === 0 && images.length === 0 && tables.length === 0;

      if (!isTrailingAfterTable && (len > 0 || images.length > 0 || tables.length === 0)) {
        const paraProps = parseJsonValue<Record<string, unknown>>(doc.getParaPropertiesAt(sec, para), {});
        const shapeSet = parseJsonValue<Record<string, unknown> | null>(
          doc.getParaShapeSet?.(0, globalParaIdx),
          null,
        );
        const pPr = serializeParaProps(paraProps, shapeSet, pageStarts.has(`${sec}:${para}`), exportState);
        const textPositions = parseJsonValue<number[]>(doc.getControlTextPositions?.(sec, para), []);
        const pictures: PictureSlot[] = [];
        for (const imgCtrl of images) {
          const ci = imgCtrl.controlIdx!;
          const imgBytes = doc.getControlImageData(sec, para, '[]', ci);
          if (!imgBytes || imgBytes.byteLength === 0) continue;
          const mime = doc.getControlImageMime(sec, para, '[]', ci) || 'image/png';
          const ext = imageExtensionFromTarget(mime);
          const rId = `rIdImg${mediaAssets.length + 1}`;
          const fileName = `image${mediaAssets.length + 1}.${ext}`;
          const picProps = parseJsonValue<Record<string, unknown>>(doc.getPictureProperties(sec, para, ci), {});
          const widthHu = Number(picProps.width ?? 15000);
          const heightHu = Number(picProps.height ?? 10000);
          const asset: MediaAsset = { rId, fileName, ext, bytes: imgBytes };
          mediaAssets.push(asset);
          const description = typeof picProps.description === 'string' ? picProps.description : '';
          const position = typeof textPositions[ci] === 'number' ? textPositions[ci] : len;
          pictures.push({ position, xml: serializeImageRun(asset, widthHu, heightHu, docPrId++, description) });
        }

        const runs =
          len > 0
            ? parseJsonValue<Array<{ startOffset: number; endOffset: number }>>(doc.getCharShapeRuns(sec, para, 0, len), [
                { startOffset: 0, endOffset: len },
              ])
            : [];
        const runsXml = serializeParagraphRuns(
          text,
          runs,
          (run) => parseJsonValue<Record<string, unknown>>(doc.getCharPropertiesAt(sec, para, run.startOffset), {}),
          pictures,
        );
        bodyBlocks.push(`<w:p>${pPr}${runsXml.join('')}</w:p>`);
      }

      for (const tblCtrl of tables) {
        const tblXml = serializeTable(doc, sec, para, tblCtrl.controlIdx!, contentWidthTwips, exportState);
        if (tblXml) bodyBlocks.push(tblXml);
      }

      prevHadTable = tables.length > 0;
      globalParaIdx += 1;
    }
  }

  // Word requires a trailing paragraph before <w:sectPr> whenever the body is empty or ends with a table.
  if (bodyBlocks.length === 0 || bodyBlocks[bodyBlocks.length - 1].startsWith('<w:tbl')) {
    bodyBlocks.push('<w:p/>');
  }

  const sectPr =
    `<w:sectPr><w:pgSz w:w="${wTwips}" w:h="${hTwips}"${orientAttr}/>` +
    `<w:pgMar w:top="${mtTwips}" w:right="${mrTwips}" w:bottom="${mbTwips}" w:left="${mlTwips}" w:header="${mhTwips}" w:footer="${mfTwips}" w:gutter="0"/></w:sectPr>`;

  const documentXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    `<w:body>${bodyBlocks.join('')}${sectPr}</w:body></w:document>`;

  const relEntries = [
    '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    ...(exportState.usesNumbering
      ? ['<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>']
      : []),
    ...mediaAssets.map(
      (a) =>
        `<Relationship Id="${a.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${a.fileName}"/>`,
    ),
  ];
  const docRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relEntries.join('')}</Relationships>`;

  const contentTypesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
    '<Default Extension="jpg" ContentType="image/jpeg"/>' +
    '<Default Extension="gif" ContentType="image/gif"/>' +
    '<Default Extension="webp" ContentType="image/webp"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    (exportState.usesNumbering
      ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      : '') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>';

  const rootRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>';

  const enc = new TextEncoder();
  const zipInputs: ZipEntryInput[] = [
    { name: '[Content_Types].xml', data: enc.encode(contentTypesXml) },
    { name: '_rels/.rels', data: enc.encode(rootRelsXml) },
    { name: 'word/document.xml', data: enc.encode(documentXml) },
    { name: 'word/_rels/document.xml.rels', data: enc.encode(docRelsXml) },
    { name: 'word/styles.xml', data: enc.encode(buildStylesXml()) },
    { name: 'word/settings.xml', data: enc.encode(buildSettingsXml()) },
    ...(exportState.usesNumbering
      ? [{ name: 'word/numbering.xml', data: enc.encode(buildNumberingXml()) }]
      : []),
    { name: 'docProps/core.xml', data: enc.encode(buildCorePropsXml()) },
    { name: 'docProps/app.xml', data: enc.encode(buildAppPropsXml()) },
    ...mediaAssets.map((a) => ({ name: `word/media/${a.fileName}`, data: a.bytes })),
  ];
  return writeZipEntries(zipInputs);
}
