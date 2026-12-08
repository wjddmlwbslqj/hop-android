import { escapeXml, stripIllegalXmlChars } from './xml';
import { writeZipEntries, type ZipEntryInput } from './zip';
import {
  EMU_PER_HWP,
  TWIP_TO_HWP,
  hexToHighlightName,
  imageExtensionFromTarget,
} from './docx-model';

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

function parseJsonValue<T>(raw: unknown, fallback: T): T {
  if (raw === undefined || raw === null) return fallback;
  if (typeof raw === 'string') {
    try {
      return JSON.parse(raw) as T;
    } catch {
      return fallback;
    }
  }
  return raw as T;
}

function sourceDocOf(wasm: DocxExportWasm): DocxExportNativeDoc {
  return wasm.doc ?? wasm;
}

function ooxmlAlignment(val: unknown): string | null {
  const lower = String(val ?? '').toLowerCase();
  if (lower === 'center') return 'center';
  if (lower === 'right') return 'right';
  if (lower === 'justify' || lower === 'distribute' || lower === 'split') return 'both';
  if (lower === 'left') return 'left';
  return null;
}

function serializeRunProps(props: Record<string, unknown>): string {
  const parts: string[] = [];
  const font = typeof props.fontFamily === 'string' && props.fontFamily.trim() ? props.fontFamily.trim() : null;
  if (font) {
    const escaped = escapeXml(font);
    parts.push(`<w:rFonts w:ascii="${escaped}" w:hAnsi="${escaped}" w:eastAsia="${escaped}" w:cs="${escaped}"/>`);
  }
  const fontSize = Number(props.fontSize ?? 0);
  if (fontSize > 0) {
    const halfPt = Math.max(2, Math.round(fontSize / 50));
    parts.push(`<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`);
  }
  if (props.bold === true) parts.push('<w:b/>');
  if (props.italic === true) parts.push('<w:i/>');
  if (props.underline === true) parts.push('<w:u w:val="single"/>');
  if (props.strikethrough === true) parts.push('<w:strike/>');

  const color = typeof props.textColor === 'string' ? props.textColor.replace(/^#/, '').trim() : '';
  if (/^[0-9a-fA-F]{6}$/.test(color) && color.toLowerCase() !== '000000') {
    parts.push(`<w:color w:val="${color.toUpperCase()}"/>`);
  }
  const hlHex = typeof props.shadeColor === 'string' ? props.shadeColor : '';
  const hlName = hlHex ? hexToHighlightName(hlHex) : null;
  if (hlName) parts.push(`<w:highlight w:val="${hlName}"/>`);
  if (props.superscript === true) parts.push('<w:vertAlign w:val="superscript"/>');
  else if (props.subscript === true) parts.push('<w:vertAlign w:val="subscript"/>');

  return parts.length > 0 ? `<w:rPr>${parts.join('')}</w:rPr>` : '';
}

function serializeTextRun(text: string, props: Record<string, unknown>): string {
  const clean = stripIllegalXmlChars(text.replace(/[\u0000-\u0008\u000b-\u001f\ufffc]/g, ''));
  if (!clean) return '';
  const rPr = serializeRunProps(props);
  const segments = clean.split('\t');
  const inner = segments
    .map((seg, idx) => {
      const tXml = seg ? `<w:t xml:space="preserve">${escapeXml(seg)}</w:t>` : '';
      return idx === 0 ? tXml : `<w:tab/>${tXml}`;
    })
    .join('');
  return `<w:r>${rPr}${inner}</w:r>`;
}

function serializeParaProps(
  props: Record<string, unknown>,
  shapeSet: Record<string, unknown> | null,
  forcePageBreakBefore: boolean,
): string {
  const parts: string[] = [];
  const jc = ooxmlAlignment(props.alignment);
  if (jc) parts.push(`<w:jc w:val="${jc}"/>`);
  if (forcePageBreakBefore || props.pageBreakBefore === true || Number(shapeSet?.PagebreakBefore ?? 0) === 1) {
    parts.push('<w:pageBreakBefore/>');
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

  return parts.length > 0 ? `<w:pPr>${parts.join('')}</w:pPr>` : '';
}

function serializeImageRun(asset: MediaAsset, widthHu: number, heightHu: number, docPrId: number): string {
  const cx = Math.max(91440, Math.round(widthHu * EMU_PER_HWP));
  const cy = Math.max(91440, Math.round(heightHu * EMU_PER_HWP));
  return [
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">',
    `<wp:extent cx="${cx}" cy="${cy}"/>`,
    `<wp:docPr id="${docPrId}" name="${escapeXml(asset.fileName)}"/>`,
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">',
    `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXml(asset.fileName)}"/><pic:cNvPicPr/></pic:nvPicPr>`,
    `<pic:blipFill><a:blip r:embed="${asset.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`,
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`,
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
  ].join('');
}

function serializeTable(doc: DocxExportNativeDoc, sec: number, para: number, ci: number): string {
  const bboxes = parseJsonValue<Array<{
    cellIdx: number; row: number; col: number; rowSpan?: number; colSpan?: number;
  }>>(doc.getTableCellBboxes(sec, para, ci), []);
  if (bboxes.length === 0) return '';

  const maxRow = Math.max(...bboxes.map((b) => b.row + (b.rowSpan ?? 1) - 1));
  const maxCol = Math.max(...bboxes.map((b) => b.col + (b.colSpan ?? 1) - 1));
  const grid = Array.from({ length: maxRow + 1 }, () =>
    Array<{ origin: boolean; cellIdx: number; rowSpan: number; colSpan: number; vMerge?: 'restart' | 'continue' } | null>(
      maxCol + 1,
    ).fill(null),
  );

  for (const box of bboxes) {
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

  const colWidthTwips = Math.max(720, Math.round(9000 / Math.max(1, maxCol + 1)));
  const tblGrid = `<w:tblGrid>${Array.from({ length: maxCol + 1 }, () => `<w:gridCol w:w="${colWidthTwips}"/>`).join('')}</w:tblGrid>`;
  const tblPr =
    '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '</w:tblBorders></w:tblPr>';

  const rowXmls: string[] = [];
  for (let r = 0; r <= maxRow; r += 1) {
    const tcXmls: string[] = [];
    for (let c = 0; c <= maxCol; c += 1) {
      const slot = grid[r][c];
      if (!slot) continue;
      const tcPrParts: string[] = [];
      if (slot.colSpan > 1) tcPrParts.push(`<w:gridSpan w:val="${slot.colSpan}"/>`);
      if (slot.vMerge === 'restart') tcPrParts.push('<w:vMerge w:val="restart"/>');
      else if (slot.vMerge === 'continue') tcPrParts.push('<w:vMerge/>');
      if (slot.origin) {
        const cellProps = parseJsonValue<{ fillType?: string; fillColor?: string }>(
          doc.getCellProperties?.(sec, para, ci, slot.cellIdx),
          {},
        );
        const fillHex = typeof cellProps.fillColor === 'string'
          ? cellProps.fillColor.replace(/^#/, '').trim()
          : '';
        if (
          cellProps.fillType === 'solid' &&
          /^[0-9a-fA-F]{6}$/.test(fillHex) &&
          fillHex.toLowerCase() !== 'ffffff'
        ) {
          tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fillHex.toUpperCase()}"/>`);
        }
      }
      const tcPr = tcPrParts.length > 0 ? `<w:tcPr>${tcPrParts.join('')}</w:tcPr>` : '';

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
        const charProps = parseJsonValue<Record<string, unknown>>(
          doc.getCellCharPropertiesAt?.(sec, para, ci, slot.cellIdx, p, 0),
          {},
        );
        const pPr = serializeParaProps(paraProps, null, false);
        const rXml = text ? serializeTextRun(text, charProps) : '';
        pXmls.push(`<w:p>${pPr}${rXml}</w:p>`);
      }
      tcXmls.push(`<w:tc>${tcPr}${pXmls.join('')}</w:tc>`);
    }
    rowXmls.push(`<w:tr>${tcXmls.join('')}</w:tr>`);
  }

  return `<w:tbl>${tblPr}${tblGrid}${rowXmls.join('')}</w:tbl>`;
}

export async function exportWasmToDocx(wasm: DocxExportWasm): Promise<Uint8Array> {
  const doc = sourceDocOf(wasm);
  const pageCount = Math.max(1, wasm.pageCount || 1);
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);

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
        const pPr = serializeParaProps(paraProps, shapeSet, pageStarts.has(`${sec}:${para}`));
        const runsXml: string[] = [];

        if (len > 0) {
          const runs = parseJsonValue<Array<{ startOffset: number; endOffset: number }>>(
            doc.getCharShapeRuns(sec, para, 0, len),
            [{ startOffset: 0, endOffset: len }],
          );
          for (const run of runs) {
            const slice = text.slice(run.startOffset, run.endOffset);
            if (!slice) continue;
            const charProps = parseJsonValue<Record<string, unknown>>(
              doc.getCharPropertiesAt(sec, para, run.startOffset),
              {},
            );
            runsXml.push(serializeTextRun(slice, charProps));
          }
        }

        for (const imgCtrl of images) {
          const ci = imgCtrl.controlIdx!;
          const imgBytes = doc.getControlImageData(sec, para, '[]', ci);
          if (imgBytes && imgBytes.byteLength > 0) {
            const mime = doc.getControlImageMime(sec, para, '[]', ci) || 'image/png';
            const ext = imageExtensionFromTarget(mime);
            const rId = `rIdImg${mediaAssets.length + 1}`;
            const fileName = `image${mediaAssets.length + 1}.${ext}`;
            const picProps = parseJsonValue<Record<string, unknown>>(
              doc.getPictureProperties(sec, para, ci),
              {},
            );
            const widthHu = Number(picProps.width ?? 15000);
            const heightHu = Number(picProps.height ?? 10000);
            const asset: MediaAsset = { rId, fileName, ext, bytes: imgBytes };
            mediaAssets.push(asset);
            runsXml.push(serializeImageRun(asset, widthHu, heightHu, docPrId++));
          }
        }
        bodyBlocks.push(`<w:p>${pPr}${runsXml.join('')}</w:p>`);
      }

      for (const tblCtrl of tables) {
        const tblXml = serializeTable(doc, sec, para, tblCtrl.controlIdx!);
        if (tblXml) bodyBlocks.push(tblXml);
      }

      prevHadTable = tables.length > 0;
      globalParaIdx += 1;
    }
  }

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
    ...mediaAssets.map(
      (a) =>
        `<Relationship Id="${a.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${a.fileName}"/>`,
    ),
  ];
  const docRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relEntries.join('')}</Relationships>`;

  const mediaTypes = new Map<string, string>();
  for (const a of mediaAssets) {
    mediaTypes.set(a.ext === 'jpg' ? 'jpeg' : a.ext, a.ext === 'jpg' ? 'image/jpeg' : `image/${a.ext}`);
  }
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
    '</Types>';

  const rootRelsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';

  const stylesXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '</w:styles>';

  const enc = new TextEncoder();
  const zipInputs: ZipEntryInput[] = [
    { name: '[Content_Types].xml', data: enc.encode(contentTypesXml) },
    { name: '_rels/.rels', data: enc.encode(rootRelsXml) },
    { name: 'word/document.xml', data: enc.encode(documentXml) },
    { name: 'word/_rels/document.xml.rels', data: enc.encode(docRelsXml) },
    { name: 'word/styles.xml', data: enc.encode(stylesXml) },
    ...mediaAssets.map((a) => ({ name: `word/media/${a.fileName}`, data: a.bytes })),
  ];
  return writeZipEntries(zipInputs);
}
