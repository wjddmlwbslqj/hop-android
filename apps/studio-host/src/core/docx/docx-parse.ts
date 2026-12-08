import {
  attr,
  childElements,
  findDescendants,
  firstChild,
  parseXml,
  textContent,
  type XmlElement,
} from './xml';
import { readZipEntries } from './zip';
import {
  BUILTIN_DOCX_STYLES,
  DEFAULT_DOCX_PAGE_SETUP,
  EMU_PER_HWP,
  HALF_PT_TO_HWP,
  HIGHLIGHT_TO_HEX,
  TWIP_TO_HWP,
  imageExtensionFromTarget,
  normalizeHexColor,
  readImageDimensions,
  type DocxAlignment,
  type DocxBlock,
  type DocxDocument,
  type DocxImage,
  type DocxPageSetup,
  type DocxParagraph,
  type DocxParagraphStyle,
  type DocxRun,
  type DocxRunStyle,
  type DocxStylePreset,
  type DocxTable,
  type DocxTableCell,
  type DocxTableRow,
} from './docx-model';

const decoder = new TextDecoder('utf-8');

interface StyleMap {
  [styleId: string]: DocxStylePreset;
}

function intAttr(el: XmlElement | null | undefined, name: string): number | undefined {
  const raw = attr(el, name);
  if (raw === undefined) return undefined;
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function parseBoolFlag(el: XmlElement | null): boolean | undefined {
  if (!el) return undefined;
  const val = attr(el, 'val');
  if (val === undefined) return true;
  const lower = val.toLowerCase();
  return lower !== '0' && lower !== 'false' && lower !== 'none';
}

function parseAlignment(val: string | undefined): DocxAlignment | undefined {
  if (!val) return undefined;
  switch (val.toLowerCase()) {
    case 'center':
      return 'center';
    case 'right':
    case 'end':
      return 'right';
    case 'both':
    case 'distribute':
      return 'justify';
    case 'left':
    case 'start':
      return 'left';
    default:
      return undefined;
  }
}

function parseRunStyle(rPr: XmlElement | null): DocxRunStyle {
  const style: DocxRunStyle = {};
  if (!rPr) return style;

  const fontsEl = firstChild(rPr, 'rFonts');
  const fontName =
    attr(fontsEl, 'eastAsia') ??
    attr(fontsEl, 'ascii') ??
    attr(fontsEl, 'hAnsi') ??
    attr(fontsEl, 'cs');
  if (fontName) style.fontFamily = fontName;

  const sz = intAttr(firstChild(rPr, 'sz'), 'val') ?? intAttr(firstChild(rPr, 'szCs'), 'val');
  if (sz && sz > 0) style.fontSizeHu = sz * HALF_PT_TO_HWP;

  const b = parseBoolFlag(firstChild(rPr, 'b'));
  if (b !== undefined) style.bold = b;
  const i = parseBoolFlag(firstChild(rPr, 'i'));
  if (i !== undefined) style.italic = i;

  const uEl = firstChild(rPr, 'u');
  if (uEl) {
    const uVal = (attr(uEl, 'val') ?? 'single').toLowerCase();
    style.underline = uVal !== 'none';
  }
  const strike =
    parseBoolFlag(firstChild(rPr, 'strike')) ?? parseBoolFlag(firstChild(rPr, 'dstrike'));
  if (strike !== undefined) style.strikethrough = strike;

  const color = normalizeHexColor(attr(firstChild(rPr, 'color'), 'val'));
  if (color) style.textColor = color;

  const hlVal = attr(firstChild(rPr, 'highlight'), 'val');
  if (hlVal && HIGHLIGHT_TO_HEX[hlVal]) {
    style.highlightColor = HIGHLIGHT_TO_HEX[hlVal];
  } else {
    const shdFill = normalizeHexColor(attr(firstChild(rPr, 'shd'), 'fill'));
    if (shdFill && shdFill !== '#ffffff') style.highlightColor = shdFill;
  }

  const vert = attr(firstChild(rPr, 'vertAlign'), 'val')?.toLowerCase();
  if (vert === 'superscript') style.superscript = true;
  if (vert === 'subscript') style.subscript = true;

  return style;
}

function parseParaStyle(
  pPr: XmlElement | null,
  numberingMap?: Map<string, 'bullet' | 'number'>,
): { style: DocxParagraphStyle; styleId?: string } {
  const style: DocxParagraphStyle = {};
  if (!pPr) return { style };

  const styleId = attr(firstChild(pPr, 'pStyle'), 'val');
  const alignment = parseAlignment(attr(firstChild(pPr, 'jc'), 'val'));
  if (alignment) style.alignment = alignment;

  if (firstChild(pPr, 'pageBreakBefore') && parseBoolFlag(firstChild(pPr, 'pageBreakBefore')) !== false) {
    style.pageBreakBefore = true;
  }

  const numPr = firstChild(pPr, 'numPr');
  if (numPr) {
    const numId = attr(firstChild(numPr, 'numId'), 'val');
    const ilvl = intAttr(firstChild(numPr, 'ilvl'), 'val');
    if (numId && numId !== '0') {
      style.listType = numberingMap?.get(numId) ?? (numId === '1' ? 'bullet' : 'number');
      if (ilvl !== undefined && ilvl >= 0) style.listLevel = Math.min(6, ilvl);
    }
  }

  const spacing = firstChild(pPr, 'spacing');
  if (spacing) {
    const before = intAttr(spacing, 'before');
    const after = intAttr(spacing, 'after');
    const line = intAttr(spacing, 'line');
    const lineRule = attr(spacing, 'lineRule')?.toLowerCase() ?? 'auto';
    if (before !== undefined && before >= 0) style.spacingBeforeHu = before * TWIP_TO_HWP;
    if (after !== undefined && after >= 0) style.spacingAfterHu = after * TWIP_TO_HWP;
    if (line !== undefined && line > 0 && lineRule === 'auto') {
      style.lineSpacingPercent = Math.max(80, Math.min(400, Math.round((line * 100) / 240)));
    }
  }

  const ind = firstChild(pPr, 'ind');
  if (ind) {
    const left = intAttr(ind, 'left') ?? intAttr(ind, 'start');
    const right = intAttr(ind, 'right') ?? intAttr(ind, 'end');
    const firstLine = intAttr(ind, 'firstLine');
    const hanging = intAttr(ind, 'hanging');
    if (left !== undefined && left >= 0) style.marginLeftHu = left * TWIP_TO_HWP;
    if (right !== undefined && right >= 0) style.marginRightHu = right * TWIP_TO_HWP;
    if (firstLine !== undefined) style.indentHu = firstLine * TWIP_TO_HWP;
    else if (hanging !== undefined && hanging > 0) style.indentHu = -hanging * TWIP_TO_HWP;
  }

  return { style, styleId };
}

function parseStyles(bytes: Uint8Array | undefined): StyleMap {
  const styles: StyleMap = { ...BUILTIN_DOCX_STYLES };
  if (!bytes) return styles;
  try {
    const root = parseXml(decoder.decode(bytes));
    for (const styleEl of childElements(root, 'style')) {
      const styleId = attr(styleEl, 'styleId');
      if (!styleId) continue;
      const base = BUILTIN_DOCX_STYLES[styleId];
      const parsedPara = parseParaStyle(firstChild(styleEl, 'pPr')).style;
      const parsedRun = parseRunStyle(firstChild(styleEl, 'rPr'));
      styles[styleId] = {
        para: { ...base?.para, ...parsedPara },
        run: { ...base?.run, ...parsedRun },
      };
    }
  } catch {
    // Ignore malformed optional styles.xml and keep built-in fallbacks.
  }
  return styles;
}

function parseRelationships(
  bytes: Uint8Array | undefined,
  entries: Map<string, Uint8Array>,
): { mediaByRelId: Map<string, { bytes: Uint8Array; target: string }> } {
  const mediaByRelId = new Map<string, { bytes: Uint8Array; target: string }>();
  if (!bytes) return { mediaByRelId };
  try {
    const root = parseXml(decoder.decode(bytes));
    for (const rel of childElements(root, 'Relationship')) {
      const id = attr(rel, 'Id');
      const target = attr(rel, 'Target');
      if (!id || !target) continue;
      const normalized = target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\//, '')}`;
      const data = entries.get(normalized);
      if (data) mediaByRelId.set(id, { bytes: data, target });
    }
  } catch {
    // Ignore optional relationship parsing failure.
  }
  return { mediaByRelId };
}

function extractImageFromRun(
  runEl: XmlElement,
  mediaByRelId: Map<string, { bytes: Uint8Array; target: string }>,
): DocxImage | undefined {
  const blip = findDescendants(runEl, 'blip')[0];
  if (!blip) return undefined;
  const rId = attr(blip, 'embed') ?? attr(blip, 'r:embed');
  if (!rId) return undefined;
  const media = mediaByRelId.get(rId);
  if (!media) return undefined;

  const ext = imageExtensionFromTarget(media.target);
  const dims = readImageDimensions(media.bytes, ext);
  const extent = findDescendants(runEl, 'extent')[0];
  const docPr = findDescendants(runEl, 'docPr')[0];
  const cxEmu = intAttr(extent, 'cx');
  const cyEmu = intAttr(extent, 'cy');
  const widthHu = cxEmu && cxEmu > 0 ? Math.max(600, Math.round(cxEmu / EMU_PER_HWP)) : dims.widthPx * 75;
  const heightHu = cyEmu && cyEmu > 0 ? Math.max(600, Math.round(cyEmu / EMU_PER_HWP)) : dims.heightPx * 75;

  return {
    bytes: media.bytes,
    ext,
    widthHu,
    heightHu,
    natWidthPx: dims.widthPx,
    natHeightPx: dims.heightPx,
    alt: attr(docPr, 'descr') ?? attr(docPr, 'name') ?? `image.${ext}`,
  };
}

function parseNumberingMap(bytes: Uint8Array | undefined): Map<string, 'bullet' | 'number'> {
  const numMap = new Map<string, 'bullet' | 'number'>();
  if (!bytes) return numMap;
  try {
    const root = parseXml(decoder.decode(bytes));
    const abstractKind = new Map<string, 'bullet' | 'number'>();
    for (const absEl of childElements(root, 'abstractNum')) {
      const absId = attr(absEl, 'abstractNumId');
      if (!absId) continue;
      const lvls = childElements(absEl, 'lvl');
      const primaryLvl = lvls.find((l) => attr(l, 'ilvl') === '0') ?? lvls[0] ?? null;
      const fmtVal = primaryLvl ? attr(firstChild(primaryLvl, 'numFmt'), 'val')?.toLowerCase() : undefined;
      abstractKind.set(absId, fmtVal === 'bullet' ? 'bullet' : 'number');
    }
    for (const numEl of childElements(root, 'num')) {
      const numId = attr(numEl, 'numId');
      const absId = attr(firstChild(numEl, 'abstractNumId'), 'val');
      if (numId && absId) {
        numMap.set(numId, abstractKind.get(absId) ?? 'number');
      }
    }
  } catch {
    // Ignore optional numbering.xml parse failure.
  }
  return numMap;
}

function parseParagraph(
  pEl: XmlElement,
  styles: StyleMap,
  mediaByRelId: Map<string, { bytes: Uint8Array; target: string }>,
  numberingMap: Map<string, 'bullet' | 'number'>,
): DocxParagraph {
  const pPr = firstChild(pEl, 'pPr');
  const { style: ownPara, styleId } = parseParaStyle(pPr, numberingMap);
  const baseStyle = (styleId && styles[styleId]) || styles.Normal;
  const runs: DocxRun[] = [];
  let pageBreakBefore = ownPara.pageBreakBefore === true || baseStyle?.para.pageBreakBefore === true;

  for (const child of childElements(pEl)) {
    const rNodes =
      child.local === 'r'
        ? [child]
        : child.local === 'hyperlink'
          ? childElements(child, 'r')
          : [];
    for (const rEl of rNodes) {
      const ownRun = parseRunStyle(firstChild(rEl, 'rPr'));
      const runStyle: DocxRunStyle = { ...baseStyle?.run, ...ownRun };
      const image = extractImageFromRun(rEl, mediaByRelId);
      if (image) runs.push({ text: '', style: runStyle, image });

      let buffer = '';
      for (const node of childElements(rEl)) {
        if (node.local === 't') buffer += textContent(node);
        else if (node.local === 'tab') buffer += '\t';
        else if (node.local === 'br') {
          if (attr(node, 'type')?.toLowerCase() === 'page') pageBreakBefore = true;
          else buffer += ' ';
        }
      }
      if (buffer) runs.push({ text: buffer, style: runStyle });
    }
  }

  return {
    kind: 'paragraph',
    style: {
      ...baseStyle?.para,
      ...ownPara,
      ...(pageBreakBefore ? { pageBreakBefore: true } : {}),
    },
    runs,
  };
}

function parseTable(
  tblEl: XmlElement,
  styles: StyleMap,
  mediaByRelId: Map<string, { bytes: Uint8Array; target: string }>,
  numberingMap: Map<string, 'bullet' | 'number'>,
): DocxTable {
  const rows: DocxTableRow[] = [];
  for (const trEl of childElements(tblEl, 'tr')) {
    const cells: DocxTableCell[] = [];
    let colIdx = 0;
    for (const tcEl of childElements(trEl, 'tc')) {
      const tcPr = firstChild(tcEl, 'tcPr');
      const colSpan = Math.max(1, intAttr(firstChild(tcPr, 'gridSpan'), 'val') ?? 1);
      const vMergeEl = firstChild(tcPr, 'vMerge');
      const vMergeVal = vMergeEl ? (attr(vMergeEl, 'val') ?? 'continue').toLowerCase() : null;
      const mergedContinue = vMergeVal === 'continue';

      const shdFill = normalizeHexColor(attr(firstChild(tcPr, 'shd'), 'fill'));
      const fillColor = shdFill && shdFill !== '#ffffff' ? shdFill : undefined;
      const vAlignRaw = attr(firstChild(tcPr, 'vAlign'), 'val')?.toLowerCase();
      const verticalAlign: 'top' | 'center' | 'bottom' | undefined =
        vAlignRaw === 'top' || vAlignRaw === 'center' || vAlignRaw === 'bottom' ? vAlignRaw : undefined;

      if (mergedContinue && rows.length > 0) {
        for (let up = rows.length - 1; up >= 0; up -= 1) {
          const above = rows[up].cells.find(
            (_, idx) => idx === colIdx || (idx < colIdx && idx + rows[up].cells[idx].colSpan > colIdx),
          );
          if (above && !above.mergedSkip) {
            above.rowSpan += 1;
            break;
          }
        }
      }

      const paragraphs = childElements(tcEl, 'p').map((pEl) =>
        parseParagraph(pEl, styles, mediaByRelId, numberingMap),
      );
      if (paragraphs.length === 0) paragraphs.push({ kind: 'paragraph', style: {}, runs: [] });

      cells.push({
        colSpan,
        rowSpan: 1,
        mergedSkip: mergedContinue,
        ...(fillColor ? { fillColor } : {}),
        ...(verticalAlign ? { verticalAlign } : {}),
        paragraphs,
      });
      for (let extra = 1; extra < colSpan; extra += 1) {
        cells.push({ colSpan: 1, rowSpan: 1, mergedSkip: true, paragraphs: [] });
      }
      colIdx += colSpan;
    }
    rows.push({ cells });
  }
  return { kind: 'table', rows };
}

function parsePageSetup(sectPr: XmlElement | null): DocxPageSetup {
  if (!sectPr) return { ...DEFAULT_DOCX_PAGE_SETUP };
  const pgSz = firstChild(sectPr, 'pgSz');
  const pgMar = firstChild(sectPr, 'pgMar');
  const wTwips = intAttr(pgSz, 'w');
  const hTwips = intAttr(pgSz, 'h');
  const orient = attr(pgSz, 'orient')?.toLowerCase();
  const landscape = orient === 'landscape' || Boolean(wTwips && hTwips && wTwips > hTwips);
  return {
    widthHu: wTwips && wTwips > 0 ? wTwips * TWIP_TO_HWP : DEFAULT_DOCX_PAGE_SETUP.widthHu,
    heightHu: hTwips && hTwips > 0 ? hTwips * TWIP_TO_HWP : DEFAULT_DOCX_PAGE_SETUP.heightHu,
    marginLeftHu: (intAttr(pgMar, 'left') ?? 1440) * TWIP_TO_HWP,
    marginRightHu: (intAttr(pgMar, 'right') ?? 1440) * TWIP_TO_HWP,
    marginTopHu: (intAttr(pgMar, 'top') ?? 1440) * TWIP_TO_HWP,
    marginBottomHu: (intAttr(pgMar, 'bottom') ?? 1440) * TWIP_TO_HWP,
    marginHeaderHu: (intAttr(pgMar, 'header') ?? 720) * TWIP_TO_HWP,
    marginFooterHu: (intAttr(pgMar, 'footer') ?? 720) * TWIP_TO_HWP,
    landscape,
  };
}

export async function parseDocxBytes(bytes: Uint8Array): Promise<DocxDocument> {
  const entries = await readZipEntries(bytes);
  const docBytes = entries.get('word/document.xml');
  if (!docBytes) {
    throw new Error('Invalid DOCX file: word/document.xml is missing');
  }
  const styles = parseStyles(entries.get('word/styles.xml'));
  const numberingMap = parseNumberingMap(entries.get('word/numbering.xml'));
  const { mediaByRelId } = parseRelationships(entries.get('word/_rels/document.xml.rels'), entries);
  const docRoot = parseXml(decoder.decode(docBytes));
  const body = firstChild(docRoot, 'body') ?? docRoot;

  const blocks: DocxBlock[] = [];
  for (const child of childElements(body)) {
    if (child.local === 'p') blocks.push(parseParagraph(child, styles, mediaByRelId, numberingMap));
    else if (child.local === 'tbl') blocks.push(parseTable(child, styles, mediaByRelId, numberingMap));
  }
  const sectPr = firstChild(body, 'sectPr') ?? findDescendants(body, 'sectPr').at(-1) ?? null;
  return {
    pageSetup: parsePageSetup(sectPr),
    blocks,
  };
}
