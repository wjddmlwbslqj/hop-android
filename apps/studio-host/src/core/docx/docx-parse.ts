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
  DEFAULT_DOCX_PAGE_SETUP,
  EMU_PER_HWP,
  TWIP_TO_HWP,
  imageExtensionFromTarget,
  normalizeHexColor,
  readImageDimensions,
  type DocxBlock,
  type DocxDocument,
  type DocxImage,
  type DocxPageSetup,
  type DocxParagraph,
  type DocxRun,
  type DocxRunStyle,
  type DocxTable,
  type DocxTableCell,
  type DocxTableRow,
} from './docx-model';
import {
  intAttr,
  parseParaStyle,
  parseRunStyle,
  parseStyles,
  type NumberingKinds,
  type ParsedStyles,
} from './docx-styles';

const decoder = new TextDecoder('utf-8');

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
    // the description is the author's alt text: never invent one from the picture name or media file name
    alt: attr(docPr, 'descr') ?? '',
  };
}

function parseNumberingMap(bytes: Uint8Array | undefined): NumberingKinds {
  const numMap: NumberingKinds = new Map();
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
  styles: ParsedStyles,
  mediaByRelId: Map<string, { bytes: Uint8Array; target: string }>,
  numberingMap: NumberingKinds,
): DocxParagraph {
  const pPr = firstChild(pEl, 'pPr');
  const { style: ownPara, styleId } = parseParaStyle(pPr, numberingMap);
  const baseStyle = (styleId && styles.paragraph[styleId]) || styles.defaultParagraph;
  const runs: DocxRun[] = [];
  let pageBreakBefore = ownPara.pageBreakBefore === true || baseStyle.para.pageBreakBefore === true;

  for (const child of childElements(pEl)) {
    const rNodes =
      child.local === 'r'
        ? [child]
        : child.local === 'hyperlink'
          ? childElements(child, 'r')
          : [];
    for (const rEl of rNodes) {
      const rPr = firstChild(rEl, 'rPr');
      // character style (w:rStyle) sits between the paragraph style and the run's own properties
      const charStyle = styles.character[attr(firstChild(rPr, 'rStyle'), 'val') ?? ''];
      const runStyle: DocxRunStyle = { ...baseStyle.run, ...charStyle, ...parseRunStyle(rPr) };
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
      ...baseStyle.para,
      ...ownPara,
      ...(pageBreakBefore ? { pageBreakBefore: true } : {}),
    },
    runs,
    baseRun: baseStyle.run,
  };
}

function parseTable(
  tblEl: XmlElement,
  styles: ParsedStyles,
  mediaByRelId: Map<string, { bytes: Uint8Array; target: string }>,
  numberingMap: NumberingKinds,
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
  const numberingMap = parseNumberingMap(entries.get('word/numbering.xml'));
  const styles = parseStyles(entries.get('word/styles.xml'), numberingMap);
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
    defaults: styles.defaults,
  };
}
