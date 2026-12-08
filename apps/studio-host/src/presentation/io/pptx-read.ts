import { attr, childElements, findDescendants, firstChild, parseXml, textContent, type XmlElement } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import {
  createChartElement,
  createId,
  createImageElement,
  createShapeElement,
  createSlideFromLayout,
  createTableElement,
  createTextElement,
  emuToPt,
  type PresentationDeck,
  type ShapePreset,
  type Slide,
  type SlideAspectRatio,
  type SlideElement,
  type SlideTableRow,
  type SlideTransitionType,
  type TextAlign,
  type TextParagraph,
  type TextRun,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { parseChartXml } from './pptx-chart-xml';

function decodeUtf8(bytes: Uint8Array): string {
  return new TextDecoder().decode(bytes);
}

function resolveRelPath(baseDir: string, target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return clean;
  const baseParts = baseDir ? baseDir.split('/').filter(Boolean) : [];
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') baseParts.pop();
    else baseParts.push(seg);
  }
  return baseParts.join('/');
}

function parseRelsMap(entries: Map<string, Uint8Array>, partPath: string): Map<string, string> {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash) : '';
  const name = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  const relsPath = dir ? `${dir}/_rels/${name}.rels` : `_rels/${name}.rels`;
  const raw = entries.get(relsPath);
  const map = new Map<string, string>();
  if (!raw) return map;
  const root = parseXml(decodeUtf8(raw));
  for (const rel of childElements(root, 'Relationship')) {
    const id = attr(rel, 'Id');
    const target = attr(rel, 'Target');
    if (id && target) map.set(id, resolveRelPath(dir, target));
  }
  return map;
}

function bytesToDataUrl(bytes: Uint8Array, path: string): { dataUrl: string; mime: string } {
  const lower = path.toLowerCase();
  const mime = lower.endsWith('.jpg') || lower.endsWith('.jpeg')
    ? 'image/jpeg'
    : lower.endsWith('.webp')
      ? 'image/webp'
      : 'image/png';
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += 0x8000) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + 0x8000)));
  }
  return { dataUrl: `data:${mime};base64,${btoa(parts.join(''))}`, mime };
}

function parseThemeColors(entries: Map<string, Uint8Array>, themePath?: string): Record<string, string> {
  const colors: Record<string, string> = {
    dk1: '#0F172A', lt1: '#FFFFFF', tx1: '#0F172A', bg1: '#FFFFFF',
    dk2: '#334155', lt2: '#F8FAFC', tx2: '#334155', bg2: '#F8FAFC',
    accent1: '#D24726', accent2: '#2563EB', accent3: '#059669',
    accent4: '#D97706', accent5: '#7C3AED', accent6: '#0891B2',
  };
  const bytes = themePath ? entries.get(themePath) : entries.get('ppt/theme/theme1.xml');
  if (!bytes) return colors;
  const scheme = findDescendants(parseXml(decodeUtf8(bytes)), 'clrScheme')[0];
  if (!scheme) return colors;
  for (const child of childElements(scheme)) {
    const val = attr(firstChild(child, 'srgbClr'), 'val') ?? attr(firstChild(child, 'sysClr'), 'lastClr');
    if (val) colors[child.local] = `#${val.toUpperCase()}`;
  }
  colors.tx1 = colors.dk1;
  colors.bg1 = colors.lt1;
  colors.tx2 = colors.dk2;
  colors.bg2 = colors.lt2;
  return colors;
}

function resolveColor(node: XmlElement | null | undefined, scheme: Record<string, string>): string | undefined {
  if (!node) return undefined;
  const srgb = firstChild(node, 'srgbClr');
  const srgbVal = attr(srgb, 'val');
  if (srgbVal) return `#${srgbVal.toUpperCase()}`;
  const sch = firstChild(node, 'schemeClr');
  const schVal = attr(sch, 'val');
  if (schVal && scheme[schVal]) return scheme[schVal];
  return undefined;
}

function parseAlign(val?: string): TextAlign {
  if (val === 'ctr' || val === 'center') return 'center';
  if (val === 'r' || val === 'right') return 'right';
  return 'left';
}

function parseParagraphs(txBody: XmlElement | null | undefined, scheme: Record<string, string>): TextParagraph[] {
  if (!txBody) return [];
  const paragraphs: TextParagraph[] = [];
  for (const pNode of childElements(txBody, 'p')) {
    const pPr = firstChild(pNode, 'pPr');
    const bullet = firstChild(pPr, 'buChar')
      ? 'bullet'
      : firstChild(pPr, 'buAutoNum')
        ? 'number'
        : 'none';
    const align = parseAlign(attr(pPr, 'algn'));
    const runs: TextRun[] = [];
    for (const child of childElements(pNode)) {
      if (child.local === 'r' || child.local === 'fld') {
        const t = textContent(firstChild(child, 't'));
        const rPr = firstChild(child, 'rPr');
        const szAttr = Number.parseInt(attr(rPr, 'sz') ?? '', 10);
        const fontSize = Number.isFinite(szAttr) && szAttr > 0 ? Math.round(szAttr / 100) : 16;
        const ff = attr(firstChild(rPr, 'ea') ?? firstChild(rPr, 'latin'), 'typeface');
        const color = resolveColor(firstChild(rPr, 'solidFill'), scheme) ?? '#1E293B';
        runs.push({
          text: t,
          fontSize,
          fontFamily: ff || '맑은 고딕',
          bold: attr(rPr, 'b') === '1',
          italic: attr(rPr, 'i') === '1',
          underline: Boolean(attr(rPr, 'u') && attr(rPr, 'u') !== 'none'),
          strikethrough: Boolean(attr(rPr, 'strike') && attr(rPr, 'strike') !== 'noStrike'),
          color,
        });
      } else if (child.local === 'br') {
        runs.push({ text: '\n', fontSize: 16 });
      }
    }
    if (runs.length === 0) runs.push({ text: '', fontSize: 16 });
    paragraphs.push({ align, bullet, lineHeight: 1.25, runs });
  }
  return paragraphs;
}

const OOXML_TO_PRESET: Record<string, ShapePreset> = {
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
  wedgeRoundRectCallout: 'callout',
  line: 'line',
};

function readBox(xfrm: XmlElement | null | undefined, ox = 0, oy = 0, sx = 1, sy = 1) {
  const off = firstChild(xfrm, 'off');
  const ext = firstChild(xfrm, 'ext');
  const x = ox + emuToPt(Number.parseFloat(attr(off, 'x') ?? '0') || 0) * sx;
  const y = oy + emuToPt(Number.parseFloat(attr(off, 'y') ?? '0') || 0) * sy;
  const w = Math.max(16, emuToPt(Number.parseFloat(attr(ext, 'cx') ?? '914400') || 914400) * sx);
  const h = Math.max(12, emuToPt(Number.parseFloat(attr(ext, 'cy') ?? '457200') || 457200) * sy);
  const rot = (Number.parseFloat(attr(xfrm, 'rot') ?? '0') || 0) / 60000;
  return { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h), rotation: Math.round(rot) };
}

function collectElements(
  treeNode: XmlElement | null | undefined,
  entries: Map<string, Uint8Array>,
  rels: Map<string, string>,
  scheme: Record<string, string>,
  themeBg: string,
  elements: SlideElement[],
  ox = 0,
  oy = 0,
  sx = 1,
  sy = 1,
): void {
  if (!treeNode) return;
  const theme = getSlideTheme('clean');
  for (const node of childElements(treeNode)) {
    if (node.local === 'grpSp') {
      const grpXfrm = firstChild(firstChild(node, 'grpSpPr'), 'xfrm');
      const box = readBox(grpXfrm, ox, oy, sx, sy);
      const chOff = firstChild(grpXfrm, 'chOff');
      const chExt = firstChild(grpXfrm, 'chExt');
      const cx = emuToPt(Number.parseFloat(attr(chOff, 'x') ?? '0') || 0);
      const cy = emuToPt(Number.parseFloat(attr(chOff, 'y') ?? '0') || 0);
      const cw = emuToPt(Number.parseFloat(attr(chExt, 'cx') ?? '0') || 0) || box.w;
      const ch = emuToPt(Number.parseFloat(attr(chExt, 'cy') ?? '0') || 0) || box.h;
      const nextSx = box.w / cw;
      const nextSy = box.h / ch;
      collectElements(node, entries, rels, scheme, themeBg, elements, box.x - cx * nextSx, box.y - cy * nextSy, nextSx, nextSy);
      continue;
    }

    const zIndex = elements.length + 1;
    if (node.local === 'sp' || node.local === 'cxnSp') {
      const nv = firstChild(node, 'nvSpPr') ?? firstChild(node, 'nvCxnSpPr');
      const cNvPr = firstChild(nv, 'cNvPr');
      const cNvSpPr = firstChild(nv, 'cNvSpPr');
      const spPr = firstChild(node, 'spPr');
      const box = readBox(firstChild(spPr, 'xfrm'), ox, oy, sx, sy);
      const prst = attr(firstChild(spPr, 'prstGeom'), 'prst') ?? 'rect';
      const fillClr = resolveColor(firstChild(spPr, 'solidFill'), scheme);
      const ln = firstChild(spPr, 'ln');
      const strokeClr = resolveColor(firstChild(ln, 'solidFill'), scheme);
      const strokeW = ln ? (Number.parseFloat(attr(ln, 'w') ?? '12700') || 12700) / 12700 : 0;
      const paragraphs = parseParagraphs(firstChild(node, 'txBody'), scheme);
      const txBox = attr(cNvSpPr, 'txBox') === '1' || node.local === 'sp' && !firstChild(spPr, 'solidFill') && !firstChild(spPr, 'gradFill') && prst === 'rect' && !strokeClr;

      if (txBox && paragraphs.length > 0) {
        elements.push(createTextElement({
          ...box,
          zIndex,
          name: attr(cNvPr, 'name') || '텍스트',
          ...(fillClr ? { fill: fillClr } : {}),
          ...(strokeClr ? { stroke: strokeClr, strokeWidth: strokeW } : {}),
          paragraphs,
        }));
      } else {
        const isArrow = node.local === 'cxnSp' && Boolean(firstChild(ln, 'tailEnd'));
        const preset: ShapePreset = isArrow ? 'arrowLine' : (OOXML_TO_PRESET[prst] ?? 'rect');
        elements.push(createShapeElement(preset, theme, {
          ...box,
          zIndex,
          name: attr(cNvPr, 'name') || preset,
          fill: fillClr ?? (preset === 'line' || preset === 'arrowLine' ? 'none' : theme.accent1),
          stroke: strokeClr ?? 'none',
          strokeWidth: strokeW,
          paragraphs,
        }));
      }
    } else if (node.local === 'pic') {
      const spPr = firstChild(node, 'spPr');
      const box = readBox(firstChild(spPr, 'xfrm'), ox, oy, sx, sy);
      const blip = firstChild(firstChild(node, 'blipFill'), 'blip');
      const embed = attr(blip, 'r:embed') ?? attr(blip, 'embed');
      const mediaPath = embed ? rels.get(embed) : undefined;
      const mediaBytes = mediaPath ? entries.get(mediaPath) : undefined;
      if (mediaPath && mediaBytes) {
        const { dataUrl, mime } = bytesToDataUrl(mediaBytes, mediaPath);
        elements.push(createImageElement(dataUrl, mime, { ...box, zIndex }));
      }
    } else if (node.local === 'graphicFrame') {
      const box = readBox(firstChild(node, 'xfrm'), ox, oy, sx, sy);
      const tblNode = findDescendants(node, 'tbl')[0];
      if (tblNode) {
        const rows: SlideTableRow[] = childElements(tblNode, 'tr').map((tr) => ({
          height: Math.max(24, Math.round(emuToPt(Number.parseFloat(attr(tr, 'h') ?? '457200') || 457200))),
          cells: childElements(tr, 'tc').map((tc) => {
            const tcPr = firstChild(tc, 'tcPr');
            const firstPara = findDescendants(tc, 'p')[0];
            const firstRPr = findDescendants(tc, 'rPr')[0];
            return {
              text: childElements(tc, 'txBody').map((tb) => textContent(tb)).join('').trim(),
              fill: resolveColor(firstChild(tcPr, 'solidFill'), scheme),
              color: resolveColor(firstChild(firstRPr, 'solidFill'), scheme) ?? '#1E293B',
              bold: attr(firstRPr, 'b') === '1',
              align: parseAlign(attr(firstChild(firstPara, 'pPr'), 'algn')),
            };
          }),
        }));
        const colWidths = childElements(firstChild(tblNode, 'tblGrid'), 'gridCol')
          .map((col) => Math.max(40, Math.round(emuToPt(Number.parseFloat(attr(col, 'w') ?? '1270000') || 1270000))));
        if (rows.length > 0) {
          elements.push({ ...createTableElement([[]], theme, box), zIndex, rows, colWidths: colWidths.length ? colWidths : [120] });
        }
        continue;
      }
      const chartNode = findDescendants(node, 'chart')[0];
      const chartRid = attr(chartNode, 'r:id') ?? attr(chartNode, 'id');
      const chartPath = chartRid ? rels.get(chartRid) : undefined;
      const chartBytes = chartPath ? entries.get(chartPath) : undefined;
      if (chartBytes) {
        const parsedChart = parseChartXml(decodeUtf8(chartBytes));
        elements.push(createChartElement(parsedChart.chartType, theme, 'ko', { ...box, zIndex, ...parsedChart }));
      }
    }
  }
}

export async function readPptxBytes(bytes: Uint8Array, fileName = 'presentation.pptx'): Promise<PresentationDeck> {
  const entries = await readZipEntries(bytes);
  const presBytes = entries.get('ppt/presentation.xml');
  if (!presBytes) throw new Error('ppt/presentation.xml을 찾을 수 없는 PPTX 파일입니다.');

  const presRoot = parseXml(decodeUtf8(presBytes));
  const presRels = parseRelsMap(entries, 'ppt/presentation.xml');
  const sldSz = firstChild(presRoot, 'sldSz');
  const slideWidthPt = Math.max(320, Math.round(emuToPt(Number.parseFloat(attr(sldSz, 'cx') ?? '12192000') || 12192000)));
  const slideHeightPt = Math.max(240, Math.round(emuToPt(Number.parseFloat(attr(sldSz, 'cy') ?? '6858000') || 6858000)));
  const aspectRatio: SlideAspectRatio = Math.abs(slideWidthPt / slideHeightPt - 4 / 3) < 0.08 ? '4:3' : '16:9';

  const themeTarget = [...presRels.values()].find((p) => p.includes('theme')) ?? 'ppt/theme/theme1.xml';
  const scheme = parseThemeColors(entries, themeTarget);
  const theme = getSlideTheme('clean');

  const slidePaths: string[] = [];
  for (const sldId of childElements(firstChild(presRoot, 'sldIdLst'), 'sldId')) {
    const rId = attr(sldId, 'r:id') ?? attr(sldId, 'id');
    const path = rId ? presRels.get(rId) : undefined;
    if (path && entries.has(path)) slidePaths.push(path);
  }
  if (slidePaths.length === 0) {
    for (const key of [...entries.keys()].sort()) {
      if (/^ppt\/slides\/slide\d+\.xml$/i.test(key)) slidePaths.push(key);
    }
  }

  const slides: Slide[] = slidePaths.map((slidePath, idx) => {
    const sldRoot = parseXml(decodeUtf8(entries.get(slidePath)!));
    const slideRels = parseRelsMap(entries, slidePath);
    const cSld = firstChild(sldRoot, 'cSld');
    const bgNode = firstChild(firstChild(cSld, 'bg'), 'bgPr');
    const bg = resolveColor(firstChild(bgNode, 'solidFill'), scheme);
    const elements: SlideElement[] = [];
    collectElements(firstChild(cSld, 'spTree'), entries, slideRels, scheme, bg ?? '#FFFFFF', elements);

    const transNode = firstChild(sldRoot, 'transition');
    let transition: SlideTransitionType = 'none';
    if (transNode) {
      if (firstChild(transNode, 'push')) transition = 'push';
      else if (firstChild(transNode, 'wipe')) transition = 'wipe';
      else if (firstChild(transNode, 'zoom')) transition = 'zoom';
      else transition = 'fade';
    }

    const notesPath = [...slideRels.values()].find((p) => p.includes('notesSlide'));
    let notes = '';
    if (notesPath && entries.has(notesPath)) {
      const notesRoot = parseXml(decodeUtf8(entries.get(notesPath)!));
      notes = findDescendants(notesRoot, 't').map((t) => textContent(t)).join('\n').trim();
    }

    return {
      id: createId('sld'),
      title: attr(cSld, 'name') || `슬라이드 ${idx + 1}`,
      layout: 'title-content',
      ...(bg ? { bg } : {}),
      transition,
      transitionMs: 350,
      notes,
      elements,
    };
  });

  return {
    title: fileName,
    aspectRatio,
    slideWidthPt,
    slideHeightPt,
    themeId: theme.id,
    slides: slides.length > 0 ? slides : [createSlideFromLayout('title', theme, 'ko', slideWidthPt, slideHeightPt)],
    activeSlideIndex: 0,
  };
}
