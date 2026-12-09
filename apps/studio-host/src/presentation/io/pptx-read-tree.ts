/**
 * The shape tree (`p:spTree`, groups, alternate content) of a slide -> slide elements (pure).
 *
 * Every object the model has no place for is counted in the import report instead of vanishing: SmartArt / OLE frames,
 * ink, charts without data, pictures whose part is missing.
 */
import { attr, childElements, findDescendants, firstChild, type XmlElement } from '../../core/docx/xml';
import { createChartElement, type SlideElement } from '../model/slide-model';
import { decodeUtf8 } from './pptx-read-package';
import { parseChartXml } from './pptx-chart-xml';
import { withElementMarker } from './pptx-hop-ext';
import { groupTransform, IDENTITY_TRANSFORM, readBox, type BoxTransform, type ReadContext } from './pptx-read-context';
import { readPicture } from './pptx-read-media';
import { readShapeNode } from './pptx-read-shapes';
import { readTable } from './pptx-read-table';

const SHAPE_NODES: ReadonlySet<string> = new Set(['sp', 'cxnSp']);
const IGNORED_NODES: ReadonlySet<string> = new Set(['nvGrpSpPr', 'grpSpPr', 'extLst']);

function readChartFrame(frame: XmlElement, ctx: ReadContext, tf: BoxTransform, zIndex: number): SlideElement | null {
  const chartNode = findDescendants(frame, 'chart')[0];
  const rId = attr(chartNode, 'r:id') ?? attr(chartNode, 'id');
  const path = rId ? ctx.rels.get(rId) : undefined;
  const bytes = path ? ctx.entries.get(path) : undefined;
  const parsed = bytes ? parseChartXml(decodeUtf8(bytes)) : null;
  if (!parsed) return null;
  const { approximated, ...chart } = parsed;
  // the slide renderer draws every bar / line / area group side by side: a stacked chart keeps its data and its stacking
  // for the next save, but is shown as the closest kind, so it is part of the one notice too
  if (approximated || chart.grouping) ctx.report.approximatedCharts += 1;
  const cNvPr = firstChild(firstChild(frame, 'nvGraphicFramePr'), 'cNvPr');
  const name = attr(cNvPr, 'name');
  const element = createChartElement(chart.chartType, ctx.theme, 'ko', {
    ...readBox(firstChild(frame, 'xfrm'), tf),
    zIndex,
    ...(name ? { name } : {}),
    ...chart,
  });
  return withElementMarker(element, cNvPr);
}

function readFrame(frame: XmlElement, ctx: ReadContext, tf: BoxTransform, zIndex: number): SlideElement | null {
  const tbl = findDescendants(frame, 'tbl')[0];
  if (tbl) return readTable(frame, tbl, ctx, tf, zIndex);
  return findDescendants(frame, 'chart')[0] ? readChartFrame(frame, ctx, tf, zIndex) : null;
}

/** The children of `mc:AlternateContent` to read: the fallback (what a reader without the extension sees), else nothing. */
function alternateChildren(node: XmlElement): XmlElement[] {
  const fallback = firstChild(node, 'Fallback');
  return fallback ? childElements(fallback) : [];
}

function readNode(node: XmlElement, ctx: ReadContext, tf: BoxTransform, out: SlideElement[]): void {
  if (IGNORED_NODES.has(node.local)) return;
  if (node.local === 'grpSp') {
    readTree(node, ctx, groupTransform(node, tf), out);
    return;
  }
  if (node.local === 'AlternateContent') {
    const inner = alternateChildren(node);
    if (inner.length === 0) ctx.report.skippedObjects += 1;
    for (const child of inner) readNode(child, ctx, tf, out);
    return;
  }
  const zIndex = out.length + 1;
  let element: SlideElement | null = null;
  if (SHAPE_NODES.has(node.local)) element = readShapeNode(node, ctx, tf, zIndex);
  else if (node.local === 'pic') {
    element = readPicture(node, ctx, tf, zIndex);
    if (!element) ctx.report.skippedObjects += 1;
  } else if (node.local === 'graphicFrame') {
    element = readFrame(node, ctx, tf, zIndex);
    if (!element) ctx.report.skippedObjects += 1;
  } else ctx.report.skippedObjects += 1;
  if (element) out.push(element);
}

/** Appends the elements of `tree` (a `p:spTree` or `p:grpSp`) to `out`, z-order = document order. */
export function readTree(tree: XmlElement | null | undefined, ctx: ReadContext, tf: BoxTransform = IDENTITY_TRANSFORM, out: SlideElement[] = []): SlideElement[] {
  for (const node of childElements(tree)) readNode(node, ctx, tf, out);
  return out;
}
