/**
 * Neutral, text-only view of a slide's content in reading order. Shared by the Markdown exporter and
 * the handout builder (pure; no escaping or formatting here).
 *
 * The title element is not part of `blocks` except for extra lines below its first line (a subtitle
 * inside the title box becomes a paragraph block). Empty paragraphs and decorative shapes are skipped.
 */
import { isCircularChartType, type ChartElement, type Slide, type TableElement, type TextAlign } from './slide-model';
import {
  bodyTextElements, cleanText, describeSlideTitle, findTitleElement, paragraphText, readingOrder,
} from './slide-text';

export type ContentBlock =
  | { kind: 'paragraph'; text: string; elementId: string }
  | { kind: 'listItem'; text: string; level: number; ordered: boolean; elementId: string }
  | { kind: 'table'; rows: string[][]; aligns: Array<TextAlign | undefined>; headerRow: boolean; elementId: string }
  | { kind: 'chart'; title: string; chartType: ChartElement['chartType']; categories: string[]; series: Array<{ name: string; values: number[] }>; elementId: string }
  | { kind: 'image'; alt: string; elementId: string };

export interface SlideContent {
  headline: string;
  blocks: ContentBlock[];
  notes: string;
}

function tableBlock(el: TableElement): ContentBlock {
  const cols = Math.max(1, ...el.rows.map((r) => r.cells.length));
  const rows = el.rows.map((r) => Array.from({ length: cols }, (_v, c) => cleanText(r.cells[c]?.text ?? '')));
  const aligns = Array.from({ length: cols }, (_v, c) => el.rows[0]?.cells[c]?.align);
  return { kind: 'table', rows, aligns, headerRow: el.headerRow !== false, elementId: el.id };
}

function chartBlock(el: ChartElement): ContentBlock {
  const series = (isCircularChartType(el.chartType) ? el.series.slice(0, 1) : el.series).map((s) => ({ name: cleanText(s.name), values: [...s.values] }));
  return { kind: 'chart', title: cleanText(el.title), chartType: el.chartType, categories: el.categories.map(cleanText), series, elementId: el.id };
}

/**
 * A chart as a plain table: header row `['', seriesName...]`, then one row per category with the
 * values as short decimal strings (non-finite values become ''). `null` when the chart has no series.
 */
export function chartTableRows(block: Extract<ContentBlock, { kind: 'chart' }>): string[][] | null {
  if (block.series.length === 0) return null;
  const rowCount = Math.max(block.categories.length, ...block.series.map((s) => s.values.length), 0);
  if (rowCount === 0) return null;
  const fmt = (n: number | undefined): string => (n !== undefined && Number.isFinite(n) ? String(Math.round(n * 1e6) / 1e6) : '');
  const rows: string[][] = [['', ...block.series.map((s) => s.name)]];
  for (let i = 0; i < rowCount; i += 1) rows.push([block.categories[i] ?? '', ...block.series.map((s) => fmt(s.values[i]))]);
  return rows;
}

type BodyElement = Extract<Slide['elements'][number], { kind: 'text' | 'shape' }>;

function bodyBlocks(el: BodyElement, skipLine: string | null): ContentBlock[] {
  const out: ContentBlock[] = [];
  let pending = skipLine;
  for (const p of el.paragraphs) {
    let text = cleanText(paragraphText(p)).trim();
    if (pending !== null && text !== '') {
      const lines = text.split(/\r?\n/);
      pending = null;
      text = lines.slice(1).join('\n').trim();
    }
    if (text === '') continue;
    const listed = p.bullet === 'bullet' || p.bullet === 'number';
    out.push(listed
      ? { kind: 'listItem', text, level: Math.max(0, Math.min(8, Math.trunc(p.level ?? 0))), ordered: p.bullet === 'number', elementId: el.id }
      : { kind: 'paragraph', text, elementId: el.id });
  }
  return out;
}

/**
 * The lines of the title element below its first line. They keep what they are: a bulleted or numbered paragraph stays a
 * list item (with its level), a plain paragraph becomes one paragraph block per line.
 */
function titleExtraBlocks(el: BodyElement): ContentBlock[] {
  return bodyBlocks(el, el.id).flatMap((block): ContentBlock[] => {
    if (block.kind !== 'paragraph') return [block];
    return block.text.split(/\r?\n/).filter((line) => line.trim() !== '').map((line) => ({ ...block, text: line.trim() }));
  });
}

export function slideToContent(slide: Slide): SlideContent {
  const blocks: ContentBlock[] = [];
  const title = describeSlideTitle(slide);
  const titleEl = title.source === 'element' ? findTitleElement(slide) : null;
  const bodyIds = new Set(bodyTextElements(slide).map((e) => e.id));
  for (const el of readingOrder(slide.elements)) {
    if (titleEl && el.id === titleEl.id) {
      blocks.push(...titleExtraBlocks(titleEl));
    } else if (bodyIds.has(el.id) && (el.kind === 'text' || el.kind === 'shape')) {
      blocks.push(...bodyBlocks(el, title.source === 'text' && title.elementId === el.id ? title.text : null));
    } else if (el.kind === 'table') blocks.push(tableBlock(el));
    else if (el.kind === 'chart') blocks.push(chartBlock(el));
    else if (el.kind === 'image') blocks.push({ kind: 'image', alt: cleanText(el.alt ?? '').trim(), elementId: el.id });
  }
  return { headline: title.text, blocks, notes: cleanText(slide.notes ?? '').trim() };
}
