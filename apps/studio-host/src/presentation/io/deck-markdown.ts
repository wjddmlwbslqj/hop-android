/**
 * Deck -> Markdown (CommonMark + GFM tables), pure.
 *
 *   # Deck title                      (omitted when headingLevel is 1 or includeDeckTitle is false)
 *   ## 1. Slide headline
 *   ![headline](thumbnail)            (only when `thumbnails[slideId]` is a safe image URL)
 *   paragraphs, "- " / "1. " lists (nested by TextParagraph.level), GFM tables, chart data tables
 *   > **Notes** ...                   (blockquote, only when includeNotes and the slide has notes)
 *   ---                               (between slides)
 *
 * Everything the author typed is escaped (see markdown-escape.ts); thumbnails/image paths are
 * validated (no javascript:, no non-image data URLs). Tables always use their first row as the GFM
 * header row because GFM tables require one. Charts become a small table (categories x series).
 */
import type { PresentationDeck, Slide } from '../model/slide-model';
import { chartTableRows, slideToContent, type ContentBlock } from '../model/slide-content';
import { deckTitleWithoutExtension } from '../model/slide-text';
import {
  escapeMarkdownAlt, escapeMarkdownBlockStart, escapeMarkdownCell, escapeMarkdownHeading, escapeMarkdownLine,
  escapeMarkdownParagraph, safeMarkdownImageUrl,
} from './markdown-escape';

export interface DeckMarkdownLabels {
  /** Word shown above the speaker notes, e.g. "Notes". */
  notes: string;
  /** "Slide 3": used for untitled slides and thumbnail alt text. */
  slide?: (index1: number) => string;
}

export interface DeckMarkdownOptions {
  includeNotes: boolean;
  labels: DeckMarkdownLabels;
  /** slideId -> data URL (data:image/png;base64,...) or relative path such as images/slide-001.png. */
  thumbnails?: Readonly<Record<string, string>>;
  /** Link for picture elements (e.g. extracted media files). Without it pictures are skipped. */
  imagePath?: (slideId: string, elementId: string) => string | null;
  /** Heading level of slide headlines, 1..4 (default 2). */
  headingLevel?: 1 | 2 | 3 | 4;
  includeDeckTitle?: boolean;
  /** "## 3. Title" (default true). */
  slideNumbers?: boolean;
  /** Horizontal rule between slides (default true). */
  separators?: boolean;
}

const INDENT = '    ';

function renderList(items: Array<Extract<ContentBlock, { kind: 'listItem' }>>): string {
  const counters: number[] = [];
  const lines: string[] = [];
  let prev = -1;
  for (const item of items) {
    const level = Math.max(0, Math.min(item.level, prev + 1, 6));
    prev = level;
    counters.length = level + 1;
    let marker = '-';
    if (item.ordered) {
      counters[level] = (counters[level] ?? 0) + 1;
      marker = `${counters[level]}.`;
    } else {
      counters[level] = 0;
    }
    const text = escapeMarkdownBlockStart(escapeMarkdownLine(item.text));
    lines.push(`${INDENT.repeat(level)}${marker} ${text}`);
  }
  return lines.join('\n');
}

const ALIGN_ROW: Record<string, string> = { left: ':---', center: ':---:', right: '---:' };

function renderTable(rows: string[][], aligns: Array<string | undefined>): string {
  if (rows.length === 0) return '';
  const cols = Math.max(1, ...rows.map((r) => r.length));
  const line = (cells: string[]): string => `| ${Array.from({ length: cols }, (_v, c) => escapeMarkdownCell(cells[c] ?? '') || ' ').join(' | ')} |`;
  const sep = `| ${Array.from({ length: cols }, (_v, c) => ALIGN_ROW[aligns[c] ?? ''] ?? '---').join(' | ')} |`;
  return [line(rows[0]), sep, ...rows.slice(1).map(line)].join('\n');
}

function renderChart(block: Extract<ContentBlock, { kind: 'chart' }>): string {
  const head = block.title ? `**${escapeMarkdownLine(block.title)}**\n\n` : '';
  const rows = chartTableRows(block);
  return rows ? head + renderTable(rows, ['left', ...block.series.map(() => 'right')]) : head.trim();
}

function renderQuote(label: string, notes: string): string {
  const body = notes.split(/\r?\n/).map((l) => escapeMarkdownBlockStart(escapeMarkdownLine(l)));
  const lines = [`**${escapeMarkdownLine(label)}**`, '', ...body];
  return lines.map((l) => (l === '' ? '>' : `> ${l}`)).join('\n');
}

function renderBlocks(slide: Slide, blocks: ContentBlock[], o: DeckMarkdownOptions): string[] {
  const chunks: string[] = [];
  let list: Array<Extract<ContentBlock, { kind: 'listItem' }>> = [];
  const flush = (): void => { if (list.length) { chunks.push(renderList(list)); list = []; } };
  for (const b of blocks) {
    if (b.kind === 'listItem') { list.push(b); continue; }
    flush();
    if (b.kind === 'paragraph') chunks.push(escapeMarkdownParagraph(b.text));
    else if (b.kind === 'table') chunks.push(renderTable(b.rows, b.aligns));
    else if (b.kind === 'chart') chunks.push(renderChart(b));
    else if (b.kind === 'image') {
      const url = o.imagePath ? safeMarkdownImageUrl(o.imagePath(slide.id, b.elementId) ?? '') : null;
      if (url) chunks.push(`![${escapeMarkdownAlt(b.alt)}](${url})`);
    }
  }
  flush();
  return chunks.filter((c) => c.trim() !== '');
}

export function slideToMarkdown(slide: Slide, index1: number, o: DeckMarkdownOptions): string {
  const content = slideToContent(slide);
  const level = o.headingLevel ?? 2;
  const name = content.headline || o.labels.slide?.(index1) || '';
  const headingText = o.slideNumbers === false ? name : `${index1}. ${name}`.trim();
  const chunks = [`${'#'.repeat(level)} ${escapeMarkdownHeading(headingText || String(index1))}`];
  const thumb = o.thumbnails?.[slide.id];
  const thumbUrl = thumb ? safeMarkdownImageUrl(thumb) : null;
  if (thumbUrl) chunks.push(`![${escapeMarkdownAlt(content.headline || o.labels.slide?.(index1) || String(index1))}](${thumbUrl})`);
  chunks.push(...renderBlocks(slide, content.blocks, o));
  if (o.includeNotes && content.notes) chunks.push(renderQuote(o.labels.notes, content.notes));
  return chunks.join('\n\n');
}

export function deckToMarkdown(deck: PresentationDeck, options: DeckMarkdownOptions): string {
  const parts: string[] = [];
  const level = options.headingLevel ?? 2;
  const title = deckTitleWithoutExtension(deck);
  if ((options.includeDeckTitle ?? level > 1) && title !== '' && level > 1) parts.push(`# ${escapeMarkdownHeading(title)}`);
  const slides = deck.slides.map((s, i) => slideToMarkdown(s, i + 1, options));
  const sep = options.separators === false ? '\n\n' : '\n\n---\n\n';
  const body = slides.join(sep);
  if (body) parts.push(body);
  return `${parts.join('\n\n')}\n`;
}
