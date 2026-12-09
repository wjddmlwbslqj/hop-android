/**
 * Handout model -> `DocxDocument` (pure). The result can go straight to `hydrateDocxDocumentIntoWasm`
 * or to the DOCX exporter.
 *
 * Contracts that come from the hydrator (`core/docx/docx-import.ts`):
 *  - Pictures are only placed in TOP-LEVEL paragraphs (never in table cells): one image run per paragraph.
 *  - `pageBreakBefore` is realised by splitting the previous paragraph, so it must never follow a table
 *    directly: every table is followed by an empty spacer paragraph.
 *  - Lists use `listType`/`listLevel` (0..6); numbered items share one numbering sequence.
 *
 * Heading levels map to the built-in styles: 1 -> Title, 2 -> Heading1, 3 -> Heading2.
 */
import {
  BUILTIN_DOCX_STYLES,
  DEFAULT_DOCX_PAGE_SETUP,
  type DocxAlignment,
  type DocxBlock,
  type DocxDocument,
  type DocxImage,
  type DocxPageSetup,
  type DocxParagraph,
  type DocxParagraphStyle,
  type DocxRunStyle,
  type DocxTable,
} from '../../core/docx/docx-model';
import { cleanText } from '../model/slide-text';
import type { HandoutBlock } from './deck-handout';

export interface HandoutImage {
  bytes: Uint8Array;
  widthPx: number;
  heightPx: number;
  ext?: DocxImage['ext'];
}

export interface HandoutDocxOptions {
  /** slideId -> rendered thumbnail. Slides without an entry (or with unusable pixels) get no picture. */
  images: ReadonlyMap<string, HandoutImage>;
  pageSetup?: DocxPageSetup;
  /** Replaces the built-in style font for every run. */
  fontFamily?: string;
}

const HEADING_STYLE = { 1: 'Title', 2: 'Heading1', 3: 'Heading2' } as const;
const TABLE_FONT_HU = 1000;
const HEADER_FILL = '#e7eef7';
const NOTE_COLOR = '#595959';
const MAX_LIST_LEVEL = 6;

interface Ctx {
  options: HandoutDocxOptions;
  contentWidthHu: number;
  out: DocxBlock[];
  pendingBreak: boolean;
}

function runStyle(ctx: Ctx, base: DocxRunStyle, extra: DocxRunStyle = {}): DocxRunStyle {
  return { ...base, ...(ctx.options.fontFamily ? { fontFamily: ctx.options.fontFamily } : {}), ...extra };
}

function push(ctx: Ctx, paragraph: DocxParagraph): void {
  if (ctx.pendingBreak) {
    paragraph.style = { ...paragraph.style, pageBreakBefore: true };
    ctx.pendingBreak = false;
  }
  ctx.out.push(paragraph);
}

function textParagraph(ctx: Ctx, text: string, run: DocxRunStyle, style: DocxParagraphStyle): DocxParagraph {
  return { kind: 'paragraph', style, runs: [{ text: cleanText(text), style: runStyle(ctx, run) }] };
}

function pushNormal(ctx: Ctx, block: Extract<HandoutBlock, { kind: 'paragraph' }>): void {
  const base = BUILTIN_DOCX_STYLES.Normal;
  const extra: DocxRunStyle = block.tone === 'strong' ? { bold: true } : block.tone === 'note' ? { italic: true, textColor: NOTE_COLOR } : {};
  push(ctx, textParagraph(ctx, block.text, { ...base.run, ...extra }, { ...base.para, spacingAfterHu: 400 }));
}

function pushList(ctx: Ctx, block: Extract<HandoutBlock, { kind: 'list' }>): void {
  const base = BUILTIN_DOCX_STYLES.Normal;
  for (const item of block.items) {
    const listLevel = Math.max(0, Math.min(MAX_LIST_LEVEL, Math.trunc(item.level)));
    push(ctx, textParagraph(ctx, item.text, base.run, { ...base.para, spacingAfterHu: 200, listType: item.ordered ? 'number' : 'bullet', listLevel }));
  }
}

function cellParagraphs(ctx: Ctx, text: string, header: boolean, align: DocxAlignment | undefined): DocxParagraph[] {
  const style: DocxParagraphStyle = { ...(align ? { alignment: align } : {}), lineSpacingPercent: 110 };
  const run = runStyle(ctx, BUILTIN_DOCX_STYLES.Normal.run, { fontSizeHu: TABLE_FONT_HU, ...(header ? { bold: true } : {}) });
  const lines = cleanText(text).split(/\r?\n|\r/);
  return lines.map((line) => ({ kind: 'paragraph' as const, style: { ...style }, runs: line === '' ? [] : [{ text: line, style: run }] }));
}

function pushTable(ctx: Ctx, block: Extract<HandoutBlock, { kind: 'table' }>): void {
  const cols = Math.max(1, ...block.rows.map((r) => r.length));
  const table: DocxTable = {
    kind: 'table',
    rows: block.rows.map((row, r) => {
      const header = block.headerRow && r === 0;
      return {
        cells: Array.from({ length: cols }, (_v, c) => ({
          colSpan: 1,
          rowSpan: 1,
          mergedSkip: false,
          ...(header ? { fillColor: HEADER_FILL } : {}),
          paragraphs: cellParagraphs(ctx, row[c] ?? '', header, block.aligns[c]),
        })),
      };
    }),
  };
  if (ctx.pendingBreak) {
    ctx.out.push({ kind: 'paragraph', style: { pageBreakBefore: true }, runs: [] });
    ctx.pendingBreak = false;
  }
  ctx.out.push(table, { kind: 'paragraph', style: { spacingAfterHu: 400 }, runs: [] });
}

function pushImage(ctx: Ctx, block: Extract<HandoutBlock, { kind: 'image' }>): void {
  const img = ctx.options.images.get(block.slideId);
  if (!img || img.bytes.length === 0 || !(img.widthPx > 0) || !(img.heightPx > 0)) return;
  const fraction = Number.isFinite(block.widthFraction) ? Math.max(0.05, Math.min(1, block.widthFraction)) : 0.5;
  const widthHu = Math.max(1, Math.round(ctx.contentWidthHu * fraction));
  const heightHu = Math.max(1, Math.round((widthHu * img.heightPx) / img.widthPx));
  const image: DocxImage = {
    bytes: img.bytes, ext: img.ext ?? 'png', widthHu, heightHu,
    natWidthPx: Math.round(img.widthPx), natHeightPx: Math.round(img.heightPx), alt: cleanText(block.alt),
  };
  push(ctx, { kind: 'paragraph', style: { spacingAfterHu: 400 }, runs: [{ text: '', style: {}, image }] });
}

export function handoutToDocxDocument(blocks: readonly HandoutBlock[], options: HandoutDocxOptions): DocxDocument {
  const pageSetup = options.pageSetup ?? DEFAULT_DOCX_PAGE_SETUP;
  const ctx: Ctx = {
    options,
    contentWidthHu: Math.max(1, pageSetup.widthHu - pageSetup.marginLeftHu - pageSetup.marginRightHu),
    out: [],
    pendingBreak: false,
  };
  for (const block of blocks) {
    if (block.kind === 'pageBreak') ctx.pendingBreak = ctx.out.length > 0;
    else if (block.kind === 'heading') {
      const preset = BUILTIN_DOCX_STYLES[HEADING_STYLE[block.level]];
      push(ctx, textParagraph(ctx, block.text, preset.run, preset.para));
    } else if (block.kind === 'paragraph') pushNormal(ctx, block);
    else if (block.kind === 'list') pushList(ctx, block);
    else if (block.kind === 'table') pushTable(ctx, block);
    else pushImage(ctx, block);
  }
  return { pageSetup: { ...pageSetup }, blocks: ctx.out };
}
