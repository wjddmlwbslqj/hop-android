/**
 * The three slide exports behind the export dialog and the `slide:export-*` commands:
 *
 *   markdown  -> `<title>.md` (or `<title>.zip` = the .md plus `images/slide-NNN.png` when images are on)
 *   handout   -> a NEW Word document in the document workspace (hub kind `doc.open-docx`), one thumbnail per slide
 *   png-zip   -> `<title>-slides.zip` with `slide-NNN.png`, built by the existing `buildSlidesZip`
 *
 * Everything works on a snapshot of the deck taken at the start, so an edit or undo while the images are rendered
 * cannot produce a half-old, half-new file. Delivery and the hand-over to the document workspace are injected, which
 * keeps the flow testable and reuses the same save helpers as the PPTX / PNG export. Document text is never logged.
 */
import { writeZipEntries } from '../../core/docx/zip';
import type { DocxDocument } from '../../core/docx/docx-model';
import { buildSlidesZip } from '../../host/deckcraft/export-images';
import type { TransferResult } from '../../host/workspace-transfer';
import { buildHandoutModel, handoutToDocxDocument, type HandoutImage } from '../io/deck-handout';
import { deckToMarkdown } from '../io/deck-markdown';
import {
  exportFileNames, markdownBundleEntries, MAX_BUNDLE_BYTES, planRasterScale, slideImageName, slideImagePath,
  type ExportFileNames, type ExportPlatform, type RasterPurpose,
} from '../io/export-files';
import type { SlideExportOptions } from '../model/export-options';
import { cloneDeck, type PresentationDeck } from '../model/slide-model';
import { renderSlideImages, type RenderSlidesOptions, type RenderSlidesResult } from './slide-export-render';

export type ExportTranslate = (key: string, params?: Record<string, string | number>) => string;

export type ExportProgress = { phase: 'render'; done: number; total: number } | { phase: 'build' };

export type ExportOutcome =
  | { kind: 'saved'; fileName: string; skipped: number }
  | { kind: 'opened'; fileName: string; skipped: number }
  | { kind: 'cancelled' }
  | { kind: 'error'; message: string };

export interface ExportActionDeps {
  getDeck(): PresentationDeck;
  /** same helper as the PPTX / PNG export: Android share sheet, else a download */
  deliver(bytes: Uint8Array, fileName: string, mime: string): void;
  /** hand a generated Word document to the document workspace */
  openDocx(document: DocxDocument, fileName: string): Promise<TransferResult>;
  platform(): ExportPlatform;
  tr: ExportTranslate;
  /** test seams */
  render?: RenderSlidesOptions['render'];
  yieldToUi?: RenderSlidesOptions['yieldToUi'];
}

export interface ExportRun {
  options: SlideExportOptions;
  onProgress(progress: ExportProgress): void;
  isCancelled(): boolean;
}

const MIME = {
  markdown: 'text/markdown;charset=utf-8',
  zip: 'application/zip',
} as const;

interface Job {
  deps: ExportActionDeps;
  run: ExportRun;
  deck: PresentationDeck;
  names: ExportFileNames;
}

const fail = (message: string): ExportOutcome => ({ kind: 'error', message });

function startJob(deps: ExportActionDeps, run: ExportRun): Job {
  const deck = cloneDeck(deps.getDeck());
  const names = exportFileNames(deck.title, { handout: deps.tr('hop.slideExport.handoutSuffix'), slides: deps.tr('hop.slideExport.slidesSuffix') });
  return { deps, run, deck, names };
}

async function renderAll(job: Job, purpose: RasterPurpose): Promise<RenderSlidesResult> {
  const { deps, run, deck } = job;
  const platform = deps.platform();
  return renderSlideImages({
    deck,
    scale: planRasterScale(purpose, deck.slides.length, platform),
    maxBytes: MAX_BUNDLE_BYTES[platform],
    isCancelled: run.isCancelled,
    onProgress: (done, total) => run.onProgress({ phase: 'render', done, total }),
    render: deps.render,
    yieldToUi: deps.yieldToUi,
  });
}

/** null = go on; otherwise the outcome that ends the export (cancelled / too large). */
function stopReason(job: Job, rendered: RenderSlidesResult): ExportOutcome | null {
  if (rendered.cancelled || job.run.isCancelled()) return { kind: 'cancelled' };
  if (rendered.overBudget) return fail(job.deps.tr('hop.slideExport.errTooLarge'));
  return null;
}

function markdownOptions(job: Job, includeNotes: boolean, thumbnails?: Record<string, string>) {
  const { tr } = job.deps;
  return {
    includeNotes,
    labels: { notes: tr('hop.slideExport.notesLabel'), slide: (n: number) => tr('hop.slideExport.slideLabel', { n }) },
    ...(thumbnails ? { thumbnails } : {}),
  };
}

async function exportMarkdown(job: Job): Promise<ExportOutcome> {
  const { deps, deck, names, run } = job;
  const { includeNotes, withImages } = run.options.markdown;
  if (!withImages) {
    const text = deckToMarkdown(deck, markdownOptions(job, includeNotes));
    deps.deliver(new TextEncoder().encode(text), names.markdown, MIME.markdown);
    return { kind: 'saved', fileName: names.markdown, skipped: 0 };
  }
  const rendered = await renderAll(job, 'thumbnail');
  const stop = stopReason(job, rendered);
  if (stop) return stop;
  run.onProgress({ phase: 'build' });
  const total = deck.slides.length;
  const thumbnails = Object.fromEntries(rendered.images.map((image) => [image.slideId, slideImagePath(image.index1, total)]));
  const markdown = deckToMarkdown(deck, markdownOptions(job, includeNotes, thumbnails));
  const zip = await writeZipEntries(markdownBundleEntries({
    markdownName: names.markdown,
    markdown,
    images: rendered.images.map((image) => ({ index1: image.index1, bytes: image.bytes })),
    totalSlides: total,
  }));
  deps.deliver(zip, names.markdownZip, MIME.zip);
  return { kind: 'saved', fileName: names.markdownZip, skipped: rendered.failed.length };
}

async function exportHandout(job: Job): Promise<ExportOutcome> {
  const { deps, deck, names, run } = job;
  const { slidesPerPage, includeNotes, includeContent } = run.options.handout;
  const rendered = await renderAll(job, slidesPerPage === 1 ? 'handout-single' : 'thumbnail');
  const stop = stopReason(job, rendered);
  if (stop) return stop;
  run.onProgress({ phase: 'build' });
  const images = new Map<string, HandoutImage>(rendered.images.map((i) => [i.slideId, { bytes: i.bytes, widthPx: i.widthPx, heightPx: i.heightPx, ext: 'png' }]));
  const blocks = buildHandoutModel(deck, {
    labels: { notes: deps.tr('hop.slideExport.notesLabel'), slide: (n) => deps.tr('hop.slideExport.slideLabel', { n }) },
    includeNotes,
    includeThumbnails: true,
    slidesPerPage,
    includeContent,
  });
  const result = await deps.openDocx(handoutToDocxDocument(blocks, { images }), names.handout);
  if (result.ok) return { kind: 'opened', fileName: names.handout, skipped: rendered.failed.length };
  const reasonKey = { 'no-receiver': 'errNoDocument', rejected: 'errOpenRefused', 'receiver-error': 'errFailed' }[result.reason];
  return fail(deps.tr(`hop.slideExport.${reasonKey}`));
}

async function exportPngZip(job: Job): Promise<ExportOutcome> {
  const { deps, deck, names, run } = job;
  const rendered = await renderAll(job, 'zip');
  const stop = stopReason(job, rendered);
  if (stop) return stop;
  if (rendered.images.length === 0) return fail(deps.tr('hop.slideExport.errRender', { n: rendered.failed[0] ?? 1 }));
  run.onProgress({ phase: 'build' });
  const total = deck.slides.length;
  const zip = await buildSlidesZip(rendered.images.map((image) => ({ name: slideImageName(image.index1, total), pngBytes: image.bytes })));
  deps.deliver(zip, names.pngZip, MIME.zip);
  return { kind: 'saved', fileName: names.pngZip, skipped: rendered.failed.length };
}

/** Runs one export; never throws (a failure becomes `{ kind: 'error' }` with a user-facing message). */
export async function runSlideExport(deps: ExportActionDeps, run: ExportRun): Promise<ExportOutcome> {
  try {
    const job = startJob(deps, run);
    if (job.deck.slides.length === 0) return fail(deps.tr('hop.slideExport.errFailed'));
    const { format } = run.options;
    if (format === 'markdown') return await exportMarkdown(job);
    return await (format === 'handout' ? exportHandout(job) : exportPngZip(job));
  } catch {
    return fail(deps.tr('hop.slideExport.errFailed'));
  }
}
