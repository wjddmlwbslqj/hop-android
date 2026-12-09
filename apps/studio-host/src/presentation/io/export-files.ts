/**
 * File naming, ZIP layout and render budgets of the slide exports (pure).
 *
 *  - every name that reaches the file system or a ZIP entry passes `sanitizeFileBase` (`file-name.ts`: no path
 *    separators, no control / bidi characters, no Windows device names, no trailing dots / spaces, at most 255 UTF-8
 *    BYTES including the suffix and extension the exporter appends);
 *  - Markdown with images is a ZIP with the `.md` first and `images/slide-001.png` next to it, which is also the
 *    relative path written into the Markdown;
 *  - the raster scale shrinks with the slide count and the bundle is capped, so a 300-slide deck cannot take the
 *    WebView down (Android hands the whole file to the share bridge as one base64 string).
 */
import type { ZipEntryInput } from '../../core/docx/zip';
import { MAX_FILE_NAME_BYTES, sanitizeFileBase, utf8ByteLength } from './file-name';

export type ExportPlatform = 'android' | 'other';

export {
  MAX_FILE_NAME_BYTES, clipUtf8, fileNameWithinLimit, isReservedDeviceName, sanitizeFileBase, stripPresentationExtension, utf8ByteLength,
} from './file-name';

export interface ExportNameSuffixes {
  /** e.g. "handout" / "유인물" */
  handout: string;
  /** e.g. "slides" / "슬라이드" */
  slides: string;
}

export interface ExportFileNames {
  base: string;
  markdown: string;
  markdownZip: string;
  handout: string;
  pngZip: string;
}

export function exportFileNames(deckTitle: string, suffixes: ExportNameSuffixes, fallback = 'presentation'): ExportFileNames {
  const handoutSuffix = sanitizeFileBase(suffixes.handout, 'handout', { maxChars: 20, maxBytes: 60 });
  const slidesSuffix = sanitizeFileBase(suffixes.slides, 'slides', { maxChars: 20, maxBytes: 60 });
  // One stem for every name: it must leave room for the longest "-suffix.ext" tail.
  const tails = [`.md`, `.zip`, `-${handoutSuffix}.docx`, `-${slidesSuffix}.zip`];
  const budget = MAX_FILE_NAME_BYTES - Math.max(...tails.map(utf8ByteLength));
  const base = sanitizeFileBase(deckTitle, fallback, { maxBytes: budget });
  return {
    base,
    markdown: `${base}.md`,
    markdownZip: `${base}.zip`,
    handout: `${base}-${handoutSuffix}.docx`,
    pngZip: `${base}-${slidesSuffix}.zip`,
  };
}

/** "slide-007.png"; the number is zero-padded to at least three digits (wider for 1000+ slides). */
export function slideImageName(index1: number, total: number): string {
  const width = Math.max(3, String(Math.max(1, Math.trunc(total))).length);
  return `slide-${String(Math.max(1, Math.trunc(index1))).padStart(width, '0')}.png`;
}

export const MARKDOWN_IMAGE_DIR = 'images';

/** The relative path used both inside the ZIP and in the Markdown image links. */
export function slideImagePath(index1: number, total: number): string {
  return `${MARKDOWN_IMAGE_DIR}/${slideImageName(index1, total)}`;
}

export interface MarkdownBundleInput {
  markdownName: string;
  markdown: string;
  /** slide images that were rendered, in slide order */
  images: ReadonlyArray<{ index1: number; bytes: Uint8Array }>;
  totalSlides: number;
}

/** ZIP entries of a Markdown export with images: the text first, then `images/slide-NNN.png`. Names are unique. */
export function markdownBundleEntries(input: MarkdownBundleInput): ZipEntryInput[] {
  const entries: ZipEntryInput[] = [{ name: input.markdownName, data: new TextEncoder().encode(input.markdown) }];
  const seen = new Set<string>([input.markdownName]);
  for (const image of input.images) {
    const name = slideImagePath(image.index1, input.totalSlides);
    if (seen.has(name) || image.bytes.length === 0) continue;
    seen.add(name);
    entries.push({ name, data: image.bytes });
  }
  return entries;
}

export type RasterPurpose = 'zip' | 'handout-single' | 'thumbnail';

/** Pixel scale (1 = slide points) for `count` slides; larger decks get smaller images. */
export function planRasterScale(purpose: RasterPurpose, count: number, platform: ExportPlatform): number {
  const n = Math.max(0, Math.trunc(count));
  const base = purpose === 'zip' ? 2 : purpose === 'handout-single' ? 1.5 : 1;
  const [full, mid] = platform === 'android' ? [12, 40] : [60, 150];
  const step = n <= full ? base : n <= mid ? Math.min(base, 1.5) : Math.min(base, 1);
  return n > 300 ? Math.min(step, 0.75) : step;
}

export const MAX_BUNDLE_BYTES: Readonly<Record<ExportPlatform, number>> = {
  android: 48 * 1024 * 1024,
  other: 400 * 1024 * 1024,
};
