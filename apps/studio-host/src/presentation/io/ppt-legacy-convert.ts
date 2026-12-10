import { renameToFormat, type ConversionNotice, type ConversionResult } from '../../core/format-conversion';
import type { PresentationDeck } from '../model/slide-model';
import { fileNameWithinLimit } from './file-name';
import { legacyImportLosses, pptExportLosses } from './ppt-legacy-notices';
import { readLegacyPptBytes } from './ppt-legacy-read';
import { writeLegacyPptBytes } from './ppt-legacy-write';
import { writePptxWithReport, type PptxWriteOptions } from './pptx-write';

function skippedImageNotices(count: number): ConversionNotice[] {
  return count > 0 ? [{ key: 'hop.pptLegacy.pptxSkippedImages', params: { count } }] : [];
}

/** `deck` (opened from .pptx or made here) as a minimal .ppt, with everything the .ppt could not keep. */
export function convertDeckToLegacyPpt(deck: PresentationDeck): ConversionResult {
  return {
    bytes: writeLegacyPptBytes(deck),
    fileName: fileNameWithinLimit(deck.title, 'presentation', 'ppt'),
    notices: pptExportLosses(deck),
  };
}

/**
 * `deck` (read from the .ppt `sourceBytes`) saved as .pptx. The notices list what the legacy reader did not import,
 * so they apply even though the .pptx writer itself keeps everything the deck holds.
 */
export async function convertLegacyDeckToPptx(
  deck: PresentationDeck,
  sourceBytes: Uint8Array,
  options: PptxWriteOptions = {},
): Promise<ConversionResult> {
  const { bytes, report } = await writePptxWithReport(deck, options);
  return {
    bytes,
    fileName: fileNameWithinLimit(deck.title, 'presentation', 'pptx'),
    notices: [...legacyImportLosses(sourceBytes, deck), ...skippedImageNotices(report.skippedImages)],
  };
}

/** A .ppt file converted to .pptx in one step (open + save). */
export async function convertLegacyPptToPptx(
  bytes: Uint8Array,
  fileName: string,
  options: PptxWriteOptions = {},
): Promise<ConversionResult> {
  const result = await convertLegacyDeckToPptx(readLegacyPptBytes(bytes, fileName), bytes, options);
  return { ...result, fileName: renameToFormat(fileName, 'pptx') };
}
