import type { ConversionNotice, ConversionResult, ConvertibleFormat } from '../../core/format-conversion';
import { t } from '../../hop-i18n';
import { pluralKey } from '../../hop-i18n/plural';
import { showToast } from '@/upstream/ui';
import { convertDeckToLegacyPpt, convertLegacyDeckToPptx } from '../io/ppt-legacy-convert';
import { pptExportLosses } from '../io/ppt-legacy-notices';
import { cloneDeck, type PresentationDeck } from '../model/slide-model';

const MIME: Record<'ppt' | 'pptx', string> = {
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

export interface SlideFormatConvertDeps {
  getDeck(): PresentationDeck;
  /** bytes of the .ppt the deck was read from; null when the deck is a .pptx or was made here */
  getLegacySource(): Uint8Array | null;
  deliver(bytes: Uint8Array, fileName: string, mime: string): void;
}

/** One line per notice, in the current locale. */
export function conversionNoticeLines(notices: ConversionNotice[]): string {
  return notices
    .map((notice) => {
      const count = notice.params?.count;
      const key = typeof count === 'number' ? pluralKey(notice.key, count) : notice.key;
      return `• ${t(key, notice.params)}`;
    })
    .join('\n');
}

/** The format the "convert format" action saves the current deck as. */
export function slideConversionTarget(deps: Pick<SlideFormatConvertDeps, 'getLegacySource'>): Extract<ConvertibleFormat, 'ppt' | 'pptx'> {
  return deps.getLegacySource() ? 'pptx' : 'ppt';
}

function deliverResult(deps: SlideFormatConvertDeps, result: ConversionResult, format: 'ppt' | 'pptx'): void {
  deps.deliver(result.bytes, result.fileName, MIME[format]);
  const message = result.notices.length > 0
    ? t('hop.pptLegacy.convertedWithNotices', { name: result.fileName, details: conversionNoticeLines(result.notices) })
    : t('hop.pptLegacy.converted', { name: result.fileName });
  showToast({ message, durationMs: result.notices.length > 0 ? 0 : undefined });
}

async function runConversion(deps: SlideFormatConvertDeps, target: 'ppt' | 'pptx', deck: PresentationDeck): Promise<void> {
  try {
    const result = target === 'ppt'
      ? convertDeckToLegacyPpt(deck)
      : await convertLegacyDeckToPptx(deck, deps.getLegacySource() ?? new Uint8Array());
    deliverResult(deps, result, target);
  } catch {
    showToast({ message: t('hop.pptLegacy.convertFailed') });
  }
}

/**
 * Saves the deck in the counterpart format (.ppt -> .pptx, otherwise .pptx -> .ppt). Before a .ppt save the user
 * sees what the .ppt cannot keep and must confirm; after any conversion the notices are shown again.
 */
export function convertSlideFormat(deps: SlideFormatConvertDeps): void {
  const deck = cloneDeck(deps.getDeck());
  const target = slideConversionTarget(deps);
  const losses = target === 'ppt' ? pptExportLosses(deck) : [];
  if (losses.length === 0) {
    void runConversion(deps, target, deck);
    return;
  }
  showToast({
    message: t('hop.pptLegacy.confirmBefore', { format: target.toUpperCase(), details: conversionNoticeLines(losses) }),
    durationMs: 0,
    confirmLabel: t('hop.pptLegacy.confirmCancel'),
    action: { label: t('hop.pptLegacy.confirmProceed'), onClick: () => { void runConversion(deps, target, deck); } },
  });
}
