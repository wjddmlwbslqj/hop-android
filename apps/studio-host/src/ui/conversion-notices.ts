import { t } from '../hop-i18n';
import type { ConversionNotice } from '../core/format-conversion';
import { showToastLater } from '../host/bridges/toast-later';

type Translate = (key: string, params?: Record<string, string>) => string;

function stringParams(params: ConversionNotice['params']): Record<string, string> | undefined {
  if (!params) return undefined;
  return Object.fromEntries(Object.entries(params).map(([name, value]) => [name, String(value)]));
}

/** The translated notice list as one message, or null when nothing was lost. */
export function conversionNoticesMessage(notices: readonly ConversionNotice[], translate: Translate = t): string | null {
  if (notices.length === 0) return null;
  const lines = notices.map((notice) => `• ${translate(notice.key, stringParams(notice.params))}`);
  return [translate('hop.formatConvert.noticesHeader'), ...lines].join('\n');
}

/** Shows what a conversion could not carry over; it stays until the user closes it. */
export function showConversionNotices(notices: readonly ConversionNotice[]): void {
  const message = conversionNoticesMessage(notices);
  if (message) showToastLater(message, { durationMs: 0, confirmLabel: t('hop.formatConvert.noticesOk') });
}
