/**
 * Count-aware message keys (cq-04). A count string `key` may have a `key.one` sibling (both catalogs, parity);
 * `pluralKey` picks it when the locale's plural rule says "one" (English 1 -> "1 slide"). Korean has no
 * singular form, so ko always resolves to `key` and the `.one` copy there just mirrors the base text.
 */
import { getLocale, t } from './index';

export function pluralKey(key: string, count: number, locale: string = getLocale()): string {
  return new Intl.PluralRules(locale).select(count) === 'one' ? `${key}.one` : key;
}

/** `t()` for a count string; `params.count` defaults to the count itself. */
export function tCount(key: string, count: number, params: Record<string, string | number> = {}): string {
  return t(pluralKey(key, count), { count, ...params });
}
