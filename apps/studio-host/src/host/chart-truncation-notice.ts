import { t } from '../hop-i18n';
import type { ChartTruncation } from '../charts/chart-spec';

/** jr-05: the same kind of notice a truncated table gets; names only what was actually cut. */
export function chartTruncatedMessage(cut: ChartTruncation): string {
  if (cut.categories !== undefined && cut.series !== undefined) {
    return t('hop.shellJourneys.chartTruncated', { categories: String(cut.categories), series: String(cut.series) });
  }
  if (cut.categories !== undefined) return t('hop.shellJourneys.chartCategoriesTruncated', { categories: String(cut.categories) });
  return t('hop.shellJourneys.chartSeriesTruncated', { series: String(cut.series ?? 0) });
}
