import { t } from '../../hop-i18n';
import type { RibbonKit, SheetRibbonCallbacks } from './sheet-ribbon-types';

/** View tab group: the statistics popup and read aloud (the read-aloud button shows whether a reading is going). */
export function buildInsightsGroup(cb: SheetRibbonCallbacks, kit: RibbonKit): HTMLElement {
  const stats = kit.mkBtn(`📊 ${t('hop.sheetInsights.statsRibbon')}`, t('hop.sheetInsights.statsRibbonTip'), cb.onStats, 'stats');
  const read = kit.mkBtn(`🔊 ${t('hop.sheetInsights.readRibbon')}`, t('hop.sheetInsights.readRibbonTip'), cb.onReadAloud, 'read-aloud');
  read.setAttribute('aria-pressed', 'false');
  return kit.mkGroup([stats, read]);
}
