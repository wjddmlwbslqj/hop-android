import { t } from '../../hop-i18n';
import type { WhereLabels } from '../model/find-session';

/** Localized location words for `describeMatchWhere` ("Slide 3 · Table 2R3C"). */
export const whereLabels = (): WhereLabels => ({
  slide: (n) => t('hop.slideFind.whereSlide', { n }),
  cell: (row, col) => t('hop.slideFind.whereCell', { row, col }),
  notes: t('hop.slideFind.whereNotes'),
  slideTitle: t('hop.slideFind.whereSlideTitle'),
  textBox: t('hop.slideFind.whereTextBox'),
  shape: t('hop.slideFind.whereShape'),
  table: t('hop.slideFind.whereTable'),
  chartTitle: t('hop.slideFind.whereChartTitle'),
  chartCategory: t('hop.slideFind.whereChartCategory'),
  chartSeries: t('hop.slideFind.whereChartSeries'),
});
