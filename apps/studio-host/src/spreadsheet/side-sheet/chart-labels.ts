/** Localized labels of chart mode (kind names, validation messages, default series/category names). */
import type { ChartKind } from '../../charts/chart-spec';
import { t } from '../../hop-i18n';
import type { ChartIssue, SampleLabels } from './chart-data';
import { pluralKey } from '../../hop-i18n/plural';

/** Kind names: model `column` = vertical bars, `bar` = horizontal bars (see D4 in the brief). */
export function chartKindLabel(kind: ChartKind): string {
  switch (kind) {
    case 'column':
      return t('hop.sideSheet.kind.column');
    case 'bar':
      return t('hop.sideSheet.kind.bar');
    case 'line':
      return t('hop.sideSheet.kind.line');
    case 'area':
      return t('hop.sideSheet.kind.area');
    case 'pie':
      return t('hop.sideSheet.kind.pie');
    case 'doughnut':
      return t('hop.sideSheet.kind.doughnut');
  }
}

export function chartKindHint(kind: ChartKind): string {
  switch (kind) {
    case 'column':
      return t('hop.sideSheet.kindHint.column');
    case 'bar':
      return t('hop.sideSheet.kindHint.bar');
    case 'line':
      return t('hop.sideSheet.kindHint.line');
    case 'area':
      return t('hop.sideSheet.kindHint.area');
    case 'pie':
      return t('hop.sideSheet.kindHint.pie');
    case 'doughnut':
      return t('hop.sideSheet.kindHint.doughnut');
  }
}

export function chartIssueMessage(issue: ChartIssue): string {
  switch (issue.code) {
    case 'no-numeric-data':
      return t('hop.sideSheet.issueNoNumeric');
    case 'too-many-series':
      return t('hop.sideSheet.issueTooManySeries', { max: String(issue.max ?? 0) });
    case 'too-many-categories':
      return t('hop.sideSheet.issueTooManyCategories', { max: String(issue.max ?? 0) });
    case 'non-numeric-cells':
      return t(pluralKey('hop.sideSheet.issueNonNumeric', issue.count ?? 0), { count: String(issue.count ?? 0) });
    case 'circular-first-series':
      return t('hop.sideSheet.issuePieFirstSeries');
  }
}

export function chartLabels(): SampleLabels {
  return {
    series: (n) => t('hop.sideSheet.seriesName', { n: String(n) }),
    category: (n) => t('hop.sideSheet.categoryName', { n: String(n) }),
    sampleSeries: (n) => (n === 1 ? t('hop.sideSheet.sampleSeriesA') : t('hop.sideSheet.sampleSeriesB')),
    sampleCategory: (n) => t('hop.sideSheet.sampleCategory', { n: String(n) }),
  };
}
