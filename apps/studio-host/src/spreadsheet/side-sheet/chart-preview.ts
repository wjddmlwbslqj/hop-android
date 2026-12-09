/** Live chart preview: SVG from the shared renderer (`buildChartSvgMarkup`), a11y label and validation messages. */
import { buildChartSvgMarkup } from '../../charts/chart-svg-markup';
import { t } from '../../hop-i18n';
import type { ChartExtraction } from './chart-data';
import { chartIssueMessage, chartKindLabel } from './chart-labels';

export interface ChartPreviewHandle {
  readonly element: HTMLElement;
  update(extraction: ChartExtraction): void;
}

function ariaLabelFor(extraction: ChartExtraction): string {
  const base = t('hop.sideSheet.previewAria', {
    kind: chartKindLabel(extraction.spec.kind),
    series: String(extraction.seriesCount),
    categories: String(extraction.categoryCount),
  });
  return extraction.spec.title ? `${extraction.spec.title}: ${base}` : base;
}

export function createChartPreview(idPrefix: string, size: { width: number; height: number }): ChartPreviewHandle {
  const element = document.createElement('div');
  element.className = 'hop-ts-preview';
  const stage = document.createElement('div');
  stage.id = `${idPrefix}-chart-preview`;
  stage.className = 'hop-ts-preview-stage';
  stage.setAttribute('role', 'img');
  stage.style.aspectRatio = `${size.width} / ${size.height}`;
  const issues = document.createElement('ul');
  issues.id = `${idPrefix}-chart-issues`;
  issues.className = 'hop-ts-issues';
  issues.setAttribute('role', 'status');
  issues.setAttribute('aria-live', 'polite');
  element.append(stage, issues);
  let lastKey = '';

  return {
    element,
    update(extraction) {
      const blocking = extraction.issues.some((issue) => issue.blocking);
      const key = JSON.stringify([extraction.spec, blocking, size]);
      if (key !== lastKey) {
        lastKey = key;
        if (blocking) {
          const empty = document.createElement('p');
          empty.className = 'hop-ts-preview-empty';
          empty.textContent = t('hop.sideSheet.previewEmpty');
          stage.replaceChildren(empty);
        } else {
          stage.innerHTML = buildChartSvgMarkup(extraction.spec, { width: size.width, height: size.height });
        }
        stage.setAttribute('aria-label', ariaLabelFor(extraction));
      }
      issues.replaceChildren(
        ...extraction.issues.map((issue) => {
          const item = document.createElement('li');
          item.dataset.issue = issue.code;
          item.dataset.blocking = String(issue.blocking);
          item.textContent = chartIssueMessage(issue);
          return item;
        }),
      );
    },
  };
}
