/** Chart mode settings: kind selector, title, legend toggle, series direction (columns / rows). */
import type { ChartKind } from '../../charts/chart-spec';
import { t } from '../../hop-i18n';
import { chartKindHint, chartKindLabel } from './chart-labels';
import type { ChartOrientation } from './types';

export interface ChartControlValues {
  kind: ChartKind;
  orientation: ChartOrientation;
  title: string;
  legend: boolean;
}

export interface ChartControlsOptions {
  idPrefix: string;
  kinds: readonly ChartKind[];
  values: ChartControlValues;
  onKind(kind: ChartKind): void;
  onOrientation(orientation: ChartOrientation): void;
  onTitle(title: string): void;
  onLegend(legend: boolean): void;
}

export interface ChartControlsHandle {
  readonly element: HTMLElement;
  /** Reflect `values` (after setInitialData / programmatic changes). */
  sync(values: ChartControlValues): void;
}

interface RadioItem<T extends string> {
  value: T;
  label: string;
  title?: string;
}

interface RadioGroup<T extends string> {
  element: HTMLElement;
  set(value: T): void;
}

function createRadioGroup<T extends string>(
  label: string,
  datasetKey: 'tsKind' | 'tsOrient',
  items: readonly RadioItem<T>[],
  onSelect: (value: T) => void,
): RadioGroup<T> {
  const element = document.createElement('div');
  element.className = 'hop-ts-radios';
  element.setAttribute('role', 'radiogroup');
  element.setAttribute('aria-label', label);
  const buttons = items.map((item) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'hop-ts-radio';
    button.setAttribute('role', 'radio');
    button.dataset[datasetKey] = item.value;
    button.textContent = item.label;
    button.title = item.title ?? item.label;
    button.addEventListener('click', () => onSelect(item.value));
    button.addEventListener('keydown', (event) => {
      const step = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1 : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0;
      if (step === 0) return;
      event.preventDefault();
      const index = items.findIndex((candidate) => candidate.value === item.value);
      const next = items[(index + step + items.length) % items.length];
      onSelect(next.value);
      buttons[items.indexOf(next)]?.focus();
    });
    element.appendChild(button);
    return button;
  });
  return {
    element,
    set(value) {
      items.forEach((item, i) => {
        const on = item.value === value;
        buttons[i].setAttribute('aria-checked', String(on));
        buttons[i].classList.toggle('is-active', on);
        buttons[i].tabIndex = on ? 0 : -1;
      });
    },
  };
}

function labeled(text: string, control: HTMLElement, className: string): HTMLElement {
  const wrap = document.createElement('label');
  wrap.className = className;
  const caption = document.createElement('span');
  caption.className = 'hop-ts-field-label';
  caption.textContent = text;
  wrap.append(caption, control);
  return wrap;
}

function createTitleRow(idPrefix: string, options: ChartControlsOptions) {
  const title = document.createElement('input');
  title.id = `${idPrefix}-chart-title`;
  title.type = 'text';
  title.maxLength = 120;
  title.className = 'hop-ts-text-input';
  title.placeholder = t('hop.sideSheet.chartTitlePlaceholder');
  title.addEventListener('input', () => options.onTitle(title.value));

  const legend = document.createElement('input');
  legend.id = `${idPrefix}-chart-legend`;
  legend.type = 'checkbox';
  legend.addEventListener('change', () => options.onLegend(legend.checked));
  const legendLabel = document.createElement('label');
  legendLabel.className = 'hop-ts-check';
  const legendText = document.createElement('span');
  legendText.textContent = t('hop.sideSheet.showLegend');
  legendLabel.append(legend, legendText);

  const row = document.createElement('div');
  row.className = 'hop-ts-chart-row';
  row.append(labeled(t('hop.sideSheet.chartTitleLabel'), title, 'hop-ts-field'), legendLabel);
  return { row, title, legend };
}

export function createChartControls(options: ChartControlsOptions): ChartControlsHandle {
  const { idPrefix } = options;
  const element = document.createElement('div');
  element.className = 'hop-ts-chart-settings';

  const kinds = createRadioGroup<ChartKind>(
    t('hop.sideSheet.kindLabel'),
    'tsKind',
    options.kinds.map((kind) => ({ value: kind, label: chartKindLabel(kind), title: chartKindHint(kind) })),
    options.onKind,
  );
  const orient = createRadioGroup<ChartOrientation>(
    t('hop.sideSheet.orientationLabel'),
    'tsOrient',
    [
      { value: 'columns', label: t('hop.sideSheet.seriesInColumns'), title: t('hop.sideSheet.dataHintColumns') },
      { value: 'rows', label: t('hop.sideSheet.seriesInRows'), title: t('hop.sideSheet.dataHintRows') },
    ],
    options.onOrientation,
  );
  const titleRow = createTitleRow(idPrefix, options);
  const hint = document.createElement('p');
  hint.className = 'hop-ts-hint';
  hint.id = `${idPrefix}-chart-hint`;
  element.append(labeled(t('hop.sideSheet.kindLabel'), kinds.element, 'hop-ts-field'), titleRow.row, orient.element, hint);

  return {
    element,
    sync(values) {
      kinds.set(values.kind);
      orient.set(values.orientation);
      if (document.activeElement !== titleRow.title) titleRow.title.value = values.title;
      titleRow.legend.checked = values.legend;
      hint.textContent = values.orientation === 'columns' ? t('hop.sideSheet.dataHintColumns') : t('hop.sideSheet.dataHintRows');
    },
  };
}
