/** Chart mode body: settings, live preview and the data sheet. Result = `ChartSpec` read from the sheet's VALUES. */
import { CHART_KINDS, type ChartKind, type ChartSpec } from '../../charts/chart-spec';
import { TABLE_HEADER_STYLE } from '../../core/hop-brand-colors';
import { t } from '../../hop-i18n';
import type { BodyContext, ChartBodyApi, SessionBody } from './body';
import { isCompactViewport } from './body';
import {
  chartEditorLimits,
  DEFAULT_CHART_LIMITS,
  DEFAULT_PREVIEW_SIZE,
  extractChartSpec,
  resolveChartLimits,
  sampleChartSpec,
  workbookFromChartSpec,
  type ChartExtraction,
  type ChartLimits,
} from './chart-data';
import { createChartControls, type ChartControlValues, type ChartControlsHandle } from './chart-controls';
import { chartLabels } from './chart-labels';
import { createChartPreview, type ChartPreviewHandle } from './chart-preview';
import { SheetEditorState } from './editor-state';
import { SheetEditorView } from './editor-view';
import type { ShellHeaderState } from './shell';
import type { ChartModeOptions, ChartOrientation, SideSheetData, SideSheetResult } from './types';

const PREVIEW_DEBOUNCE_MS = 120;

export interface ChartBodyOptions {
  ctx: BodyContext;
  chart: ChartModeOptions;
  initial?: ChartSpec;
  focus?: { row: number; col: number };
}

export function isChartSpecLike(value: unknown): value is ChartSpec {
  const v = value as Partial<ChartSpec> | null;
  return Boolean(v) && Array.isArray(v?.series) && Array.isArray(v?.categories) && typeof v?.kind === 'string';
}

export class ChartBody implements SessionBody {
  readonly element: HTMLElement;
  readonly chart: ChartBodyApi;
  private readonly ctx: BodyContext;
  private readonly kinds: readonly ChartKind[];
  private readonly size: { width: number; height: number };
  private readonly palette: readonly string[] | undefined;
  private readonly state: SheetEditorState;
  private readonly view: SheetEditorView;
  private readonly controls: ChartControlsHandle;
  private readonly preview: ChartPreviewHandle;
  private readonly tabs: HTMLElement;
  private values: ChartControlValues;
  private limits: ChartLimits;
  private keepColors: Array<string | undefined> = [];
  private extraction: ChartExtraction | null = null;
  private timer: ReturnType<typeof setTimeout> | null = null;
  private pendingFocus: { row: number; col: number } | undefined;

  constructor(options: ChartBodyOptions) {
    const { ctx, chart } = options;
    this.ctx = ctx;
    this.kinds = chart.kinds?.length ? chart.kinds : CHART_KINDS;
    this.size = chart.preview ?? DEFAULT_PREVIEW_SIZE;
    this.palette = chart.palette ?? undefined;
    this.pendingFocus = options.focus;
    const spec = options.initial ?? sampleChartSpec(chart.kind ?? 'column', chartLabels());
    this.limits = resolveChartLimits(chart.limits ?? DEFAULT_CHART_LIMITS, spec);
    this.values = {
      kind: this.kinds.includes(spec.kind) ? spec.kind : this.kinds[0],
      orientation: chart.orientation ?? 'columns',
      title: spec.title ?? '',
      legend: spec.legend !== false,
    };
    this.keepColors = spec.series.map((s) => s.color);

    const loaded = workbookFromChartSpec(spec, this.values.orientation, t('hop.sideSheet.chartTitle'));
    this.state = new SheetEditorState(loaded.workbook, loaded.bounds, chartEditorLimits(this.limits, this.values.orientation, loaded.bounds));
    this.view = new SheetEditorView({
      idPrefix: ctx.idPrefix,
      state: this.state,
      features: { ...ctx.features },
      colors: { bg: TABLE_HEADER_STYLE.bg.toLowerCase(), fg: '#111827' },
      onChange: () => this.onSheetChange(),
      onNotice: (text) => ctx.notify(text),
    });
    this.controls = createChartControls({
      idPrefix: ctx.idPrefix,
      kinds: this.kinds,
      values: this.values,
      onKind: (kind) => this.setKind(kind),
      onOrientation: (orientation) => this.setOrientation(orientation),
      onTitle: (title) => this.patch({ title }),
      onLegend: (legend) => this.patch({ legend }),
    });
    this.preview = createChartPreview(ctx.idPrefix, this.size);
    this.tabs = this.createTabs();
    this.element = this.assemble();
    this.chart = {
      issues: () => this.currentExtraction().issues,
      setKind: (kind) => this.setKind(kind),
      setOrientation: (orientation) => this.setOrientation(orientation),
      flushPreview: () => this.flushPreview(),
    };
    this.controls.sync(this.values);
  }

  private assemble(): HTMLElement {
    const root = document.createElement('div');
    root.className = 'hop-ts-chart-body';
    root.dataset.tsTab = 'sheet';
    const previewPanel = document.createElement('div');
    previewPanel.className = 'hop-ts-chart-panel hop-ts-chart-preview-panel';
    previewPanel.append(this.controls.element, this.preview.element);
    this.view.element.classList.add('hop-ts-chart-panel', 'hop-ts-chart-sheet-panel');
    root.append(this.tabs, previewPanel, this.view.element);
    return root;
  }

  /** Phones: preview and sheet are tabs (keypad + grid already fill the pane). Hidden by CSS on desktop. */
  private createTabs(): HTMLElement {
    const bar = document.createElement('div');
    bar.className = 'hop-ts-tabs';
    bar.setAttribute('role', 'tablist');
    for (const tab of ['sheet', 'preview'] as const) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'hop-ts-tab';
      button.setAttribute('role', 'tab');
      button.dataset.tsTabButton = tab;
      button.textContent = tab === 'sheet' ? t('hop.sideSheet.tabSheet') : t('hop.sideSheet.tabPreview');
      button.classList.toggle('is-active', tab === 'sheet');
      button.setAttribute('aria-selected', String(tab === 'sheet'));
      button.addEventListener('click', () => this.showTab(tab));
      bar.appendChild(button);
    }
    return bar;
  }

  private showTab(tab: 'sheet' | 'preview'): void {
    const root = this.element;
    root.dataset.tsTab = tab;
    this.tabs.querySelectorAll<HTMLElement>('[data-ts-tab-button]').forEach((button) => {
      const on = button.dataset.tsTabButton === tab;
      button.classList.toggle('is-active', on);
      button.setAttribute('aria-selected', String(on));
    });
    if (tab === 'preview') this.flushPreview();
    else this.view.focus();
  }

  // ---- data --------------------------------------------------------------------------------

  private extract(): ChartExtraction {
    this.state.recalc();
    return extractChartSpec(this.state.sheet, this.state.bounds, {
      orientation: this.values.orientation,
      kind: this.values.kind,
      title: this.values.title,
      legend: this.values.legend,
      labels: chartLabels(),
      limits: this.limits,
      palette: this.palette,
      keepColors: this.keepColors,
    });
  }

  private currentExtraction(): ChartExtraction {
    this.view.flushEdit();
    this.extraction = this.extract();
    return this.extraction;
  }

  private onSheetChange(): void {
    this.schedule();
    this.ctx.onHeaderChange();
  }

  private schedule(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => this.flushPreview(), PREVIEW_DEBOUNCE_MS);
  }

  private flushPreview(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = null;
    this.extraction = this.extract();
    this.preview.update(this.extraction);
    const flagged = this.extraction.issues.some((issue) => issue.blocking);
    this.tabs.querySelector('[data-ts-tab-button="preview"]')?.classList.toggle('has-issues', flagged);
    this.ctx.onHeaderChange();
  }

  private patch(change: Partial<ChartControlValues>): void {
    this.values = { ...this.values, ...change };
    this.controls.sync(this.values);
    this.schedule();
    this.ctx.onHeaderChange();
  }

  private setKind(kind: ChartKind): void {
    if (this.kinds.includes(kind)) this.patch({ kind });
  }

  private setOrientation(orientation: ChartOrientation): void {
    if (orientation === this.values.orientation) return;
    this.view.flushEdit();
    this.values = { ...this.values, orientation };
    this.state.limits = chartEditorLimits(this.limits, orientation, this.state.bounds);
    this.controls.sync(this.values);
    this.view.refresh();
  }

  // ---- SessionBody -------------------------------------------------------------------------

  mounted(): void {
    if (isCompactViewport()) this.view.setKeypad(true);
    if (this.pendingFocus) {
      this.state.select(this.pendingFocus, this.pendingFocus);
      this.pendingFocus = undefined;
    }
    this.view.refresh(true);
    this.flushPreview();
    this.view.focus();
  }

  header(): ShellHeaderState {
    const extraction = this.extraction ?? this.extract();
    const blocked = extraction.issues.some((issue) => issue.blocking);
    return {
      phase: 'editor',
      badge: t('hop.sideSheet.dataBadge', { series: String(extraction.seriesCount), categories: String(extraction.categoryCount) }),
      showBack: false,
      showApply: true,
      applyEnabled: !blocked,
    };
  }

  getResult(): SideSheetResult {
    const extraction = this.currentExtraction();
    return { kind: 'chart', spec: extraction.spec, orientation: this.values.orientation };
  }

  setInitialData(data: SideSheetData, opts?: { focus?: { row: number; col: number } }): void {
    if (!isChartSpecLike(data)) throw new TypeError('chart side sheet expects a ChartSpec');
    this.limits = resolveChartLimits(this.limits, data);
    this.values = {
      kind: this.kinds.includes(data.kind) ? data.kind : this.kinds[0],
      orientation: this.values.orientation,
      title: data.title ?? '',
      legend: data.legend !== false,
    };
    this.keepColors = data.series.map((s) => s.color);
    const loaded = workbookFromChartSpec(data, this.values.orientation, t('hop.sideSheet.chartTitle'));
    this.state.reset(loaded.workbook, loaded.bounds, chartEditorLimits(this.limits, this.values.orientation, loaded.bounds));
    if (opts?.focus) this.state.select(opts.focus, opts.focus);
    this.controls.sync(this.values);
    this.view.refresh(true);
    this.flushPreview();
  }

  blockedReason(): string | null {
    return this.currentExtraction().issues.some((issue) => issue.blocking) ? t('hop.sideSheet.issueNoNumeric') : null;
  }

  focus(): void {
    this.view.focus();
  }

  setCards(open: boolean): void {
    this.view.setCards(open);
  }

  isCards(): boolean {
    return this.view.isCardsView();
  }

  destroy(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = null;
    this.view.destroy();
    this.element.remove();
  }
}
