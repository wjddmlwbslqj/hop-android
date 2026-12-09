/**
 * Chart data entry for the document side canvas: the shared side sheet in chart mode, opened in the document editor row.
 * Used standalone ("Insert chart", re-editing a chart picture) and from the diagram pane (add or edit a chart inside a
 * diagram), where the diagram pane steps aside until the sheet is applied or closed.
 */
import type { ChartKind, ChartSpec } from '../../charts/chart-spec';
import { createSideSheetController, type SideSheetCloseReason, type SideSheetController } from '../../spreadsheet/side-sheet';

/** Chart kinds the slide model can draw natively (area and doughnut would degrade inside a diagram). */
export const DIAGRAM_CHART_KINDS: readonly ChartKind[] = ['column', 'bar', 'line', 'pie'];

export interface ChartModeOptions {
  container: HTMLElement;
  /** existing chart data; absent opens the sheet with its sample data */
  initial?: ChartSpec;
  title: string;
  applyLabel: string;
  /** limit the offered kinds (default: all six) */
  kinds?: readonly ChartKind[];
  /** `false` keeps the sheet open (nothing was inserted); anything else applies and closes it */
  onApply(spec: ChartSpec): boolean | void | Promise<boolean | void>;
  onClose(reason: SideSheetCloseReason): void;
}

export const CHART_PANE_ID = 'hop-doc-canvas-chart-pane';

export function openChartMode(options: ChartModeOptions): SideSheetController {
  return createSideSheetController({
    container: options.container,
    idPrefix: 'hop-dc-cs',
    paneId: CHART_PANE_ID,
    mode: 'chart',
    labels: { title: options.title, applyLabel: options.applyLabel, ariaLabel: options.title },
    ...(options.initial ? { initialData: options.initial } : {}),
    ...(options.kinds ? { chart: { kinds: options.kinds, ...(options.initial ? {} : { kind: options.kinds[0] }) } } : {}),
    onApply: (result) => (result.kind === 'chart' ? options.onApply(result.spec) : false),
    onClose: options.onClose,
  });
}
