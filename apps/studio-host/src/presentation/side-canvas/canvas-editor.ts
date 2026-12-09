/**
 * The commands of the side canvas (add, delete, order, undo, ratio, format) bound to one session and its stage.
 * The toolbar, inspector, key handler and drop/paste handlers all call this; none of them touches the deck directly.
 */
import type { ChartSpec } from '../../charts/chart-spec';
import { slideChartToSpec } from '../../charts/chart-spec';
import type { ChartElement, ShapePreset, SlideElement } from '../model/slide-model';
import { MAX_CANVAS_ELEMENTS } from './canvas-deck';
import { applyChartSpec, newChart, newPicture, newShape, newTextBox, findElement } from './canvas-elements';
import { imageFilesOf, readPictureFile } from './canvas-media';
import type { CanvasBackground } from './canvas-deck';
import type { CanvasRatioId } from './canvas-presets';
import type { CanvasSession, ZOrderAction } from './canvas-session';
import type { CanvasStage } from './canvas-stage';

export interface CanvasEditorOptions {
  session: CanvasSession;
  stage: CanvasStage;
  t(key: string, params?: Record<string, string | number>): string;
  notify(message: string): void;
  /** open the chart data sheet for a new chart (null) or an existing chart element */
  requestChart(existing: ChartElement | null): void;
  /** the toolbar, inspector and apply button should re-read the session */
  onChange(): void;
}

export interface CanvasEditor {
  readonly session: CanvasSession;
  addShape(preset: ShapePreset): void;
  addTextBox(): void;
  addPictures(files: ArrayLike<File> | null | undefined): Promise<void>;
  addChart(spec: ChartSpec): boolean;
  updateChart(id: string, spec: ChartSpec): boolean;
  deleteSelected(): void;
  reorder(action: ZOrderAction): void;
  undo(): void;
  redo(): void;
  nudge(dx: number, dy: number): void;
  setRatio(id: CanvasRatioId): void;
  setBackground(background: CanvasBackground): void;
  /** Format the selected element as ONE undo step (only when `change` reports a change). */
  format(change: (el: SlideElement) => boolean): void;
  /** Text and shapes: type into them; charts: open the data sheet. */
  editSelected(): void;
  /** Re-render after the session changed from outside the editor (undo of a drag, ratio ...). */
  refresh(): void;
}

export function createCanvasEditor(options: CanvasEditorOptions): CanvasEditor {
  const { session, stage, t, notify } = options;

  const refresh = (): void => {
    stage.render();
    options.onChange();
  };

  const full = (): boolean => {
    if (session.canAdd()) return false;
    notify(t('hop.docCanvas.toast.elementLimit', { max: MAX_CANVAS_ELEMENTS }));
    return true;
  };

  const addAndShow = (el: SlideElement): boolean => {
    const added = session.add(el);
    if (added) refresh();
    return added;
  };

  return {
    session,
    refresh,
    addShape(preset) {
      if (full()) return;
      addAndShow(newShape(preset, session.size));
    },
    addTextBox() {
      if (full()) return;
      const box = newTextBox(session.size, t('hop.docCanvas.defaultText'));
      if (addAndShow(box)) stage.startInlineEdit(box.id);
    },
    async addPictures(files) {
      for (const file of imageFilesOf(files)) {
        if (full()) return;
        const data = await readPictureFile(file);
        if (!data) {
          notify(t('hop.docCanvas.toast.pictureFailed'));
          continue;
        }
        addAndShow(newPicture(data.dataUrl, data.mime, data, session.size, { name: data.name, alt: data.name }));
      }
    },
    addChart(spec) {
      if (full()) return false;
      return addAndShow(newChart(spec, session.size));
    },
    updateChart(id, spec) {
      const chart = findElement(session.deck, id);
      if (chart?.kind !== 'chart') return false;
      const changed = session.edit(() => {
        applyChartSpec(chart, spec);
        return true;
      });
      refresh();
      return changed;
    },
    deleteSelected() {
      if (session.deleteSelected()) refresh();
    },
    reorder(action) {
      if (session.reorder(action)) refresh();
    },
    undo() {
      if (session.undo()) refresh();
    },
    redo() {
      if (session.redo()) refresh();
    },
    nudge(dx, dy) {
      if (session.nudge(dx, dy)) refresh();
    },
    setRatio(id) {
      if (session.setRatio(id)) refresh();
    },
    setBackground(background) {
      if (session.setBackground(background)) refresh();
    },
    format(change) {
      const target = session.selected;
      if (!target) return;
      if (session.edit(() => change(target))) refresh();
    },
    editSelected() {
      const target = session.selected;
      if (!target) return;
      if (target.kind === 'chart') options.requestChart(target);
      else if (target.kind === 'text' || target.kind === 'shape') stage.startInlineEdit(target.id);
    },
  };
}

/** The spec a chart element currently shows, for the chart data sheet. */
export function chartSpecOf(chart: ChartElement): ChartSpec {
  return slideChartToSpec(chart);
}
