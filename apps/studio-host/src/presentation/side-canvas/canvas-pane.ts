/**
 * The side canvas pane: header (title, insert/apply, close), settings row, tool row, format row, the canvas and a
 * discard confirmation. It lives in the document editor row next to the page (a bottom sheet on phones, see
 * `styles/doc-canvas.css`) and keeps every key, paste and drop to itself.
 */
import type { ChartElement } from '../model/slide-model';
import { enterPaneSlot, leavePaneSlot, raisePaneSlot } from '../../spreadsheet/side-sheet/pane-slot';
import { button, el } from './canvas-dom';
import { createCanvasEditor, type CanvasEditor } from './canvas-editor';
import { createCanvasInspector } from './canvas-inspector';
import { installCanvasKeys } from './canvas-keys';
import { imageFilesOf } from './canvas-media';
import type { CanvasSession } from './canvas-session';
import { createCanvasStage } from './canvas-stage';
import { createCanvasToolbar } from './canvas-toolbar';
import { createCanvasTopbar } from './canvas-topbar';

export type CanvasPaneMode = 'insert' | 'edit';

export interface CanvasPaneOptions {
  container: HTMLElement;
  session: CanvasSession;
  mode: CanvasPaneMode;
  t(key: string, params?: Record<string, string | number>): string;
  notify(message: string): void;
  requestChart(existing: ChartElement | null): void;
  onApply(): void;
  /** header close button / Escape on an empty selection; the owner decides whether to confirm first */
  onClose(): void;
}

export interface CanvasPane {
  readonly element: HTMLElement;
  readonly editor: CanvasEditor;
  refresh(): void;
  setBusy(busy: boolean): void;
  setHidden(hidden: boolean): void;
  askDiscard(onDiscard: () => void): void;
  focus(): void;
  destroy(): void;
}

export const PANE_CLASS = 'hop-dc-pane';
const PANE_ID = 'hop-doc-canvas-pane';

function markOpen(container: HTMLElement, open: boolean): void {
  const root = document.getElementById('studio-root');
  for (const node of [container, root]) {
    if (!node) continue;
    if (open) node.dataset.docCanvasOpen = 'true';
    else delete node.dataset.docCanvasOpen;
  }
}

function buildHeader(options: CanvasPaneOptions) {
  const { t } = options;
  const header = el('div', 'hop-dc-header');
  const title = el('span', 'hop-dc-title');
  title.textContent = t(options.mode === 'edit' ? 'hop.docCanvas.titleEdit' : 'hop.docCanvas.title');
  const apply = el('button', 'hop-dc-apply', { type: 'button' });
  apply.textContent = `✓ ${t(options.mode === 'edit' ? 'hop.docCanvas.applyEdit' : 'hop.docCanvas.apply')}`;
  apply.addEventListener('click', () => options.onApply());
  const close = button({ label: t('hop.common.close'), className: 'hop-dc-close', onClick: () => options.onClose() });
  close.textContent = '×';
  header.append(title, apply, close);
  return { header, apply };
}

function buildConfirm(t: CanvasPaneOptions['t']) {
  const box = el('div', 'hop-dc-confirm', { role: 'alertdialog', 'aria-label': t('hop.docCanvas.discard.title') });
  box.hidden = true;
  const text = el('div', 'hop-dc-confirm-text');
  const strong = el('strong', '');
  strong.textContent = t('hop.docCanvas.discard.title');
  const body = el('span', '');
  body.textContent = t('hop.docCanvas.discard.body');
  text.append(strong, body);
  const keep = el('button', 'hop-dc-pill', { type: 'button' });
  keep.textContent = t('hop.docCanvas.discard.keep');
  const discard = el('button', 'hop-dc-pill is-danger', { type: 'button' });
  discard.textContent = t('hop.docCanvas.discard.confirm');
  box.append(text, keep, discard);
  return { box, keep, discard };
}

export function createCanvasPane(options: CanvasPaneOptions): CanvasPane {
  const { container, session, t } = options;
  const root = el('aside', PANE_CLASS, { id: PANE_ID, tabindex: '-1', 'aria-label': t('hop.docCanvas.ariaLabel'), 'data-mode': options.mode });
  const { header, apply } = buildHeader(options);
  const confirm = buildConfirm(t);
  const wrap = el('div', 'hop-dc-stage-wrap');
  const hint = el('div', 'hop-dc-hint');
  hint.textContent = t('hop.docCanvas.emptyHint');

  let busy = false;
  let toolbarRef: ReturnType<typeof createCanvasToolbar> | null = null;
  const refresh = (): void => {
    topbar.update();
    toolbarRef?.update();
    inspector.update();
    hint.hidden = !session.isEmpty();
    apply.disabled = busy || session.isEmpty();
  };

  const stage = createCanvasStage({ session, onChange: refresh, onEditChart: options.requestChart });
  const editor = createCanvasEditor({ session, stage, t, notify: options.notify, requestChart: options.requestChart, onChange: refresh });
  const topbar = createCanvasTopbar({ editor, stage, t });
  const toolbar = createCanvasToolbar({ editor, t, onChartTool: () => options.requestChart(null) });
  toolbarRef = toolbar;
  const inspector = createCanvasInspector({ editor, t });

  wrap.append(stage.element, hint);
  root.append(header, confirm.box, topbar.element, toolbar.element, inspector.element, wrap);

  const dragTarget = stage.element;
  const hasFiles = (event: DragEvent): boolean => Array.from(event.dataTransfer?.types ?? []).includes('Files');
  dragTarget.addEventListener('dragover', (event) => {
    if (!hasFiles(event)) return;
    event.preventDefault();
    dragTarget.classList.add('is-drop');
  });
  dragTarget.addEventListener('dragleave', () => dragTarget.classList.remove('is-drop'));
  dragTarget.addEventListener('drop', (event) => {
    dragTarget.classList.remove('is-drop');
    if (!hasFiles(event)) return;
    event.preventDefault();
    event.stopPropagation();
    void editor.addPictures(imageFilesOf(event.dataTransfer?.files));
  });

  const removeKeys = installCanvasKeys({
    pane: root,
    editor,
    closePopovers: () => {
      const wasOpen = toolbar.shapePicker.isOpen();
      toolbar.shapePicker.close();
      return wasOpen;
    },
    requestApply: () => {
      if (!apply.disabled) options.onApply();
    },
    requestClose: options.onClose,
  });

  container.append(root);
  markOpen(container, true);
  // one visible side pane per container: a side sheet already open there is parked (kept), not crushed beside it
  if (enterPaneSlot(container, root) > 0) options.notify(t('hop.paneSlot.parked'));
  stage.render();
  refresh();

  return {
    element: root,
    editor,
    refresh() {
      stage.render();
      refresh();
    },
    setBusy(value) {
      busy = value;
      root.dataset.busy = String(value);
      root.setAttribute('aria-busy', String(value));
      refresh();
    },
    setHidden(hidden) {
      root.hidden = hidden;
    },
    askDiscard(onDiscard) {
      confirm.box.hidden = false;
      confirm.keep.onclick = () => {
        confirm.box.hidden = true;
      };
      confirm.discard.onclick = () => {
        confirm.box.hidden = true;
        onDiscard();
      };
      confirm.keep.focus();
    },
    focus: () => {
      raisePaneSlot(container, root);
      root.focus({ preventScroll: true });
    },
    destroy() {
      removeKeys();
      toolbar.destroy();
      stage.destroy();
      root.remove();
      markOpen(container, false);
      leavePaneSlot(container, root);
    },
  };
}
