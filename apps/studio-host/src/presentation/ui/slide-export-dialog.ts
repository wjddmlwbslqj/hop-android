/**
 * Export dialog of the slide workspace: pick Markdown / handout / PNG ZIP, set the options, watch the progress,
 * cancel. The work itself is `runSlideExport` (injected as `run`); the chosen options are remembered.
 *
 * While an export runs the form is locked, Esc / the close button / a click outside ask it to cancel instead of
 * closing, and a second "Export" click is ignored, so rapid clicks can never start two exports.
 */
import { t } from '../../hop-i18n';
import { loadExportOptions, saveExportOptions, type ExportFormat, type StorageLike } from '../model/export-options';
import type { ExportOutcome, ExportProgress, ExportRun } from './slide-export-actions';
import { createExportForm } from './slide-export-form';
import { openSlideModal } from './slide-modal';
import { pluralKey } from '../../hop-i18n/plural';

export interface SlideExportDialogDeps {
  storage?: StorageLike | null;
  run(run: ExportRun): Promise<ExportOutcome>;
  toast(message: string): void;
}

export interface SlideExportDialog {
  /** open (or re-use the open dialog) with `format` preselected */
  open(format?: ExportFormat): void;
  close(): void;
  isOpen(): boolean;
  isRunning(): boolean;
  destroy(): void;
}

/** One toast for a finished export: what happened, plus how many slide images had to be left out. */
export function outcomeMessage(outcome: ExportOutcome): string | null {
  if (outcome.kind === 'error') return outcome.message;
  if (outcome.kind === 'cancelled') return t('hop.slideExport.cancelled');
  const base = outcome.kind === 'opened' ? t('hop.slideExport.handoutOpened') : t('hop.slideExport.saved', { name: outcome.fileName });
  return outcome.skipped > 0 ? `${base} ${t(pluralKey('hop.slideExport.imagesSkipped', outcome.skipped), { count: outcome.skipped })}` : base;
}

function button(className: string, label: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = className;
  b.textContent = label;
  return b;
}

/** Progress line + error box under the form. */
function createStatusArea() {
  const status = document.createElement('div');
  status.className = 'hop-sex-status';
  status.setAttribute('role', 'status');
  status.hidden = true;
  const progress = document.createElement('progress');
  progress.className = 'hop-sex-progress';
  const text = document.createElement('span');
  status.append(progress, text);
  const alert = document.createElement('div');
  alert.className = 'hop-sex-alert';
  alert.setAttribute('role', 'alert');
  alert.hidden = true;
  return {
    elements: [status, alert] as const,
    working() {
      alert.hidden = true;
      status.hidden = false;
      progress.hidden = false;
      progress.removeAttribute('value');
      text.textContent = t('hop.slideExport.working');
    },
    progress(p: ExportProgress) {
      status.hidden = false;
      if (p.phase === 'render') {
        progress.max = Math.max(1, p.total);
        progress.value = p.done;
        text.textContent = t('hop.slideExport.renderProgress', { done: p.done, total: p.total });
      } else {
        progress.removeAttribute('value');
        text.textContent = t('hop.slideExport.building');
      }
    },
    cancelled() {
      progress.hidden = true;
      status.hidden = false;
      text.textContent = t('hop.slideExport.cancelled');
    },
    error(message: string) {
      status.hidden = true;
      alert.textContent = message;
      alert.hidden = false;
    },
    clearError() {
      alert.hidden = true;
    },
  };
}

export function createSlideExportDialog(deps: SlideExportDialogDeps): SlideExportDialog {
  let openModal: ReturnType<typeof openSlideModal> | null = null;
  let setFormat: ((format: ExportFormat) => void) | null = null;
  let running = false;
  let cancelRequested = false;

  function build(format: ExportFormat | undefined): void {
    const modal = openSlideModal({
      id: 'hop-slide-export-dialog',
      className: 'hop-sex-dialog',
      title: t('hop.slideExport.dialogTitle'),
      closeLabel: t('hop.common.close'),
      canDismiss: () => {
        if (running) cancelRequested = true;
        return !running;
      },
      onClose: () => {
        cancelRequested = true;
        openModal = null;
        setFormat = null;
      },
    });
    openModal = modal;
    cancelRequested = false;
    const area = createStatusArea();
    const form = createExportForm({ ...loadExportOptions(deps.storage), ...(format ? { format } : {}) }, area.clearError);
    setFormat = form.setFormat;
    modal.body.append(form.element, ...area.elements);
    const secondary = button('hop-sl-dialog-secondary', t('hop.common.close'));
    const primary = button('hop-sl-dialog-primary', t('hop.slideExport.start'));
    primary.id = 'hop-sex-start';
    modal.footer.append(secondary, primary);

    secondary.addEventListener('click', () => {
      if (running) cancelRequested = true;
      else modal.close();
    });
    primary.addEventListener('click', async () => {
      if (running) return;
      const options = form.getOptions();
      saveExportOptions(deps.storage, options);
      running = true;
      cancelRequested = false;
      // a disabled control drops the focus to <body>, where Esc / Tab no longer reach the dialog: keep it on Cancel
      secondary.textContent = t('hop.common.cancel');
      secondary.focus({ preventScroll: true });
      form.setDisabled(true);
      primary.disabled = true;
      area.working();
      const outcome = await deps.run({ options, onProgress: area.progress, isCancelled: () => cancelRequested });
      running = false;
      const message = outcomeMessage(outcome);
      if (outcome.kind === 'saved' || outcome.kind === 'opened') {
        if (message) deps.toast(message);
        modal.close();
        return;
      }
      if (!modal.isOpen()) return;
      form.setDisabled(false);
      primary.disabled = false;
      secondary.textContent = t('hop.common.close');
      if (outcome.kind === 'cancelled') area.cancelled();
      else if (message) area.error(message);
    });
    form.focusFirst();
  }

  return {
    open(format) {
      if (openModal?.isOpen()) {
        if (format && !running) setFormat?.(format);
        return;
      }
      build(format);
    },
    close: () => openModal?.close(),
    isOpen: () => openModal?.isOpen() ?? false,
    isRunning: () => running,
    destroy() {
      cancelRequested = true;
      openModal?.close();
    },
  };
}
