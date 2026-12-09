/**
 * Frame of the side sheet pane: resizer, header (title, size badge, back / apply / close), status line, body slot.
 * Also isolates the pane from host handlers: keys the pane handles never reach window-level shortcuts (slide
 * undo/delete, document shortcuts), and the root carries the class `hop-ts-pane` so hosts can recognise it.
 */
import { t } from '../../hop-i18n';
import { enterPaneSlot, leavePaneSlot } from './pane-slot';
import { SIDE_SHEET_COMPACT_MAX_WIDTH } from './types';

export type StatusTone = 'info' | 'error' | 'ok';

export interface ShellOptions {
  container: HTMLElement;
  paneId: string;
  idPrefix: string;
  mode: 'table' | 'chart';
  title: string;
  ariaLabel: string;
  applyLabel: string;
  /** Also set the legacy `data-table-sheet-open` attribute on the container and on this element. */
  legacyOpenAttrRoot?: HTMLElement | null;
  onCloseClick(): void;
}

export interface ShellHeaderState {
  /** `data-ts-phase` of the pane: table setup / sheet editor. */
  phase: 'setup' | 'editor';
  badge: string;
  showBack: boolean;
  showApply: boolean;
  applyEnabled: boolean;
}

export interface Shell {
  readonly element: HTMLElement;
  readonly body: HTMLElement;
  readonly backButton: HTMLButtonElement;
  readonly applyButton: HTMLButtonElement;
  setHeader(state: ShellHeaderState): void;
  setApplyLabel(text: string): void;
  setStatus(text: string, tone?: StatusTone): void;
  setBusy(busy: boolean): void;
  dispose(): void;
}

const HANDLED_MOD_KEYS = new Set(['z', 'y', 'a', 'c', 'x', 'v']);

/** True for keys the side sheet acts on; everything else (F5, Ctrl+S, Ctrl+P ...) still reaches the host. */
export function paneHandlesKey(event: { key: string; ctrlKey?: boolean; metaKey?: boolean; altKey?: boolean }): boolean {
  if (event.ctrlKey || event.metaKey) return HANDLED_MOD_KEYS.has(event.key.toLowerCase());
  if (event.altKey) return false;
  if (/^F\d{1,2}$/.test(event.key)) return event.key === 'F2';
  return true;
}

function installKeyIsolation(pane: HTMLElement): void {
  for (const type of ['keydown', 'keyup', 'keypress'] as const) {
    pane.addEventListener(type, (event) => {
      if (paneHandlesKey(event)) event.stopPropagation();
    });
  }
  for (const type of ['copy', 'cut', 'paste'] as const) {
    pane.addEventListener(type, (event) => event.stopPropagation());
  }
}

function makeButton(className: string, text: string, id?: string): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = className;
  button.textContent = text;
  if (id) button.id = id;
  return button;
}

function createResizer(pane: HTMLElement, track: (cleanup: (() => void) | null) => void): HTMLElement {
  const resizer = document.createElement('div');
  resizer.className = 'hop-ts-resizer';
  resizer.setAttribute('role', 'separator');
  resizer.setAttribute('aria-orientation', 'vertical');
  resizer.setAttribute('aria-label', t('hop.sideSheet.resizeHandle'));
  resizer.addEventListener('pointerdown', (event) => {
    if (window.innerWidth <= SIDE_SHEET_COMPACT_MAX_WIDTH) return;
    event.preventDefault();
    const startX = event.clientX;
    const origin = pane.getBoundingClientRect().width || 460;
    const onMove = (move: PointerEvent) => {
      const next = Math.max(300, Math.min(window.innerWidth * 0.72, origin + (startX - move.clientX)));
      pane.style.width = `${Math.round(next)}px`;
    };
    const stop = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', stop);
      window.removeEventListener('pointercancel', stop);
      track(null);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', stop);
    window.addEventListener('pointercancel', stop);
    track(stop);
  });
  return resizer;
}

interface HeaderParts {
  element: HTMLElement;
  badge: HTMLElement;
  backButton: HTMLButtonElement;
  applyButton: HTMLButtonElement;
}

function buildHeader(options: ShellOptions): HeaderParts {
  const { idPrefix } = options;
  const header = document.createElement('div');
  header.className = 'hop-ts-header';
  const titleWrap = document.createElement('div');
  titleWrap.className = 'hop-ts-title-wrap';
  const titleEl = document.createElement('span');
  titleEl.className = 'hop-ts-title';
  titleEl.textContent = options.title;
  const badge = document.createElement('span');
  badge.id = `${idPrefix}-dim-badge`;
  badge.className = 'hop-ts-dim-badge';
  titleWrap.append(titleEl, badge);

  const actions = document.createElement('div');
  actions.className = 'hop-ts-header-actions';
  const backButton = makeButton('hop-ts-btn', t('hop.tableSheet.changeSize'), `${idPrefix}-back-setup-btn`);
  const applyButton = makeButton('hop-ts-btn is-primary', `✓ ${options.applyLabel}`, `${idPrefix}-insert-btn`);
  const closeButton = makeButton('hop-ts-close', '×');
  closeButton.setAttribute('aria-label', t('hop.common.close'));
  closeButton.addEventListener('click', () => options.onCloseClick());
  actions.append(backButton, applyButton, closeButton);
  header.append(titleWrap, actions);
  return { element: header, badge, backButton, applyButton };
}

function buildStatus(): HTMLElement {
  const status = document.createElement('div');
  status.className = 'hop-ts-status';
  status.setAttribute('role', 'status');
  status.setAttribute('aria-live', 'polite');
  status.hidden = true;
  return status;
}

/** `data-side-sheet-open` on the container; the legacy `data-table-sheet-open` too when the document instance asks. */
function markOpen(container: HTMLElement, legacyRoot: HTMLElement | null | undefined): void {
  container.dataset.sideSheetOpen = 'true';
  if (legacyRoot === undefined) return;
  container.dataset.tableSheetOpen = 'true';
  if (legacyRoot) legacyRoot.dataset.tableSheetOpen = 'true';
}

function markClosed(container: HTMLElement, legacyRoot: HTMLElement | null | undefined): void {
  delete container.dataset.sideSheetOpen;
  if (legacyRoot === undefined) return;
  delete container.dataset.tableSheetOpen;
  if (legacyRoot) delete legacyRoot.dataset.tableSheetOpen;
}

interface PaneParts {
  pane: HTMLElement;
  header: HeaderParts;
  status: HTMLElement;
  body: HTMLElement;
  stopDrag(): void;
}

function buildPane(options: ShellOptions): PaneParts {
  const pane = document.createElement('aside');
  pane.id = options.paneId;
  pane.className = 'hop-ts-pane';
  pane.dataset.tsMode = options.mode;
  pane.dataset.tsPhase = 'editor';
  pane.setAttribute('aria-label', options.ariaLabel);

  let dragCleanup: (() => void) | null = null;
  const resizer = createResizer(pane, (cleanup) => {
    dragCleanup = cleanup;
  });
  const header = buildHeader(options);
  const status = buildStatus();
  const body = document.createElement('div');
  body.className = 'hop-ts-body';
  pane.append(resizer, header.element, status, body);
  installKeyIsolation(pane);
  return { pane, header, status, body, stopDrag: () => dragCleanup?.() };
}

function setShellStatus(status: HTMLElement, text: string, tone: StatusTone): void {
  status.hidden = text === '';
  status.textContent = text;
  status.dataset.tone = tone;
}

export function createShell(options: ShellOptions): Shell {
  const { container } = options;
  const { pane, header, status, body, stopDrag } = buildPane(options);
  container.appendChild(pane);
  markOpen(container, options.legacyOpenAttrRoot);
  // one visible side pane per container: a side canvas already open there is parked (kept), not shown next to it
  const parked = enterPaneSlot(container, pane);
  if (parked > 0) setShellStatus(status, t('hop.paneSlot.parked'), 'info');

  return {
    element: pane,
    body,
    backButton: header.backButton,
    applyButton: header.applyButton,
    setHeader(state) {
      pane.dataset.tsPhase = state.phase;
      header.badge.textContent = state.badge;
      header.backButton.hidden = !state.showBack;
      header.applyButton.hidden = !state.showApply;
      header.applyButton.disabled = !state.applyEnabled;
    },
    setApplyLabel(text) {
      header.applyButton.textContent = `✓ ${text}`;
    },
    setStatus(text, tone = 'info') {
      setShellStatus(status, text, tone);
    },
    setBusy(busy) {
      pane.dataset.tsBusy = busy ? 'true' : 'false';
      pane.setAttribute('aria-busy', String(busy));
      if (busy) header.applyButton.disabled = true;
    },
    dispose() {
      stopDrag();
      pane.remove();
      markClosed(container, options.legacyOpenAttrRoot);
      leavePaneSlot(container, pane);
    },
  };
}
