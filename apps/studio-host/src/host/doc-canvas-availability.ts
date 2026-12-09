/**
 * Visual state of the "Edit graphic" buttons. The Hangul toolbar and the Word ribbon do not grey out a button when its
 * command is not executable (only the menu does), so a click on "Edit graphic" without a re-editable picture would
 * look like a dead button. This keeps `data-unavailable` / `aria-disabled` of those buttons in step with the command.
 * The dispatcher still refuses the command; this is only the visible half.
 */
export const GRAPHIC_EDIT_COMMAND = 'insert:graphic-edit';

/** Menu items are greyed by the menu bar itself every time it opens. */
const BUTTON_SELECTOR = `[data-cmd="${GRAPHIC_EDIT_COMMAND}"]:not(.md-item)`;

interface ButtonLike {
  setAttribute(name: string, value: string): void;
  removeAttribute(name: string): void;
}

export interface ButtonRoot {
  querySelectorAll(selector: string): ArrayLike<ButtonLike>;
}

export interface AvailabilityBus {
  on(event: string, handler: () => void): unknown;
}

export interface AvailabilityDeps {
  eventBus: AvailabilityBus;
  isEnabled(commandId: string): boolean;
  root?: ButtonRoot;
  /** Coalesces bursts of selection events; defaults to the next animation frame. */
  schedule?: (run: () => void) => void;
}

/** Events after which the selection (and with it the answer) may have changed. */
export const AVAILABILITY_EVENTS = ['command-state-changed', 'picture-object-selection-changed'] as const;

export function applyGraphicEditAvailability(enabled: boolean, root: ButtonRoot): void {
  const buttons = root.querySelectorAll(BUTTON_SELECTOR);
  for (let i = 0; i < buttons.length; i += 1) {
    const button = buttons[i]!;
    if (enabled) {
      button.removeAttribute('data-unavailable');
      button.removeAttribute('aria-disabled');
    } else {
      button.setAttribute('data-unavailable', 'true');
      button.setAttribute('aria-disabled', 'true');
    }
  }
}

function nextFrame(run: () => void): void {
  if (typeof requestAnimationFrame === 'function') requestAnimationFrame(run);
  else setTimeout(run, 16);
}

/** Subscribes once; returns a function that runs a sync immediately (used at startup and by tests). */
export function installGraphicEditAvailability(deps: AvailabilityDeps): () => void {
  const root = deps.root ?? document;
  const schedule = deps.schedule ?? nextFrame;
  let pending = false;
  const syncNow = (): void => {
    pending = false;
    let enabled = false;
    try {
      enabled = deps.isEnabled(GRAPHIC_EDIT_COMMAND);
    } catch {
      enabled = false;
    }
    applyGraphicEditAvailability(enabled, root);
  };
  const request = (): void => {
    if (pending) return;
    pending = true;
    schedule(syncNow);
  };
  for (const event of AVAILABILITY_EVENTS) deps.eventBus.on(event, request);
  syncNow();
  return syncNow;
}
