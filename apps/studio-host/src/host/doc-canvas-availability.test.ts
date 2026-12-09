import { describe, expect, it } from 'vitest';
import {
  applyGraphicEditAvailability,
  AVAILABILITY_EVENTS,
  GRAPHIC_EDIT_COMMAND,
  installGraphicEditAvailability,
  type ButtonRoot,
} from './doc-canvas-availability';

function fakeButton() {
  const attrs = new Map<string, string>();
  return {
    attrs,
    setAttribute: (name: string, value: string) => void attrs.set(name, value),
    removeAttribute: (name: string) => void attrs.delete(name),
  };
}

function fakeRoot(buttons: ReturnType<typeof fakeButton>[]): ButtonRoot & { selectors: string[] } {
  const selectors: string[] = [];
  return {
    selectors,
    querySelectorAll(selector: string) {
      selectors.push(selector);
      return buttons;
    },
  };
}

function fakeBus() {
  const handlers = new Map<string, Array<() => void>>();
  return {
    on(event: string, handler: () => void) {
      handlers.set(event, [...(handlers.get(event) ?? []), handler]);
    },
    emit(event: string) {
      for (const handler of handlers.get(event) ?? []) handler();
    },
    events: () => [...handlers.keys()],
  };
}

describe('graphic edit button availability', () => {
  it('marks buttons unavailable and available again', () => {
    const a = fakeButton();
    const b = fakeButton();
    const root = fakeRoot([a, b]);
    applyGraphicEditAvailability(false, root);
    expect(a.attrs.get('data-unavailable')).toBe('true');
    expect(b.attrs.get('aria-disabled')).toBe('true');
    applyGraphicEditAvailability(true, root);
    expect(a.attrs.size).toBe(0);
    expect(b.attrs.size).toBe(0);
  });

  it('never touches the menu item (the menu bar greys that one itself)', () => {
    const root = fakeRoot([]);
    applyGraphicEditAvailability(false, root);
    expect(root.selectors[0]).toContain(GRAPHIC_EDIT_COMMAND);
    expect(root.selectors[0]).toContain(':not(.md-item)');
  });

  it('syncs once at startup and after selection events, coalescing bursts', () => {
    const button = fakeButton();
    const bus = fakeBus();
    let enabled = false;
    const queued: Array<() => void> = [];
    installGraphicEditAvailability({
      eventBus: bus,
      isEnabled: () => enabled,
      root: fakeRoot([button]),
      schedule: (run) => queued.push(run),
    });
    expect(bus.events().sort()).toEqual([...AVAILABILITY_EVENTS].sort());
    expect(button.attrs.get('data-unavailable')).toBe('true');

    enabled = true;
    bus.emit('picture-object-selection-changed');
    bus.emit('command-state-changed');
    bus.emit('command-state-changed');
    expect(queued).toHaveLength(1);
    queued.shift()!();
    expect(button.attrs.has('data-unavailable')).toBe(false);

    enabled = false;
    bus.emit('command-state-changed');
    expect(queued).toHaveLength(1);
    queued.shift()!();
    expect(button.attrs.get('data-unavailable')).toBe('true');
  });

  it('treats a failing availability check as unavailable', () => {
    const button = fakeButton();
    installGraphicEditAvailability({
      eventBus: fakeBus(),
      isEnabled: () => {
        throw new Error('no document');
      },
      root: fakeRoot([button]),
      schedule: (run) => run(),
    });
    expect(button.attrs.get('data-unavailable')).toBe('true');
  });
});
