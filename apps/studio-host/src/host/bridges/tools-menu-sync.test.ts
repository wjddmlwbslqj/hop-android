import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { APP_MODE_CHANGED_EVENT, type AppMode } from './app-mode';
import {
  applyActiveViewState,
  mountToolsRouter,
  readToolsViewStateForTests,
  reportDocumentViewState,
  resetToolsViewStatesForTests,
  type ToolsSheetHost,
  type ToolsSlideHost,
} from './tools-menu-sync';
import { TOOLS_ROUTE_EVENT, routeToolCommand, type ViewState } from './tools-router';

/** A just-enough DOM: the menu items the router paints, the app root and the window event target. */
class FakeItem {
  active = false;
  checked = 'false';
  classList = {
    toggle: (name: string, on: boolean) => {
      if (name === 'is-active') this.active = on;
    },
  };
  setAttribute(name: string, value: string) {
    if (name === 'aria-checked') this.checked = value;
  }
}

interface Fake {
  mode: AppMode;
  dark: FakeItem[];
  focus: FakeItem[];
  listeners: Map<string, Set<(event: Event) => void>>;
}

function installDom(): Fake {
  const fake: Fake = { mode: 'document', dark: [new FakeItem(), new FakeItem()], focus: [new FakeItem()], listeners: new Map() };
  vi.stubGlobal('document', {
    getElementById: () => ({ dataset: { appMode: fake.mode } }),
    querySelectorAll: (selector: string) => (selector.includes('dark-pages') ? fake.dark : selector.includes('focus-mode') ? fake.focus : []),
  });
  vi.stubGlobal('window', {
    addEventListener: (type: string, fn: (event: Event) => void) => {
      if (!fake.listeners.has(type)) fake.listeners.set(type, new Set());
      fake.listeners.get(type)!.add(fn);
    },
    removeEventListener: (type: string, fn: (event: Event) => void) => fake.listeners.get(type)?.delete(fn),
  });
  return fake;
}

function switchMode(fake: Fake, mode: AppMode): void {
  const previous = fake.mode;
  fake.mode = mode;
  for (const fn of [...(fake.listeners.get(APP_MODE_CHANGED_EVENT) ?? [])]) {
    fn(new CustomEvent(APP_MODE_CHANGED_EVENT, { detail: { mode, previous } }));
  }
}

function fakeHost(initial: ViewState = { dark: false, focus: false }) {
  let state = { ...initial };
  const listeners = new Set<(s: ViewState) => void>();
  return {
    reading: false,
    runCommand: vi.fn((_id: string, _arg?: string | number) => true),
    set(next: ViewState) {
      state = { ...next };
      listeners.forEach((fn) => fn(state));
    },
    isDarkMode: () => state.dark,
    isFocusMode: () => state.focus,
    onViewModeChange(fn: (s: ViewState) => void) {
      listeners.add(fn);
      return () => listeners.delete(fn);
    },
    getReadAloudState() {
      return { visible: this.reading };
    },
    listenerCount: () => listeners.size,
  };
}

function fakeBus() {
  const handlers = new Map<string, (...args: unknown[]) => void>();
  return {
    on: (event: string, handler: (...args: unknown[]) => void) => {
      handlers.set(event, handler);
      return () => handlers.delete(event);
    },
    fire: (event: string, ...args: unknown[]) => handlers.get(event)?.(...args),
    has: (event: string) => handlers.has(event),
  };
}

const mark = (items: FakeItem[]) => items.map((i) => `${i.active}/${i.checked}`);

describe('tools router mount', () => {
  let fake: Fake;
  beforeEach(() => {
    fake = installDom();
    resetToolsViewStatesForTests();
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('runs the sheet command a route names, and the stop command while reading', () => {
    const sheet = fakeHost();
    const bus = fakeBus();
    mountToolsRouter({ eventBus: bus, getSheetHost: () => sheet as unknown as ToolsSheetHost, getSlideHost: () => null });
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('tools:word-count', 'spreadsheet'));
    expect(sheet.runCommand).toHaveBeenLastCalledWith('sheet:stats');
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('tools:read-aloud', 'spreadsheet'));
    expect(sheet.runCommand).toHaveBeenLastCalledWith('sheet:read-aloud');
    sheet.reading = true;
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('tools:read-aloud', 'spreadsheet'));
    expect(sheet.runCommand).toHaveBeenLastCalledWith('sheet:stop-read-aloud');
  });

  it('runs the slide host command behind a slide route', () => {
    const slide = fakeHost();
    const bus = fakeBus();
    mountToolsRouter({ eventBus: bus, getSheetHost: () => null, getSlideHost: () => slide as unknown as ToolsSlideHost });
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('tools:word-count', 'presentation'));
    expect(slide.runCommand).toHaveBeenLastCalledWith('view.stats');
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('view:dark-pages', 'presentation'));
    expect(slide.runCommand).toHaveBeenLastCalledWith('view.dark');
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('view:focus-mode', 'presentation'));
    expect(slide.runCommand).toHaveBeenLastCalledWith('view.focus');
    slide.reading = true;
    bus.fire(TOOLS_ROUTE_EVENT, routeToolCommand('tools:read-aloud', 'presentation'));
    expect(slide.runCommand).toHaveBeenLastCalledWith('speech.stop');
  });

  it('ignores document routes, hostile payloads and missing hosts without throwing', () => {
    const sheet = fakeHost();
    const slide = fakeHost();
    const bus = fakeBus();
    mountToolsRouter({
      eventBus: bus,
      getSheetHost: () => sheet as unknown as ToolsSheetHost,
      getSlideHost: () => slide as unknown as ToolsSlideHost,
    });
    for (const payload of [routeToolCommand('tools:word-count', 'document'), null, undefined, 42, 'sheet:stats', {}, { target: 'spreadsheet' }, { target: '__proto__', run: 'x' }, { target: 'spreadsheet', run: 7 }]) {
      expect(() => bus.fire(TOOLS_ROUTE_EVENT, payload)).not.toThrow();
    }
    expect(sheet.runCommand).not.toHaveBeenCalled();
    expect(slide.runCommand).not.toHaveBeenCalled();

    const lonely = fakeBus();
    mountToolsRouter({ eventBus: lonely, getSheetHost: () => undefined, getSlideHost: () => null });
    expect(() => lonely.fire(TOOLS_ROUTE_EVENT, routeToolCommand('view:focus-mode', 'spreadsheet'))).not.toThrow();
    expect(() => lonely.fire(TOOLS_ROUTE_EVENT, routeToolCommand('view:focus-mode', 'presentation'))).not.toThrow();
  });

  it('a payload naming an unknown workspace command is passed to the host, which refuses it', () => {
    const sheet = fakeHost();
    sheet.runCommand.mockReturnValue(false);
    const bus = fakeBus();
    mountToolsRouter({ eventBus: bus, getSheetHost: () => sheet as unknown as ToolsSheetHost, getSlideHost: () => null });
    expect(() => bus.fire(TOOLS_ROUTE_EVENT, { target: 'spreadsheet', commandId: 'x', action: 'stats', run: 'sheet:nope' })).not.toThrow();
    expect(sheet.runCommand).toHaveBeenCalledWith('sheet:nope');
  });

  it('shows the state of the workspace on screen and keeps the others separate', () => {
    const sheet = fakeHost();
    const slide = fakeHost();
    const bus = fakeBus();
    mountToolsRouter({
      eventBus: bus,
      getSheetHost: () => sheet as unknown as ToolsSheetHost,
      getSlideHost: () => slide as unknown as ToolsSlideHost,
    });

    reportDocumentViewState({ dark: true, focus: false });
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);
    expect(mark(fake.focus)).toEqual(['false/false']);

    switchMode(fake, 'spreadsheet');
    expect(mark(fake.dark)).toEqual(['false/false', 'false/false']);
    sheet.set({ dark: false, focus: true });
    expect(mark(fake.focus)).toEqual(['true/true']);
    expect(mark(fake.dark)).toEqual(['false/false', 'false/false']);

    switchMode(fake, 'presentation');
    expect(mark(fake.dark)).toEqual(['false/false', 'false/false']);
    expect(mark(fake.focus)).toEqual(['false/false']);
    slide.set({ dark: true, focus: false });
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);

    // a change in a workspace that is not on screen is remembered but not painted
    sheet.set({ dark: true, focus: true });
    expect(mark(fake.focus)).toEqual(['false/false']);

    switchMode(fake, 'document');
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);
    expect(mark(fake.focus)).toEqual(['false/false']);
    switchMode(fake, 'spreadsheet');
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);
    expect(mark(fake.focus)).toEqual(['true/true']);

    expect(readToolsViewStateForTests('document')).toEqual({ dark: true, focus: false });
    expect(readToolsViewStateForTests('presentation')).toEqual({ dark: true, focus: false });
  });

  it('reads the state a host already has when it is first seen', () => {
    const sheet = fakeHost({ dark: true, focus: false });
    fake.mode = 'spreadsheet';
    mountToolsRouter({ eventBus: fakeBus(), getSheetHost: () => sheet as unknown as ToolsSheetHost, getSlideHost: () => null });
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);
  });

  it('picks up a host that is created after the router (lazy getters) on the next workspace switch', () => {
    let sheet: ReturnType<typeof fakeHost> | null = null;
    mountToolsRouter({ eventBus: fakeBus(), getSheetHost: () => sheet as unknown as ToolsSheetHost, getSlideHost: () => null });
    sheet = fakeHost({ dark: true, focus: false });
    switchMode(fake, 'spreadsheet');
    expect(mark(fake.dark)).toEqual(['true/true', 'true/true']);
  });

  it('dispose removes the route handler, the host subscriptions and the workspace listener', () => {
    const sheet = fakeHost();
    const bus = fakeBus();
    const handle = mountToolsRouter({ eventBus: bus, getSheetHost: () => sheet as unknown as ToolsSheetHost, getSlideHost: () => null });
    expect(bus.has(TOOLS_ROUTE_EVENT)).toBe(true);
    expect(sheet.listenerCount()).toBe(1);
    handle.dispose();
    expect(bus.has(TOOLS_ROUTE_EVENT)).toBe(false);
    expect(sheet.listenerCount()).toBe(0);
    expect(fake.listeners.get(APP_MODE_CHANGED_EVENT)?.size ?? 0).toBe(0);
  });

  it('applyActiveViewState is a no-op without a document', () => {
    vi.unstubAllGlobals();
    expect(() => applyActiveViewState('document')).not.toThrow();
  });
});
