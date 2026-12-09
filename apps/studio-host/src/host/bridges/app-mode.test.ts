import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  APP_MODE_CHANGED_EVENT,
  getAppMode,
  isDocumentMode,
  onAppModeChange,
  parseAppMode,
  stopAppModeObserver,
  type AppModeChange,
} from './app-mode';

describe('parseAppMode', () => {
  it.each([
    ['document', 'document'],
    ['spreadsheet', 'spreadsheet'],
    ['presentation', 'presentation'],
    ['', 'document'],
    [undefined, 'document'],
    [null, 'document'],
    ['hwp', 'document'],
    ['SPREADSHEET', 'document'],
  ] as const)('%j -> %s', (raw, expected) => {
    expect(parseAppMode(raw)).toBe(expected);
  });
});

describe('getAppMode / isDocumentMode', () => {
  it('reads data-app-mode from the given root', () => {
    expect(getAppMode({ dataset: { appMode: 'presentation' } })).toBe('presentation');
    expect(isDocumentMode({ dataset: { appMode: 'spreadsheet' } })).toBe(false);
    expect(isDocumentMode({ dataset: {} })).toBe(true);
  });

  it('treats a missing root as document mode (node/no DOM)', () => {
    expect(getAppMode(null)).toBe('document');
  });
});

class FakeMutationObserver {
  static instances: FakeMutationObserver[] = [];
  disconnected = false;
  observed: { target: unknown; options: unknown } | null = null;
  constructor(readonly callback: () => void) {
    FakeMutationObserver.instances.push(this);
  }
  observe(target: unknown, options: unknown): void {
    this.observed = { target, options };
  }
  disconnect(): void {
    this.disconnected = true;
  }
}

describe('onAppModeChange', () => {
  const root = { dataset: { appMode: 'document' } as Record<string, string> };

  function install(): EventTarget {
    const win = new EventTarget();
    FakeMutationObserver.instances = [];
    vi.stubGlobal('window', win);
    vi.stubGlobal('MutationObserver', FakeMutationObserver);
    vi.stubGlobal('document', { getElementById: (id: string) => (id === 'studio-root' ? root : null) });
    root.dataset.appMode = 'document';
    return win;
  }

  afterEach(() => {
    stopAppModeObserver();
    vi.unstubAllGlobals();
  });

  it('publishes hop-app-mode-changed once per real change and ignores rewrites of the same value', () => {
    install();
    const seen: AppModeChange[] = [];
    const off = onAppModeChange((change) => seen.push(change));
    const observer = FakeMutationObserver.instances[0];
    expect(observer.observed?.options).toEqual({ attributes: true, attributeFilter: ['data-app-mode'] });

    root.dataset.appMode = 'spreadsheet';
    observer.callback();
    observer.callback(); // duplicate record for the same value
    root.dataset.appMode = 'presentation';
    observer.callback();
    root.dataset.appMode = 'presentation'; // show() + syncAppSwitcherUi both write
    observer.callback();

    expect(seen).toEqual([
      { mode: 'spreadsheet', previous: 'document' },
      { mode: 'presentation', previous: 'spreadsheet' },
    ]);
    off();
    root.dataset.appMode = 'document';
    observer.callback();
    expect(seen).toHaveLength(2);
  });

  it('shares one observer between subscribers and also dispatches the window event', () => {
    const win = install();
    const a = vi.fn();
    const b = vi.fn();
    onAppModeChange(a);
    onAppModeChange(b);
    expect(FakeMutationObserver.instances).toHaveLength(1);

    const raw = vi.fn();
    win.addEventListener(APP_MODE_CHANGED_EVENT, raw);
    root.dataset.appMode = 'spreadsheet';
    FakeMutationObserver.instances[0].callback();
    expect(a).toHaveBeenCalledTimes(1);
    expect(b).toHaveBeenCalledTimes(1);
    expect(raw).toHaveBeenCalledTimes(1);
  });

  it('stopAppModeObserver disconnects the observer', () => {
    install();
    onAppModeChange(() => undefined);
    stopAppModeObserver();
    expect(FakeMutationObserver.instances[0].disconnected).toBe(true);
  });
});
