import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { PRINT_ROOT_ID, PRINT_STYLE_ID, printOrientationFromPageCss, removePrintJob, runPrintJob } from './print-job';

class FakeElement {
  id = '';
  className = '';
  textContent: string | null = '';
  innerHTML = '';
  dataset: Record<string, string> = {};
  children: FakeElement[] = [];
  private attrs = new Map<string, string>();
  private parent: FakeElement | null = null;

  constructor(public tagName: string) {}

  setAttribute(name: string, value: string) { this.attrs.set(name, value); }
  getAttribute(name: string) { return this.attrs.get(name) ?? null; }
  appendChild(child: FakeElement): FakeElement {
    child.parent = this;
    this.children.push(child);
    return child;
  }
  remove(): void {
    if (!this.parent) return;
    this.parent.children = this.parent.children.filter((child) => child !== this);
    this.parent = null;
  }
}

class FakeDocument {
  head = new FakeElement('head');
  body = new FakeElement('body');
  createElement(tag: string): FakeElement { return new FakeElement(tag); }
  getElementById(id: string): FakeElement | null {
    return [...this.head.children, ...this.body.children].find((child) => child.id === id) ?? null;
  }
}

interface FakeWindow {
  print: ReturnType<typeof vi.fn>;
  listeners: Map<string, () => void>;
  timers: Array<{ fn: () => void; ms: number; cleared?: boolean }>;
  addEventListener(name: string, fn: () => void): void;
  removeEventListener(name: string, fn: () => void): void;
  setTimeout(fn: () => void, ms: number): number;
  clearTimeout(id: number): void;
}

function makeWindow(): FakeWindow {
  const win: FakeWindow = {
    print: vi.fn(),
    listeners: new Map(),
    timers: [],
    addEventListener(name, fn) { win.listeners.set(name, fn); },
    removeEventListener(name, fn) { if (win.listeners.get(name) === fn) win.listeners.delete(name); },
    setTimeout(fn, ms) { win.timers.push({ fn, ms }); return win.timers.length; },
    clearTimeout(id) { const timer = win.timers[id - 1]; if (timer) timer.cleared = true; },
  };
  return win;
}

describe('runPrintJob', () => {
  let doc: FakeDocument;
  let win: FakeWindow;

  beforeEach(() => {
    doc = new FakeDocument();
    win = makeWindow();
    Object.assign(globalThis, { document: doc, window: win, requestAnimationFrame: (cb: () => void) => { cb(); return 0; } });
  });

  afterEach(() => {
    for (const key of ['document', 'window', 'requestAnimationFrame']) delete (globalThis as Record<string, unknown>)[key];
  });

  const root = () => doc.getElementById(PRINT_ROOT_ID);
  const style = () => doc.getElementById(PRINT_STYLE_ID);

  it('mounts the print-only container and a style that hides everything else', async () => {
    const seen: string[] = [];
    await runPrintJob({
      jobName: 'Book1.xlsx - Sheet1',
      pageCss: '@page { size: 210mm 297mm; margin: 12mm; }',
      extraPrintCss: '.hop-print-sheet { color: #000; }',
      rootData: { pageCount: '3' },
      buildContent(el) {
        seen.push(el.id);
        el.innerHTML = '<p>content</p>';
      },
      print: vi.fn(),
    });
    expect(seen).toEqual([PRINT_ROOT_ID]);
    expect(root()?.getAttribute('aria-hidden')).toBe('true');
    expect(root()?.dataset.jobName).toBe('Book1.xlsx - Sheet1');
    expect(root()?.dataset.pageCount).toBe('3');
    const css = style()?.textContent ?? '';
    expect(css).toContain('@page { size: 210mm 297mm; margin: 12mm; }');
    expect(css).toContain(`@media screen {\n    #${PRINT_ROOT_ID} {\n      display: none;`);
    expect(css).toContain(`body > :not(#${PRINT_ROOT_ID})`);
    expect(css).toContain('.hop-print-sheet { color: #000; }');
  });

  it('passes landscape orientation from the @page size to the platform print call', async () => {
    const print = vi.fn();
    await runPrintJob({ jobName: 'wide', pageCss: '@page { size: 297mm 210mm; margin: 0; }', buildContent() {}, print });
    await runPrintJob({ jobName: 'tall', pageCss: '@page { size: 210mm 297mm; margin: 0; }', buildContent() {}, print });
    expect(print).toHaveBeenNthCalledWith(1, 'wide', { landscape: true });
    expect(print).toHaveBeenNthCalledWith(2, 'tall', { landscape: false });
  });

  it.each([
    ['@page { size: A4 landscape; margin: 10mm; }', true],
    ['@page { size: landscape; }', true],
    ['@page { size: 11in 8.5in; }', true],
    ['@page { size: 29.7cm 210mm; }', true],
    ['@page { size: A4 portrait; }', false],
    ['@page { size: A4; }', false],
    ['@page { size: 210mm 297mm; }', false],
    ['@page { margin: 0; }', false],
  ])('reads orientation from %s', (pageCss, landscape) => {
    expect(printOrientationFromPageCss(pageCss)).toEqual({ landscape });
  });

  it('resets screen-only viewport sizing on html, body and the print root while printing', async () => {
    await runPrintJob({ jobName: 'doc', pageCss: '@page { margin: 0; }', buildContent() {}, print: vi.fn() });
    const css = style()?.textContent ?? '';
    const block = (selector: RegExp) => css.match(selector)?.[1] ?? '';
    const htmlBody = block(/html,\s*body \{([^}]*)\}/);
    for (const rule of ['height: auto !important', 'min-height: 0 !important', 'width: auto !important',
      'overflow: visible !important', 'position: static !important', 'display: block !important']) {
      expect(htmlBody).toContain(rule);
    }
    const printRoot = block(/@media print \{[\s\S]*?#hop-print-root \{([^}]*)\}/);
    for (const rule of ['width: auto !important', 'height: auto !important', 'overflow: visible !important',
      'position: static !important']) {
      expect(printRoot).toContain(rule);
    }
  });

  it('passes the job name to the platform print call and does not also call window.print', async () => {
    const print = vi.fn();
    await runPrintJob({ jobName: 'Budget', pageCss: '', buildContent: () => undefined, print });
    expect(print).toHaveBeenCalledWith('Budget', { landscape: false });
    expect(win.print).not.toHaveBeenCalled();
  });

  it('falls back to window.print when no platform print call is given', async () => {
    await runPrintJob({ jobName: 'x', pageCss: '', buildContent: () => undefined });
    expect(win.print).toHaveBeenCalledTimes(1);
  });

  it('reports the opening status after the content is built', async () => {
    const order: string[] = [];
    await runPrintJob({
      jobName: 'x',
      pageCss: '',
      buildContent: () => { order.push('build'); },
      onStatus: (message) => order.push(`status:${message}`),
      print: () => { order.push('print'); },
    });
    expect(order[0]).toBe('build');
    expect(order[1]).toMatch(/^status:/);
    expect(order[2]).toBe('print');
  });

  it('cleans up on afterprint and arms a 5 minute fallback', async () => {
    await runPrintJob({ jobName: 'x', pageCss: '', buildContent: () => undefined, print: vi.fn() });
    expect(root()).not.toBeNull();
    expect(win.timers.map((timer) => timer.ms)).toEqual([5 * 60 * 1000]);
    win.listeners.get('afterprint')?.();
    expect(root()).toBeNull();
    expect(style()).toBeNull();
  });

  it('keeps a second job when the first job\'s fallback timer or afterprint listener fires late', async () => {
    await runPrintJob({ jobName: 'first', pageCss: '', buildContent: () => undefined, print: vi.fn() });
    const firstTimer = win.timers[0]!;
    const firstAfterprint = win.listeners.get('afterprint')!;
    await runPrintJob({ jobName: 'second', pageCss: '', buildContent: () => undefined, print: vi.fn() });

    expect(firstTimer.cleared).toBe(true);
    expect(win.listeners.get('afterprint')).not.toBe(firstAfterprint);
    firstTimer.fn();
    firstAfterprint();
    expect(root()?.dataset.jobName).toBe('second');
    expect(style()).not.toBeNull();

    win.listeners.get('afterprint')?.();
    expect(root()).toBeNull();
  });

  it('cleans up by the fallback timer when afterprint never fires', async () => {
    await runPrintJob({ jobName: 'x', pageCss: '', buildContent: () => undefined, print: vi.fn() });
    win.timers[0].fn();
    expect(root()).toBeNull();
    expect(style()).toBeNull();
  });

  it('removes the container and rethrows when building fails', async () => {
    await expect(
      runPrintJob({ jobName: 'x', pageCss: '', buildContent: () => { throw new Error('boom'); }, print: vi.fn() }),
    ).rejects.toThrow('boom');
    expect(root()).toBeNull();
    expect(style()).toBeNull();
  });

  it('removes the container and rethrows when printing fails', async () => {
    await expect(
      runPrintJob({ jobName: 'x', pageCss: '', buildContent: () => undefined, print: () => Promise.reject(new Error('no printer')) }),
    ).rejects.toThrow('no printer');
    expect(root()).toBeNull();
    expect(win.listeners.has('afterprint')).toBe(false);
  });

  it('replaces the container of an earlier job instead of stacking', async () => {
    await runPrintJob({ jobName: 'one', pageCss: '', buildContent: () => undefined, print: vi.fn() });
    await runPrintJob({ jobName: 'two', pageCss: '', buildContent: () => undefined, print: vi.fn() });
    expect(doc.body.children.filter((child) => child.id === PRINT_ROOT_ID)).toHaveLength(1);
    expect(doc.head.children.filter((child) => child.id === PRINT_STYLE_ID)).toHaveLength(1);
    expect(root()?.dataset.jobName).toBe('two');
    removePrintJob();
    expect(root()).toBeNull();
  });
});
