import { afterEach, describe, expect, it, vi } from 'vitest';
import { workspaceTransferHub } from '../workspace-transfer';
import { getAppBridges, mountAppBridges, resetAppBridgesForTests } from './mount-bridges';

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...new Array(40).fill(1)]);

describe('mountAppBridges', () => {
  afterEach(() => resetAppBridgesForTests());

  it('is not mounted until main.ts mounts it', () => {
    expect(getAppBridges()).toBeNull();
  });

  it('never touches the host getters at mount time (they are lazy)', () => {
    const getWasm = vi.fn(() => null);
    const getInputHandler = vi.fn(() => null);
    const bridges = mountAppBridges({ getWasm, getInputHandler });
    expect(getWasm).not.toHaveBeenCalled();
    expect(getInputHandler).not.toHaveBeenCalled();
    expect(getAppBridges()).toBe(bridges);
    expect(bridges.transfer).toBe(workspaceTransferHub);
    expect(bridges.appMode.get()).toBe('document');
  });

  it('degrades to explicit failures before a document is open', () => {
    const bridges = mountAppBridges({ getWasm: () => null, getInputHandler: () => null });
    expect(bridges.docGraphics.insertPng({ png: PNG, widthPx: 10, heightPx: 10 })).toEqual({ ok: false, reason: 'no-document' });
    expect(bridges.docGraphics.readSelectedPictureSpec()).toBeNull();
    const spec = { v: 1, kind: 'chart', canvas: { w: 1, h: 1, ratio: '1:1' }, createdBy: 'hop', elements: [] } as const;
    expect(bridges.docGraphics.replacePicture({ sec: 0, ppi: 0, ci: 0 }, PNG, { ...spec, elements: [] })).toMatchObject({ ok: false });
  });

  it('reads the editor and the document format at call time, not at mount time', () => {
    let editor: unknown = null;
    let format: string | null = 'hwp';
    const executeOperation = vi.fn();
    const wasm = {
      pageCount: 1,
      getSectionCount: () => 1,
      getParagraphCount: () => 1,
      getParagraphLength: () => 0,
      getPageDef: () => ({}),
    };
    const bridges = mountAppBridges({ getWasm: () => wasm, getInputHandler: () => editor, getDocumentFormat: () => format });

    expect(bridges.docGraphics.insertPng({ png: PNG, widthPx: 10, heightPx: 10 })).toEqual({ ok: false, reason: 'no-input-handler' });

    editor = { getPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }), executeOperation };
    format = 'docx';
    const result = bridges.docGraphics.insertPng({ png: PNG, widthPx: 10, heightPx: 10 });
    expect(executeOperation).toHaveBeenCalledTimes(1);
    expect(result).toMatchObject({ ok: false, reason: 'not-editable' }); // the fake editor ran nothing
  });

  it('mounts the slide receivers only when the slide host getters are given, and drops them on reset', () => {
    const hub = workspaceTransferHub;
    mountAppBridges({ getWasm: () => null, getInputHandler: () => null });
    expect(hub.hasReceiver('slide.table')).toBe(false);
    resetAppBridgesForTests();

    const getSlideHost = vi.fn(() => null);
    mountAppBridges({ getWasm: () => null, getInputHandler: () => null, getSlideHost, showSlides: vi.fn() });
    expect(getSlideHost).not.toHaveBeenCalled(); // lazy
    for (const kind of ['slide.table', 'slide.chart', 'deck.open'] as const) expect(hub.hasReceiver(kind)).toBe(true);
    resetAppBridgesForTests();
    for (const kind of ['slide.table', 'slide.chart', 'deck.open'] as const) expect(hub.hasReceiver(kind)).toBe(false);
  });

  it('does not stack receivers when the bridges are mounted again', () => {
    const deps = { getWasm: () => null, getInputHandler: () => null, getSlideHost: () => null, showSlides: vi.fn() };
    mountAppBridges(deps);
    mountAppBridges(deps);
    resetAppBridgesForTests();
    expect(workspaceTransferHub.hasReceiver('slide.table')).toBe(false);
  });

  it('tracks the workspaces the user has visited (the sheet boots with a sample workbook)', () => {
    const bridges = mountAppBridges({ getWasm: () => null, getInputHandler: () => null });
    expect(bridges.visits.has('document')).toBe(true);
    expect(bridges.visits.has('spreadsheet')).toBe(false);
  });
});
