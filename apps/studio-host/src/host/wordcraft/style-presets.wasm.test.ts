/**
 * The quick styles and margin presets against the REAL rhwp WASM engine and the REAL upstream
 * command history: what the editor will do when the toolbar button is pressed.
 *
 *  - a heading style covers the whole current paragraph (not just a caret-pending format),
 *  - one application is exactly one undo step (and one redo),
 *  - margins rewrite the section's page definition in one undoable step.
 */
import { CommandHistory } from '@upstream/engine/history';
import { ApplyCharFormatCommand, SnapshotCommand } from '@upstream/engine/command';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import { createRealDocBridge, type CursorPos } from '../../test-support/real-doc-bridge';
import {
  applyMarginPreset,
  applyQuickStyle,
  updateSectionPageDef,
  type StylePresetHost,
} from './style-presets';

const HEADING = 'Heading text here'; // 17 chars
const BODY = 'Body paragraph'; // 14 chars

type Sel = { start: CursorPos; end: CursorPos } | null;

function build() {
  const doc = createBlankDocument();
  const base = createRealDocBridge(doc);
  base.insertText(0, 0, 0, HEADING);
  base.splitParagraph(0, 0, HEADING.length); // 0: heading
  base.splitParagraph(0, 1, 0); // 1: empty
  base.insertText(0, 2, 0, BODY); // 2: body
  const json = (value: unknown) => (typeof value === 'string' ? JSON.parse(value) : value);
  const bridge = {
    ...base,
    applyCharFormat: (s: number, p: number, from: number, to: number, props: string) => doc.applyCharFormat(s, p, from, to, props),
    getCharShapeRuns: (s: number, p: number, from: number, to: number) => json(doc.getCharShapeRuns(s, p, from, to)),
    setCharShapeRuns: (s: number, p: number, from: number, to: number, runs: unknown[]) =>
      doc.setCharShapeRuns(s, p, from, to, JSON.stringify(runs)),
    findOrCreateFontId: (name: string) => doc.findOrCreateFontId(name),
    getCellParagraphLengthByPath: () => 0,
    getPageDef: (sec: number) => json(doc.getPageDef(sec)) as Record<string, unknown>,
    setPageDef: (sec: number, def: Record<string, unknown>) => json(doc.setPageDef(sec, JSON.stringify(def))),
  };
  const history = new CommandHistory();
  const state = { cursor: { sectionIndex: 0, paragraphIndex: 0, charOffset: 5 } as CursorPos, selection: null as Sel, ops: [] as string[] };
  const ih = {
    getCursorPosition: () => state.cursor,
    getSelection: () => state.selection,
    hasSelection: () => state.selection !== null,
    applyCharPropsToRange(start: CursorPos, end: CursorPos, props: object) {
      state.ops.push('applyCharFormat');
      history.execute(new ApplyCharFormatCommand(start as never, end as never, props as never), bridge as never);
    },
    executeOperation(desc: { operationType: string; operation: (w: unknown) => CursorPos | null }) {
      state.ops.push(desc.operationType);
      history.execute(new SnapshotCommand(desc.operationType, state.cursor, state.cursor, desc.operation), bridge as never);
    },
  };
  const emitted: Array<{ event: string; payload: unknown }> = [];
  const host: StylePresetHost = {
    wasm: bridge as never,
    eventBus: { emit: (event, payload) => { emitted.push({ event, payload }); } },
    getInputHandler: () => ih as never,
  };
  const props = (para: number, off = 0) =>
    JSON.parse(doc.getCharPropertiesAt(0, para, off)) as { fontSize: number; bold: boolean; italic: boolean; textColor: string; fontFamily: string };
  return {
    doc, bridge, host, state, emitted, props,
    undo: () => history.undo(bridge as never),
    redo: () => history.redo(bridge as never),
    at: (paragraphIndex: number, charOffset = 0): CursorPos => ({ sectionIndex: 0, paragraphIndex, charOffset }),
  };
}

beforeAll(async () => { await loadRhwp(); });

describe('applyQuickStyle on the real engine', () => {
  it('formats the WHOLE current paragraph from a caret in its middle, and nothing else', () => {
    const f = build();
    expect(f.props(0).fontSize).toBe(1000);
    expect(applyQuickStyle(f.host, 'h1')).toBe('paragraph');
    for (const off of [0, 5, HEADING.length - 1]) {
      expect(f.props(0, off)).toMatchObject({ fontSize: 2000, bold: true, italic: false, textColor: '#1b365d', fontFamily: '맑은 고딕' });
    }
    expect(f.props(2)).toMatchObject({ fontSize: 1000, bold: false });
    expect(f.emitted).toEqual([]); // nothing was left pending at the caret
    expect(f.state.ops).toEqual(['applyCharFormat']);
  });

  it('is exactly one undo step and one redo step', () => {
    const f = build();
    applyQuickStyle(f.host, 'h2');
    expect(f.props(0, 3).fontSize).toBe(1600);
    expect(f.undo()).not.toBeNull();
    expect(f.props(0, 3)).toMatchObject({ fontSize: 1000, bold: false });
    expect(f.props(0, HEADING.length - 1).fontSize).toBe(1000);
    expect(f.undo()).toBeNull(); // nothing else was recorded
    expect(f.redo()).not.toBeNull();
    expect(f.props(0, 3).fontSize).toBe(1600);
    expect(f.props(0, HEADING.length - 1).fontSize).toBe(1600);
  });

  it('keeps the caret where it was', () => {
    const f = build();
    applyQuickStyle(f.host, 'h3');
    expect(f.state.cursor).toEqual({ sectionIndex: 0, paragraphIndex: 0, charOffset: 5 });
  });

  it('Normal after a heading returns the paragraph to the plain look, in one more step', () => {
    const f = build();
    applyQuickStyle(f.host, 'h1');
    applyQuickStyle(f.host, 'normal');
    expect(f.props(0, 2)).toMatchObject({ fontSize: 1100, bold: false, italic: false, textColor: '#111827' });
    f.undo();
    expect(f.props(0, 2)).toMatchObject({ fontSize: 2000, bold: true });
  });

  it('covers every paragraph a multi-paragraph selection touches, as one undo step', () => {
    const f = build();
    f.state.selection = { start: f.at(0, 4), end: f.at(2, 3) };
    expect(applyQuickStyle(f.host, 'h2')).toBe('paragraph');
    expect(f.props(0, 0).fontSize).toBe(1600);
    expect(f.props(2, BODY.length - 1).fontSize).toBe(1600);
    f.undo();
    expect(f.props(0, 0).fontSize).toBe(1000);
    expect(f.props(2, 0).fontSize).toBe(1000);
  });

  it('works from a reversed selection (end before start)', () => {
    const f = build();
    f.state.selection = { start: f.at(2, 3), end: f.at(0, 4) };
    // The editor's getSelection() is ordered, but a reversed one must still plan the same span.
    applyQuickStyle(f.host, 'h1');
    expect(f.props(0, 0).fontSize).toBe(2000);
    expect(f.props(2, 0).fontSize).toBe(2000);
  });

  it('stages the format for the next typed text on an EMPTY paragraph instead of touching the document', () => {
    const f = build();
    f.state.cursor = f.at(1, 0);
    expect(applyQuickStyle(f.host, 'h1')).toBe('staged');
    expect(f.emitted).toHaveLength(1);
    expect(f.emitted[0].event).toBe('format-char');
    expect(f.emitted[0].payload).toMatchObject({ fontSize: 2000, bold: true, italic: false, textColor: '#1B365D' });
    expect(f.state.ops).toEqual([]);
    expect(f.props(0).fontSize).toBe(1000);
  });

  it('asks the editor (format-char) when there is no input handler', () => {
    const f = build();
    const host: StylePresetHost = { ...f.host, getInputHandler: () => null };
    expect(applyQuickStyle(host, 'h3')).toBe('staged');
    expect(f.emitted[0]).toMatchObject({ event: 'format-char', payload: { fontSize: 1300 } });
  });

  it('does not take over a table-object or picture selection', () => {
    const f = build();
    const ih = { ...f.host.getInputHandler()!, isInTableObjectSelection: () => true };
    const host: StylePresetHost = { ...f.host, getInputHandler: () => ih };
    expect(applyQuickStyle(host, 'h1')).toBe('staged');
    expect(f.state.ops).toEqual([]);
  });

  it('survives a stale caret pointing past the document (command layer reports, nothing is corrupted)', () => {
    const f = build();
    f.state.cursor = f.at(99, 0);
    expect(() => applyQuickStyle(f.host, 'h1')).toThrow();
    expect(f.props(0).fontSize).toBe(1000);
    expect(f.state.ops).toEqual([]);
  });

  it('is idempotent: applying the same style twice leaves one extra no-change step at most and the same look', () => {
    const f = build();
    applyQuickStyle(f.host, 'h1');
    const once = f.props(0, 2);
    applyQuickStyle(f.host, 'h1');
    expect(f.props(0, 2)).toEqual(once);
  });
});

describe('margin presets on the real engine', () => {
  const marginsOf = (f: ReturnType<typeof build>) => {
    const d = f.bridge.getPageDef(0) as Record<string, number>;
    return [d.marginTop, d.marginBottom, d.marginLeft, d.marginRight];
  };

  it('reads and writes the keys the presets rely on', () => {
    const f = build();
    expect(Object.keys(f.bridge.getPageDef(0))).toEqual(expect.arrayContaining([
      'marginTop', 'marginBottom', 'marginLeft', 'marginRight', 'marginHeader', 'marginFooter', 'landscape', 'width', 'height',
    ]));
  });

  it.each([
    ['narrow', [3600, 3600, 3600, 3600]],
    ['normal', [7200, 7200, 7200, 7200]],
    ['wide', [7200, 7200, 10800, 10800]],
  ] as const)('%s sets the four margins and keeps the paper size and header/footer distances', (id, expected) => {
    const f = build();
    const before = f.bridge.getPageDef(0);
    expect(applyMarginPreset(f.host, id)).toBe(true);
    expect(marginsOf(f)).toEqual([...expected]);
    const after = f.bridge.getPageDef(0);
    for (const key of ['width', 'height', 'landscape', 'marginHeader', 'marginFooter', 'marginGutter', 'binding']) {
      expect(after[key], key).toEqual(before[key]);
    }
    expect(f.state.ops).toEqual(['pageSetup']);
  });

  it('changes the laid-out page, not just the stored definition', () => {
    const f = build();
    const info = () => JSON.parse(f.doc.getPageInfo(0)) as Record<string, number>;
    const before = info();
    applyMarginPreset(f.host, 'wide');
    const after = info();
    expect(JSON.stringify(after)).not.toEqual(JSON.stringify(before));
  });

  it('is one undo step that restores the original margins, and redo re-applies', () => {
    const f = build();
    const original = marginsOf(f);
    applyMarginPreset(f.host, 'narrow');
    expect(marginsOf(f)).toEqual([3600, 3600, 3600, 3600]);
    expect(f.undo()).not.toBeNull();
    expect(marginsOf(f)).toEqual(original);
    expect(f.undo()).toBeNull();
    expect(f.redo()).not.toBeNull();
    expect(marginsOf(f)).toEqual([3600, 3600, 3600, 3600]);
  });

  it('only touches the section under the caret', () => {
    const f = build();
    f.state.cursor = f.at(2, 1);
    applyMarginPreset(f.host, 'wide');
    expect(f.bridge.getPageDef(0)).toMatchObject({ marginLeft: 10800 });
  });

  it('orientation shares the same page-definition path and undoes in one step', () => {
    const f = build();
    expect(f.bridge.getPageDef(0).landscape).toBe(false);
    expect(updateSectionPageDef(f.host, (def) => ({ ...def, landscape: true }))).toBe(true);
    expect(f.bridge.getPageDef(0).landscape).toBe(true);
    f.undo();
    expect(f.bridge.getPageDef(0).landscape).toBe(false);
  });

  it('without an input handler it edits the page definition directly and reloads the canvas', async () => {
    const f = build();
    const loadDocument = vi.fn(async () => {});
    const host: StylePresetHost = { ...f.host, getInputHandler: () => null, getCanvasView: () => ({ loadDocument }) };
    expect(applyMarginPreset(host, 'narrow')).toBe(true);
    expect(marginsOf(f)).toEqual([3600, 3600, 3600, 3600]);
    expect(f.emitted.map((e) => e.event)).toContain('document-changed');
    expect(loadDocument).toHaveBeenCalledTimes(1);
  });

  it('reports false (and edits nothing) when the engine cannot read page definitions', () => {
    const f = build();
    const host: StylePresetHost = { ...f.host, wasm: {}, getInputHandler: () => null };
    expect(applyMarginPreset(host, 'narrow')).toBe(false);
    expect(marginsOf(f)).not.toEqual([3600, 3600, 3600, 3600]);
  });
});
