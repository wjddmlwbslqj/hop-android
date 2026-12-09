import { describe, expect, it } from 'vitest';
import { WORD_MARGIN_PRESETS, WORD_QUICK_STYLES } from '../word-ribbon-config';
import {
  MARGIN_PRESET_IDS,
  QUICK_STYLE_IDS,
  buildMarginPageDef,
  buildQuickStylePayload,
  marginPresetCommandId,
  planParagraphSpan,
  quickStyleCommandId,
  type ParagraphLengthReader,
  type SpanPosition,
} from './style-presets-core';

const H1 = WORD_QUICK_STYLES.find((p) => p.id === 'h1')!;
const NORMAL = WORD_QUICK_STYLES.find((p) => p.id === 'normal')!;

/** Body paragraph lengths per paragraph index; cell paragraphs per "parent:path" key. */
function reader(body: number[], cells: Record<string, number[]> = {}): ParagraphLengthReader & { calls: number } {
  const state = {
    calls: 0,
    bodyLength(_s: number, p: number) { state.calls += 1; return body[p] ?? 0; },
    cellLength(_s: number, parent: number, pathJson: string) {
      state.calls += 1;
      const path = JSON.parse(pathJson) as Array<{ controlIndex: number; cellIndex: number; cellParaIndex: number }>;
      const last = path[path.length - 1];
      const key = `${parent}:${path.slice(0, -1).map((e) => `${e.controlIndex}.${e.cellIndex}.${e.cellParaIndex}`).join('/')}${path.length > 1 ? '/' : ''}${last.controlIndex}.${last.cellIndex}`;
      return cells[key]?.[last.cellParaIndex] ?? 0;
    },
  };
  return state;
}

const body = (paragraphIndex: number, charOffset = 0, sectionIndex = 0): SpanPosition =>
  ({ sectionIndex, paragraphIndex, charOffset });

describe('command ids', () => {
  it('derive stable ids from the preset ids and cover every preset of the Word ribbon config', () => {
    expect(QUICK_STYLE_IDS.map(quickStyleCommandId)).toEqual([
      'format:style-normal', 'format:style-h1', 'format:style-h2', 'format:style-h3',
    ]);
    expect(MARGIN_PRESET_IDS.map(marginPresetCommandId)).toEqual([
      'page:margin-normal', 'page:margin-narrow', 'page:margin-wide',
    ]);
    expect(WORD_QUICK_STYLES.map((p) => p.id)).toEqual([...QUICK_STYLE_IDS]);
    expect(WORD_MARGIN_PRESETS.map((p) => p.id)).toEqual([...MARGIN_PRESET_IDS]);
  });
});

describe('buildQuickStylePayload', () => {
  it('uses the font id the document gave the font and carries size, weight, colour', () => {
    expect(buildQuickStylePayload(H1, 7)).toEqual({
      fontSize: 2000, bold: true, italic: false, textColor: '#1B365D', fontId: 7,
    });
  });

  it('resets italic so that Normal really is plain', () => {
    expect(buildQuickStylePayload(NORMAL, 0)).toMatchObject({ bold: false, italic: false, fontSize: 1100 });
  });

  it.each([undefined, null, -1, Number.NaN, Number.POSITIVE_INFINITY, 1.5])(
    'falls back to the family name for the unusable font id %s',
    (fontId) => {
      const payload = buildQuickStylePayload(H1, fontId as number | null | undefined);
      expect(payload).toMatchObject({ fontFamily: '맑은 고딕' });
      expect(payload).not.toHaveProperty('fontId');
    },
  );

  it('never carries both a font id and a family name', () => {
    const withId = buildQuickStylePayload(H1, 3);
    expect(withId).not.toHaveProperty('fontFamily');
  });

  it('returns a fresh object each time (callers may mutate it)', () => {
    expect(buildQuickStylePayload(H1, 1)).not.toBe(buildQuickStylePayload(H1, 1));
  });
});

describe('buildMarginPageDef', () => {
  const def = { width: 59528, height: 84188, landscape: false, marginTop: 5669, marginLeft: 8504, marginHeader: 4252, gutter: 0 };

  it('replaces all four margins and keeps every other field', () => {
    const next = buildMarginPageDef(def, { topBottomHu: 3600, leftRightHu: 10800 });
    expect(next).toEqual({
      ...def, marginTop: 3600, marginBottom: 3600, marginLeft: 10800, marginRight: 10800,
    });
  });

  it('does not mutate its input', () => {
    const copy = { ...def };
    buildMarginPageDef(copy, { topBottomHu: 1, leftRightHu: 2 });
    expect(copy).toEqual(def);
  });

  it('is idempotent', () => {
    const once = buildMarginPageDef(def, { topBottomHu: 7200, leftRightHu: 7200 });
    expect(buildMarginPageDef(once, { topBottomHu: 7200, leftRightHu: 7200 })).toEqual(once);
  });

  it('keeps narrow < normal < wide ordering of the presets (1.27 / 2.54 / 3.81 cm)', () => {
    const [normal, narrow, wide] = ['normal', 'narrow', 'wide'].map(
      (id) => WORD_MARGIN_PRESETS.find((p) => p.id === id)!,
    );
    expect(narrow.topBottomHu).toBeLessThan(normal.topBottomHu);
    expect(narrow.leftRightHu).toBeLessThan(normal.leftRightHu);
    expect(wide.leftRightHu).toBeGreaterThan(normal.leftRightHu);
    // 7200 HWPUNIT = 1 inch.
    expect(normal).toMatchObject({ topBottomHu: 7200, leftRightHu: 7200 });
  });
});

describe('planParagraphSpan in the document body', () => {
  it('covers the whole paragraph the caret is in', () => {
    const r = reader([4, 11, 6]);
    expect(planParagraphSpan(body(1, 3), null, r)).toEqual({
      kind: 'span', start: body(1, 0), end: body(1, 11), empty: false,
    });
  });

  it('reports an empty paragraph so the caller can stage the format instead', () => {
    expect(planParagraphSpan(body(1, 0), null, reader([4, 0, 6]))).toMatchObject({ kind: 'span', empty: true });
  });

  it('extends a selection to the whole first and last paragraph, in either direction', () => {
    const r = reader([4, 11, 6, 9]);
    const forward = planParagraphSpan(body(0, 2), { start: body(0, 2), end: body(2, 1) }, r);
    expect(forward).toEqual({ kind: 'span', start: body(0, 0), end: body(2, 6), empty: false });
    const backward = planParagraphSpan(body(2, 1), { start: body(2, 1), end: body(0, 2) }, r);
    expect(backward).toEqual(forward);
  });

  it('is non-empty when only a middle paragraph has text', () => {
    const plan = planParagraphSpan(body(0), { start: body(0), end: body(2) }, reader([0, 5, 0]));
    expect(plan).toMatchObject({ kind: 'span', empty: false });
  });

  it('is empty only when every covered paragraph is empty', () => {
    const plan = planParagraphSpan(body(0), { start: body(0), end: body(2) }, reader([0, 0, 0]));
    expect(plan).toMatchObject({ kind: 'span', empty: true });
  });

  it('asks for the fallback across sections', () => {
    const plan = planParagraphSpan(body(0), { start: body(0, 0, 0), end: body(0, 0, 1) }, reader([3]));
    expect(plan).toEqual({ kind: 'fallback', reason: 'cross-section' });
  });

  it('asks for the fallback when body and cell positions are mixed', () => {
    const cell: SpanPosition = { ...body(0), parentParaIndex: 0, controlIndex: 0, cellIndex: 0, cellParaIndex: 0 };
    expect(planParagraphSpan(body(0), { start: body(0), end: cell }, reader([3])))
      .toEqual({ kind: 'fallback', reason: 'mixed-containers' });
  });

  it.each([
    ['negative paragraph', body(-1)],
    ['fractional paragraph', body(1.5)],
    ['NaN paragraph', body(Number.NaN)],
    ['huge paragraph', body(2 ** 40)],
    ['infinite paragraph', body(Number.POSITIVE_INFINITY)],
    ['negative section', body(0, 0, -2)],
  ])('refuses hostile position: %s', (_label, pos) => {
    const r = reader([3, 3]);
    const plan = planParagraphSpan(pos, null, r);
    expect(plan.kind).toBe('fallback');
    expect(r.calls).toBe(0);
  });

  it('does no per-paragraph work for an absurdly long selection and never calls it empty', () => {
    const r = reader([]);
    const plan = planParagraphSpan(body(0), { start: body(0), end: body(1_000_000) }, r);
    // Emptiness cannot be proven cheaply, so the span is formatted (empty paragraphs are skipped by the command).
    expect(plan).toMatchObject({ kind: 'span', empty: false });
    expect(r.calls).toBe(1);
  });

  it('still proves a long but scannable run of empty paragraphs empty', () => {
    const r = reader([]);
    const plan = planParagraphSpan(body(0), { start: body(0), end: body(4000) }, r);
    expect(plan).toMatchObject({ kind: 'span', empty: true });
    expect(r.calls).toBe(4001);
  });
});

describe('planParagraphSpan in a table cell or text box', () => {
  const cellPos = (para: number, charOffset = 0, extra: Partial<SpanPosition> = {}): SpanPosition => ({
    sectionIndex: 0, paragraphIndex: 4, charOffset,
    parentParaIndex: 4, controlIndex: 0, cellIndex: 2, cellParaIndex: para, ...extra,
  });

  it('covers the whole paragraph inside the cell (flat position)', () => {
    const r = reader([], { '4:0.2': [5, 9, 3] });
    const plan = planParagraphSpan(cellPos(1, 4), null, r);
    expect(plan).toMatchObject({ kind: 'span', empty: false });
    if (plan.kind !== 'span') return;
    expect(plan.start).toMatchObject({ cellParaIndex: 1, charOffset: 0, parentParaIndex: 4 });
    expect(plan.end).toMatchObject({ cellParaIndex: 1, charOffset: 9 });
    expect(plan.start).not.toHaveProperty('cellPath');
  });

  it('extends a selection across the paragraphs of ONE cell', () => {
    const r = reader([], { '4:0.2': [5, 9, 3] });
    const plan = planParagraphSpan(cellPos(0, 2), { start: cellPos(0, 2), end: cellPos(2, 1) }, r);
    expect(plan).toMatchObject({ kind: 'span', empty: false });
    if (plan.kind !== 'span') return;
    expect(plan.start).toMatchObject({ cellParaIndex: 0, charOffset: 0 });
    expect(plan.end).toMatchObject({ cellParaIndex: 2, charOffset: 3 });
  });

  it('keeps the nested cell path and moves only its innermost paragraph', () => {
    const nested = (para: number, charOffset = 0): SpanPosition => ({
      sectionIndex: 0, paragraphIndex: 4, charOffset, parentParaIndex: 4,
      cellPath: [
        { controlIndex: 0, cellIndex: 1, cellParaIndex: 2 },
        { controlIndex: 3, cellIndex: 0, cellParaIndex: para },
      ],
    });
    const r = reader([], { '4:0.1.2/3.0': [7, 4] });
    const plan = planParagraphSpan(nested(1, 2), null, r);
    expect(plan).toMatchObject({ kind: 'span', empty: false });
    if (plan.kind !== 'span') return;
    expect(plan.start.cellPath).toEqual([
      { controlIndex: 0, cellIndex: 1, cellParaIndex: 2 },
      { controlIndex: 3, cellIndex: 0, cellParaIndex: 1 },
    ]);
    expect(plan.end.charOffset).toBe(4);
  });

  it('does not alias the caller position objects', () => {
    const pos = cellPos(1, 4);
    const plan = planParagraphSpan(pos, null, reader([], { '4:0.2': [1, 2] }));
    if (plan.kind !== 'span') throw new Error('expected a span');
    plan.start.charOffset = 99;
    expect(pos.charOffset).toBe(4);
  });

  it('asks for the fallback when the selection crosses cells', () => {
    const plan = planParagraphSpan(cellPos(0), { start: cellPos(0), end: cellPos(0, 0, { cellIndex: 3 }) }, reader([]));
    expect(plan).toEqual({ kind: 'fallback', reason: 'cross-cell' });
  });

  it('asks for the fallback when the selection crosses tables', () => {
    const other = cellPos(0, 0, { parentParaIndex: 9 });
    expect(planParagraphSpan(cellPos(0), { start: cellPos(0), end: other }, reader([])))
      .toEqual({ kind: 'fallback', reason: 'cross-cell' });
  });

  it('refuses a malformed cell address instead of guessing', () => {
    const broken = cellPos(0, 0, { cellIndex: undefined });
    expect(planParagraphSpan(broken, null, reader([])).kind).toBe('fallback');
    const negative = cellPos(-3);
    expect(planParagraphSpan(negative, null, reader([])).kind).toBe('fallback');
  });
});
