import { describe, expect, it, vi } from 'vitest';
import type { SessionEngine } from '../../presentation/model/speech-session';
import type { SheetSpeechScope, SheetSpeechUnitInfo } from './sheet-speech-source';
import {
  createSheetSpeechSession,
  sameSpeechUnits,
  type SheetSpeechSession,
  type SheetSpeechState,
  type SheetSpeechTarget,
} from './sheet-speech-session';

interface Spoken {
  text: string;
  rate: number;
  end(): void;
  fail(): void;
}

/** A fake engine that records every utterance and lets the test decide when it ends. */
function fakeEngine(available = true) {
  const spoken: Spoken[] = [];
  const engine = {
    available,
    speak: vi.fn((text: string, options: { rate: number }, handlers: { onEnd(): void; onError(): void }) => {
      spoken.push({ text, rate: options.rate, end: handlers.onEnd, fail: handlers.onError });
    }),
    cancel: vi.fn(),
  };
  return { engine: engine as SessionEngine & typeof engine, spoken };
}

const unit = (row: number, text: string, extra: Partial<SheetSpeechUnitInfo> = {}): SheetSpeechUnitInfo => ({
  text, sheetIndex: 0, row, col: 0, endCol: 2, isHeader: false, ...extra,
});

const ROWS: SheetSpeechUnitInfo[] = [
  unit(0, 'Header Name Qty', { isHeader: true }),
  unit(1, 'Apple 3'),
  unit(2, 'Pear 7'),
];

function setup(opts: { units?: SheetSpeechUnitInfo[]; available?: boolean; keep?: boolean; scopeUnits?: Partial<Record<SheetSpeechScope, SheetSpeechUnitInfo[]>> } = {}) {
  const { engine, spoken } = fakeEngine(opts.available ?? true);
  const states: SheetSpeechState[] = [];
  const highlights: Array<SheetSpeechTarget | null> = [];
  const collect = vi.fn((scope: SheetSpeechScope) => opts.scopeUnits?.[scope] ?? opts.units ?? ROWS);
  const session: SheetSpeechSession = createSheetSpeechSession({
    engine,
    collect,
    onState: (s) => states.push(s),
    onHighlight: (t) => highlights.push(t),
    initial: { keepOnSelect: opts.keep ?? false },
  });
  return { session, engine, spoken, states, highlights, collect };
}

describe('sheet speech session: reading in order', () => {
  it('speaks every unit in order, one at a time, highlighting each row', () => {
    const { session, spoken, highlights } = setup();
    expect(session.start()).toBe(true);
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty']);
    expect(session.getState()).toMatchObject({ visible: true, phase: 'playing', index: 0, count: 3, text: 'Header Name Qty' });
    expect(highlights.at(-1)).toMatchObject({ row: 0, col: 0, endCol: 2, isHeader: true });

    spoken[0].end();
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty', 'Apple 3']);
    expect(highlights.at(-1)).toMatchObject({ row: 1, isHeader: false });
    spoken[1].end();
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty', 'Apple 3', 'Pear 7']);
    expect(session.getState().index).toBe(2);

    spoken[2].end();
    expect(session.getState()).toMatchObject({ visible: true, phase: 'idle', notice: 'done', index: 0 });
    expect(highlights.at(-1)).toBeNull();
    expect(spoken).toHaveLength(3);
  });

  it('uses the rate it was given and clamps hostile values', () => {
    const { session, spoken } = setup();
    session.setRate(1.5);
    session.start();
    expect(spoken[0].rate).toBe(1.5);
    session.setRate(Number.NaN);
    expect(session.getState().rate).toBe(1);
    session.setRate(99);
    expect(session.getState().rate).toBeLessThanOrEqual(3);
  });

  it('a rate change while playing re-reads the current unit at the new speed', () => {
    const { session, spoken, engine } = setup();
    session.start();
    session.setRate(2);
    expect(engine.cancel).toHaveBeenCalled();
    expect(spoken.map((s) => [s.text, s.rate])).toEqual([['Header Name Qty', 1], ['Header Name Qty', 2]]);
  });

  it('ignores the late onend of a cancelled utterance (no double advance)', () => {
    const { session, spoken } = setup();
    session.start();
    const stale = spoken[0];
    session.next();
    stale.end();
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty', 'Apple 3']);
    expect(session.getState().index).toBe(1);
  });

  it('skips empty and whitespace-only units', () => {
    const { session, spoken } = setup({ units: [unit(0, '  '), unit(1, 'Real'), unit(2, '')] });
    session.start();
    expect(spoken.map((s) => s.text)).toEqual(['Real']);
    expect(session.getState().count).toBe(1);
  });
});

describe('sheet speech session: transport', () => {
  it('pause stops the engine, resume re-reads the same unit', () => {
    const { session, spoken, engine } = setup();
    session.start();
    spoken[0].end();
    session.togglePause();
    expect(session.getState().phase).toBe('paused');
    expect(engine.cancel).toHaveBeenCalled();
    session.togglePause();
    expect(session.getState().phase).toBe('playing');
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty', 'Apple 3', 'Apple 3']);
  });

  it('next / prev move one unit, and report the ends', () => {
    const { session, spoken } = setup();
    session.start();
    expect(session.prev()).toBe(false);
    expect(session.next()).toBe(true);
    expect(session.next()).toBe(true);
    expect(session.next()).toBe(false);
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty', 'Apple 3', 'Pear 7']);
    expect(session.prev()).toBe(true);
    expect(spoken.at(-1)?.text).toBe('Apple 3');
  });

  it('next while paused only moves the highlight (stays silent)', () => {
    const { session, spoken, highlights } = setup();
    session.start();
    session.togglePause();
    session.next();
    expect(spoken).toHaveLength(1);
    expect(session.getState()).toMatchObject({ phase: 'paused', index: 1, text: 'Apple 3' });
    expect(highlights.at(-1)).toMatchObject({ row: 1 });
  });

  it('stop hides the bar and clears the highlight; next / prev do nothing afterwards', () => {
    const { session, highlights, engine } = setup();
    session.start();
    session.stop();
    expect(session.getState()).toMatchObject({ visible: false, phase: 'idle', count: 0 });
    expect(highlights.at(-1)).toBeNull();
    expect(engine.cancel).toHaveBeenCalled();
    expect(session.next()).toBe(false);
    expect(session.prev()).toBe(false);
  });

  it('toggle on an idle bar (after "done") starts again from the top', () => {
    const { session, spoken } = setup({ units: [unit(0, 'Only')] });
    session.start();
    spoken[0].end();
    expect(session.getState().notice).toBe('done');
    session.togglePause();
    expect(spoken.map((s) => s.text)).toEqual(['Only', 'Only']);
  });
});

describe('sheet speech session: nothing to say', () => {
  it('unsupported engine: a notice, no speech, start returns false', () => {
    const { session, spoken, collect } = setup({ available: false });
    expect(session.start()).toBe(false);
    expect(session.getState()).toMatchObject({ visible: true, phase: 'idle', notice: 'unsupported', count: 0 });
    expect(spoken).toHaveLength(0);
    expect(collect).not.toHaveBeenCalled();
  });

  it('empty selection: an "empty" notice, nothing spoken', () => {
    const { session, spoken, highlights } = setup({ units: [] });
    expect(session.start()).toBe(false);
    expect(session.getState()).toMatchObject({ visible: true, notice: 'empty', phase: 'idle' });
    expect(spoken).toHaveLength(0);
    expect(highlights.at(-1)).toBeNull();
  });

  it('a collector that throws is an empty reading, never a crash', () => {
    const { engine } = fakeEngine();
    const session = createSheetSpeechSession({
      engine, collect: () => { throw new Error('boom'); }, onState: () => undefined, onHighlight: () => undefined,
    });
    expect(session.start()).toBe(false);
    expect(session.getState().notice).toBe('empty');
  });

  it('an engine error ends the reading with a "failed" notice', () => {
    const { session, spoken } = setup();
    session.start();
    spoken[0].fail();
    expect(session.getState()).toMatchObject({ phase: 'idle', notice: 'failed' });
  });

  it('an engine that throws on speak is a "failed" notice, not an exception', () => {
    const { engine } = fakeEngine();
    engine.speak.mockImplementation(() => { throw new Error('tts down'); });
    const session = createSheetSpeechSession({ engine, collect: () => ROWS, onState: () => undefined, onHighlight: () => undefined });
    expect(() => session.start()).not.toThrow();
    expect(session.getState().notice).toBe('failed');
  });
});

describe('sheet speech session: scope', () => {
  const scopeUnits = { selection: [unit(1, 'Apple 3')], sheet: ROWS };

  it('reads the scope it is started with, remembers it', () => {
    const { session, spoken, collect } = setup({ scopeUnits });
    session.start('sheet');
    expect(collect).toHaveBeenCalledWith('sheet');
    expect(session.getState().scope).toBe('sheet');
    expect(spoken.map((s) => s.text)).toEqual(['Header Name Qty']);
  });

  it('changing the scope while the bar is up restarts from the first unit of the new scope', () => {
    const { session, spoken } = setup({ scopeUnits });
    session.start('selection');
    session.setScope('sheet');
    expect(session.getState()).toMatchObject({ scope: 'sheet', count: 3, index: 0, phase: 'playing' });
    expect(spoken.map((s) => s.text)).toEqual(['Apple 3', 'Header Name Qty']);
  });

  it('changing the scope while paused parks on the first unit without speaking', () => {
    const { session, spoken } = setup({ scopeUnits });
    session.start('selection');
    session.togglePause();
    session.setScope('sheet');
    expect(session.getState()).toMatchObject({ scope: 'sheet', phase: 'paused', text: 'Header Name Qty' });
    expect(spoken).toHaveLength(1);
  });

  it('changing the scope with the bar closed only remembers it', () => {
    const { session, spoken, collect } = setup({ scopeUnits });
    session.setScope('sheet');
    expect(session.getState()).toMatchObject({ scope: 'sheet', visible: false });
    expect(spoken).toHaveLength(0);
    expect(collect).not.toHaveBeenCalled();
  });
});

describe('sheet speech session: what the sheet does while reading', () => {
  it('a selection change stops the reading by default', () => {
    const { session, spoken, highlights } = setup();
    session.start();
    session.onSelectionChanged();
    expect(session.getState()).toMatchObject({ visible: false, phase: 'idle' });
    expect(highlights.at(-1)).toBeNull();
    spoken[0].end();
    expect(spoken).toHaveLength(1);
  });

  it('a selection change keeps a fixed range going when "keep reading" is on', () => {
    const { session, spoken } = setup({ keep: true });
    session.start();
    session.onSelectionChanged();
    expect(session.getState().phase).toBe('playing');
    spoken[0].end();
    expect(spoken).toHaveLength(2);
    session.setKeepOnSelect(false);
    session.onSelectionChanged();
    expect(session.getState().visible).toBe(false);
  });

  it('a selection change leaves a bar that only shows a notice alone', () => {
    const { session } = setup({ units: [] });
    session.start();
    session.onSelectionChanged();
    expect(session.getState()).toMatchObject({ visible: true, notice: 'empty' });
  });

  it('changed content stops the reading; unchanged content does not, with or without "keep reading"', () => {
    for (const keep of [false, true]) {
      const { session } = setup({ keep });
      session.start();
      session.onContentChanged(true);
      expect(session.getState().phase).toBe('playing');
      session.onContentChanged(false);
      expect(session.getState().visible).toBe(false);
    }
  });

  it('a replaced workbook stops everything, "keep reading" included, even a paused or finished bar', () => {
    const paused = setup({ keep: true });
    paused.session.start();
    paused.session.togglePause();
    paused.session.onWorkbookReplaced();
    expect(paused.session.getState().visible).toBe(false);

    const done = setup({ units: [unit(0, 'x')] });
    done.session.start();
    done.spoken[0].end();
    expect(done.session.getState().notice).toBe('done');
    done.session.onWorkbookReplaced();
    expect(done.session.getState().visible).toBe(false);
  });

  it('destroy is final: no more speech, no more state', () => {
    const { session, spoken, states } = setup();
    session.start();
    const before = states.length;
    session.destroy();
    spoken[0].end();
    expect(spoken).toHaveLength(1);
    expect(session.start()).toBe(false);
    expect(states.length).toBe(before);
  });
});

describe('sameSpeechUnits', () => {
  it('equal sentences about the same cells are the same reading', () => {
    expect(sameSpeechUnits(ROWS, ROWS.map((u) => ({ ...u })))).toBe(true);
    expect(sameSpeechUnits([], [])).toBe(true);
  });
  it('a changed word, a moved row, a different sheet or length is a different reading', () => {
    expect(sameSpeechUnits(ROWS, [ROWS[0], unit(1, 'Apple 4'), ROWS[2]])).toBe(false);
    expect(sameSpeechUnits(ROWS, [ROWS[0], unit(2, 'Apple 3'), ROWS[2]])).toBe(false);
    expect(sameSpeechUnits(ROWS, [ROWS[0], unit(1, 'Apple 3', { sheetIndex: 1 }), ROWS[2]])).toBe(false);
    expect(sameSpeechUnits(ROWS, [ROWS[0], ROWS[1], unit(2, 'Pear 7', { endCol: 5 })])).toBe(false);
    expect(sameSpeechUnits(ROWS, ROWS.slice(0, 2))).toBe(false);
  });
});
