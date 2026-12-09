import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { NativeSpeechLike, SpeechEnvironment, SpeechSynthLike, SpeechUtteranceLike, SpeechVoiceLike } from '../../host/bridges/speech-engine';
import type { SheetSpeechScope, SheetSpeechSelection, SheetSpeechUnitInfo } from '../speech/sheet-speech-source';
import type { SheetSpeechTarget } from '../speech/sheet-speech-session';
import { SHEET_SPEECH_PREFS_KEY } from '../speech/sheet-speech-prefs';
import { createSheetReader, type SheetReader } from './sheet-speech-reader';

class FakeUtterance implements SpeechUtteranceLike {
  lang = '';
  rate = 1;
  voice: SpeechVoiceLike | null = null;
  onstart: SpeechUtteranceLike['onstart'] = null;
  onend: SpeechUtteranceLike['onend'] = null;
  onerror: SpeechUtteranceLike['onerror'] = null;
  constructor(public text: string) {}
}

class FakeSynth implements SpeechSynthLike {
  spoken: FakeUtterance[] = [];
  speaking = false;
  cancels = 0;
  speak(u: SpeechUtteranceLike): void { this.spoken.push(u as FakeUtterance); this.speaking = true; }
  cancel(): void { this.cancels += 1; this.speaking = false; }
  getVoices(): SpeechVoiceLike[] { return []; }
  /** the current utterance starts and finishes */
  finish(): void {
    const u = this.spoken[this.spoken.length - 1];
    u.onstart?.({});
    this.speaking = false;
    u.onend?.({});
  }
  texts(): string[] { return this.spoken.map((u) => u.text); }
}

class FakeNative implements NativeSpeechLike {
  spoken: string[] = [];
  done: Array<() => void> = [];
  speak(text: string): boolean { this.spoken.push(text); return true; }
  stop(): void {}
  onDone(handler: () => void): () => void { this.done.push(handler); return () => { this.done = this.done.filter((h) => h !== handler); }; }
  fireDone(): void { this.done.slice().forEach((h) => h()); }
}

const timers = { set: (fn: () => void, ms: number) => setTimeout(fn, ms), clear: (h: unknown) => clearTimeout(h as ReturnType<typeof setTimeout>) };

const selectionOf = (sheetIndex: number, startRow: number, endRow = startRow): SheetSpeechSelection => ({
  sheetIndex,
  range: { startRow, startCol: 0, endRow, endCol: 2 },
});

const unit = (row: number, text: string, sheetIndex = 0, isHeader = false): SheetSpeechUnitInfo => ({
  text, sheetIndex, row, col: 0, endCol: 2, isHeader,
});

interface Rig {
  reader: SheetReader;
  synth: FakeSynth;
  native: FakeNative | null;
  reveals: Array<SheetSpeechTarget | null>;
  collect: ReturnType<typeof vi.fn>;
  setSelection(selection: SheetSpeechSelection): void;
  setUnits(units: SheetSpeechUnitInfo[]): void;
  store: Map<string, string>;
}

function rig(options: { native?: boolean; engine?: boolean; stored?: unknown; units?: SheetSpeechUnitInfo[]; selection?: SheetSpeechSelection } = {}): Rig {
  const synth = new FakeSynth();
  const native = options.native ? new FakeNative() : null;
  const store = new Map<string, string>();
  if (options.stored !== undefined) store.set(SHEET_SPEECH_PREFS_KEY, JSON.stringify(options.stored));
  let units = options.units ?? [unit(0, 'Name: Kim'), unit(1, 'Name: Lee'), unit(2, 'Name: Park')];
  let selection = options.selection ?? selectionOf(0, 0, 2);
  const reveals: Array<SheetSpeechTarget | null> = [];
  const collect = vi.fn((_scope: SheetSpeechScope, _selection: SheetSpeechSelection) => units);
  const reader = createSheetReader({
    collect,
    currentSelection: () => selection,
    reveal: (target) => reveals.push(target),
    storage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => void store.set(k, v) },
    environment: (): SpeechEnvironment => ({
      synth: options.engine === false ? null : synth,
      createUtterance: options.engine === false ? null : (text) => new FakeUtterance(text),
      native,
      timers,
    }),
    locale: () => 'ko',
  });
  return { reader, synth, native, reveals, collect, setSelection: (s) => { selection = s; }, setUnits: (u) => { units = u; }, store };
}

beforeEach(() => { vi.useFakeTimers(); });
afterEach(() => { vi.useRealTimers(); });

describe('sheet reader: reading order and highlight', () => {
  it('reads the selected rows in order, moving the highlight with each sentence, and ends with no highlight', () => {
    const r = rig();
    expect(r.reader.start('selection')).toBe(true);
    expect(r.synth.texts()).toEqual(['Name: Kim']);
    expect(r.reader.getTarget()).toMatchObject({ sheetIndex: 0, row: 0 });
    r.synth.finish();
    expect(r.synth.texts()).toEqual(['Name: Kim', 'Name: Lee']);
    expect(r.reader.getTarget()).toMatchObject({ row: 1 });
    r.synth.finish();
    r.synth.finish();
    expect(r.synth.texts()).toEqual(['Name: Kim', 'Name: Lee', 'Name: Park']);
    expect(r.reveals.map((t) => t?.row ?? null)).toEqual([0, 1, 2, null]);
    expect(r.reader.getTarget()).toBeNull();
    expect(r.reader.getState().notice).toBe('done');
  });

  it('reads the whole sheet when asked and remembers the range for the next time', () => {
    const r = rig();
    r.reader.start('sheet');
    expect(r.collect).toHaveBeenCalledWith('sheet', selectionOf(0, 0, 2));
    expect(JSON.parse(r.store.get(SHEET_SPEECH_PREFS_KEY) ?? '{}')).toMatchObject({ scope: 'sheet' });
    r.reader.stop();
    r.reader.start();
    expect(r.collect).toHaveBeenLastCalledWith('sheet', selectionOf(0, 0, 2));
  });

  it('speaks through the Android bridge when that is all there is', () => {
    const r = rig({ native: true, engine: false });
    expect(r.reader.start('selection')).toBe(true);
    expect(r.native?.spoken).toEqual(['Name: Kim']);
    r.native?.fireDone();
    expect(r.native?.spoken).toEqual(['Name: Kim', 'Name: Lee']);
    expect(r.reader.getTarget()).toMatchObject({ row: 1 });
  });

  it('says so instead of pretending when there is no speech engine, and never reads the sheet', () => {
    const r = rig({ engine: false });
    expect(r.reader.start()).toBe(false);
    expect(r.reader.getState()).toMatchObject({ visible: true, notice: 'unsupported', phase: 'idle' });
    expect(r.collect).not.toHaveBeenCalled();
    expect(r.reveals.every((t) => t === null)).toBe(true);
  });

  it('an empty sheet shows the empty notice and highlights nothing', () => {
    const r = rig({ units: [] });
    expect(r.reader.start()).toBe(false);
    expect(r.reader.getState().notice).toBe('empty');
    expect(r.synth.spoken).toHaveLength(0);
  });

  it('restores the remembered speed', () => {
    const r = rig({ stored: { rate: 1.5, scope: 'selection', keepOnSelect: false, voiceName: null } });
    r.reader.start();
    expect(r.synth.spoken[0].rate).toBe(1.5);
  });
});

describe('sheet reader: when the reading stops', () => {
  it('stops when the selection moves (another row, another sheet)', () => {
    const r = rig();
    r.reader.start('selection');
    r.reader.onSheetEvent('selection');
    expect(r.reader.getState().phase).toBe('playing');
    r.setSelection(selectionOf(0, 1));
    r.reader.onSheetEvent('selection');
    expect(r.reader.getState()).toMatchObject({ phase: 'idle', visible: false });
    expect(r.reader.getTarget()).toBeNull();

    r.setSelection(selectionOf(0, 0, 2));
    r.reader.start();
    r.setSelection(selectionOf(1, 0, 2));
    r.reader.onSheetEvent('selection');
    expect(r.reader.getState().phase).toBe('idle');
  });

  it('a fixed range keeps going when the selection moves (and stays on the range it started with)', () => {
    const r = rig({ stored: { rate: 1, scope: 'selection', keepOnSelect: true, voiceName: null } });
    r.reader.start();
    r.setSelection(selectionOf(0, 7));
    r.reader.onSheetEvent('selection');
    expect(r.reader.getState().phase).toBe('playing');
    // an edit elsewhere re-collects the range the reading started on, not the new cursor
    r.reader.onSheetEvent('edit');
    expect(r.collect).toHaveBeenLastCalledWith('selection', selectionOf(0, 0, 2));
    expect(r.reader.getState().phase).toBe('playing');
  });

  it('keeps reading through an edit that leaves the rows being read unchanged, stops when they change', () => {
    const r = rig();
    r.reader.start();
    r.reader.onSheetEvent('edit');
    expect(r.reader.getState().phase).toBe('playing');
    r.setUnits([unit(0, 'Name: Kim'), unit(1, 'Name: CHANGED'), unit(2, 'Name: Park')]);
    r.reader.onSheetEvent('edit');
    expect(r.reader.getState().phase).toBe('idle');
  });

  it('stops when the rows disappear or collecting throws', () => {
    const r = rig();
    r.reader.start();
    r.collect.mockImplementation(() => { throw new Error('boom'); });
    expect(() => r.reader.onSheetEvent('edit')).not.toThrow();
    expect(r.reader.getState().phase).toBe('idle');
  });

  it('stops when the workbook is replaced, keep-reading or not', () => {
    const r = rig({ stored: { rate: 1, scope: 'sheet', keepOnSelect: true, voiceName: null } });
    r.reader.start();
    r.reader.onSheetEvent('load');
    expect(r.reader.getState()).toMatchObject({ phase: 'idle', visible: false });
    expect(r.synth.cancels).toBeGreaterThan(0);
  });

  it('events before anything was read are harmless', () => {
    const r = rig();
    for (const kind of ['selection', 'edit', 'load'] as const) expect(() => r.reader.onSheetEvent(kind)).not.toThrow();
    expect(r.reader.isReading()).toBe(false);
  });

  it('a late end of a cancelled sentence never moves the reading', () => {
    const r = rig();
    r.reader.start();
    const first = r.synth.spoken[0];
    r.reader.stop();
    first.onend?.({});
    expect(r.synth.spoken).toHaveLength(1);
    expect(r.reader.getState().phase).toBe('idle');
  });

  it('destroy silences the engine and clears the highlight state', () => {
    const r = rig();
    r.reader.start();
    r.reader.destroy();
    expect(r.synth.cancels).toBeGreaterThan(0);
    expect(r.reader.getTarget()).toBeNull();
  });
});

describe('sheet reader: hostile input', () => {
  it('survives rows with empty, huge and odd text', () => {
    const huge = 'x'.repeat(50_000);
    const r = rig({ units: [unit(0, ''), unit(1, '   '), unit(2, huge), unit(3, '<img src=x onerror=alert(1)>'), unit(4, '\u0000‮')] });
    expect(() => r.reader.start()).not.toThrow();
    expect(r.synth.texts()[0]).toBe(huge);
    r.synth.finish();
    expect(r.synth.texts()[1]).toBe('<img src=x onerror=alert(1)>');
  });

  it('a corrupt preference store does not stop the reader', () => {
    const r = rig({ stored: 'not an object' });
    expect(r.reader.start()).toBe(true);
    const bad = rig({ stored: { rate: 'fast', scope: 'nowhere', keepOnSelect: 'yes', voiceName: 7 } });
    expect(bad.reader.start()).toBe(true);
  });
});
