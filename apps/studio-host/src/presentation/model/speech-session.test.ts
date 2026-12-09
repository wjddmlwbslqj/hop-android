import { describe, expect, it } from 'vitest';
import {
  createSpeechSession, clampRate, MAX_RATE, MIN_RATE,
  type SessionEngine, type SessionSegment, type SpeechSessionState,
} from './speech-session';

interface Utterance { text: string; rate: number; onEnd(): void; onError(): void }

class FakeEngine implements SessionEngine {
  available = true;
  utterances: Utterance[] = [];
  cancels = 0;
  throwOnSpeak = false;
  speak(text: string, options: { rate: number }, handlers: { onEnd(): void; onError(): void }): void {
    if (this.throwOnSpeak) throw new Error('boom');
    this.utterances.push({ text, rate: options.rate, ...handlers });
  }
  cancel(): void { this.cancels += 1; }
  get last(): Utterance { return this.utterances[this.utterances.length - 1]; }
}

const seg = (text: string, elementId: string | null = null, part = 'body'): SessionSegment => ({ text, part, elementId });

function setup(slides: Array<{ plain: SessionSegment[]; withNotes?: SessionSegment[] }>, active = 0) {
  const engine = new FakeEngine();
  const states: SpeechSessionState[] = [];
  const highlights: Array<{ elementId: string | null; part: string | null } | null> = [];
  const nav: number[] = [];
  let activeSlide = active;
  const session = createSpeechSession({
    engine,
    slideCount: () => slides.length,
    activeSlide: () => activeSlide,
    buildSegments: (i, notes) => (notes ? slides[i].withNotes ?? slides[i].plain : slides[i].plain),
    goToSlide: (i) => { nav.push(i); activeSlide = i; session.onHostSlideChanged(); },
    onState: (s) => states.push(s),
    onHighlight: (h) => highlights.push(h),
  });
  return { engine, session, states, highlights, nav, setActive: (i: number) => { activeSlide = i; } };
}

const deck = [
  { plain: [seg('Title', 't', 'title'), seg('First point', 'b'), seg('Second point', 'b')], withNotes: [seg('Title', 't', 'title'), seg('First point', 'b'), seg('Second point', 'b'), seg('Notes', null, 'notes'), seg('Say hi', null, 'notes')] },
  { plain: [seg('Slide two title', 't2', 'title')] },
  { plain: [] },
];

describe('speech session', () => {
  it('reads the current slide sentence by sentence and highlights each element', () => {
    const { engine, session, highlights, states } = setup(deck);
    expect(session.start()).toBe(true);
    expect(engine.last.text).toBe('Title');
    expect(highlights.at(-1)).toEqual({ elementId: 't', part: 'title' });
    engine.last.onEnd();
    expect(engine.last.text).toBe('First point');
    expect(highlights.at(-1)).toEqual({ elementId: 'b', part: 'body' });
    engine.last.onEnd();
    engine.last.onEnd();
    engine.last.onEnd();
    expect(engine.utterances.map((u) => u.text)).toEqual(['Title', 'First point', 'Second point', 'Notes', 'Say hi']);
    engine.last.onEnd();
    expect(highlights.at(-1)).toBeNull();
    const end = states.at(-1);
    expect(end).toMatchObject({ phase: 'idle', notice: 'done', visible: true });
  });

  it('can leave the notes out and re-reads from the top when the option flips while playing', () => {
    const { engine, session } = setup(deck);
    session.setIncludeNotes(false);
    session.start();
    expect(session.getState().segmentCount).toBe(3);
    session.setIncludeNotes(true);
    expect(session.getState().segmentCount).toBe(5);
    expect(engine.last.text).toBe('Title');
    expect(session.getState().phase).toBe('playing');
  });

  it('ignores a late onEnd of a paused / replaced / cancelled utterance', () => {
    const { engine, session } = setup(deck);
    session.start();
    const first = engine.last;
    session.togglePause();
    expect(session.getState().phase).toBe('paused');
    first.onEnd();
    expect(engine.utterances).toHaveLength(1);
    session.togglePause();
    expect(engine.utterances.map((u) => u.text)).toEqual(['Title', 'Title']);
    first.onEnd();
    expect(engine.utterances).toHaveLength(2);
    engine.last.onEnd();
    expect(engine.last.text).toBe('First point');
  });

  it('pause keeps the sentence; resume re-reads it', () => {
    const { engine, session } = setup(deck);
    session.start();
    engine.last.onEnd();
    session.togglePause();
    expect(session.getState()).toMatchObject({ phase: 'paused', segmentIndex: 1, text: 'First point' });
    session.togglePause();
    expect(engine.last.text).toBe('First point');
  });

  it('stop hides the bar, clears the highlight and ignores callbacks of the stopped utterance', () => {
    const { engine, session, highlights } = setup(deck);
    session.start();
    const u = engine.last;
    session.stop();
    expect(session.getState()).toMatchObject({ visible: false, phase: 'idle', notice: null });
    expect(highlights.at(-1)).toBeNull();
    u.onEnd();
    u.onError();
    expect(engine.utterances).toHaveLength(1);
    expect(session.getState().visible).toBe(false);
  });

  it('next / previous slide read the neighbour and respect the borders', () => {
    const { engine, session, nav } = setup(deck);
    expect(session.prevSlide()).toBe(false);
    session.start();
    expect(session.prevSlide()).toBe(false);
    expect(session.nextSlide()).toBe(true);
    expect(nav).toEqual([1]);
    expect(engine.last.text).toBe('Slide two title');
    expect(session.getState()).toMatchObject({ slideIndex: 1, phase: 'playing', visible: true });
    expect(session.prevSlide()).toBe(true);
    expect(engine.last.text).toBe('Title');
  });

  it('shows a notice for an empty slide and keeps the bar usable', () => {
    const { engine, session } = setup(deck);
    session.start();
    session.nextSlide();
    expect(session.nextSlide()).toBe(true);
    expect(session.getState()).toMatchObject({ slideIndex: 2, phase: 'idle', notice: 'empty', visible: true });
    expect(engine.utterances.at(-1)?.text).toBe('Slide two title');
    expect(session.nextSlide()).toBe(false);
    expect(session.prevSlide()).toBe(true);
    expect(engine.last.text).toBe('Slide two title');
  });

  it('stays paused while moving to another slide when it was paused', () => {
    const { engine, session } = setup(deck);
    session.start();
    session.togglePause();
    const spoken = engine.utterances.length;
    session.nextSlide();
    expect(session.getState()).toMatchObject({ phase: 'paused', slideIndex: 1, text: 'Slide two title' });
    expect(engine.utterances).toHaveLength(spoken);
    session.togglePause();
    expect(engine.last.text).toBe('Slide two title');
  });

  it('stops when the slide changes behind its back, but not when the session moved it', () => {
    const { engine, session, setActive } = setup(deck);
    session.start();
    session.nextSlide();
    expect(session.getState().visible).toBe(true);
    setActive(0);
    session.onHostSlideChanged();
    expect(session.getState().visible).toBe(false);
    expect(engine.cancels).toBeGreaterThan(0);
  });

  it('reports an unsupported engine without speaking', () => {
    const { engine, session, highlights } = setup(deck);
    engine.available = false;
    expect(session.start()).toBe(false);
    expect(session.getState()).toMatchObject({ visible: true, phase: 'idle', notice: 'unsupported' });
    expect(engine.utterances).toHaveLength(0);
    expect(highlights.at(-1)).toBeNull();
  });

  it('turns an engine error or exception into a failed notice and drops the highlight', () => {
    const a = setup(deck);
    a.session.start();
    a.engine.last.onError();
    expect(a.session.getState()).toMatchObject({ phase: 'idle', notice: 'failed' });
    expect(a.highlights.at(-1)).toBeNull();
    const b = setup(deck);
    b.engine.throwOnSpeak = true;
    expect(() => b.session.start()).not.toThrow();
    expect(b.session.getState().notice).toBe('failed');
  });

  it('applies a new rate to the sentence being read', () => {
    const { engine, session } = setup(deck);
    session.start();
    session.setRate(1.5);
    expect(engine.utterances.map((u) => u.rate)).toEqual([1, 1.5]);
    session.setRate(99);
    expect(session.getState().rate).toBe(MAX_RATE);
    expect(clampRate(Number.NaN)).toBe(1);
    expect(clampRate(0)).toBe(MIN_RATE);
  });

  it('survives rapid next-slide clicks (one token wins)', () => {
    const { engine, session } = setup(deck);
    session.start();
    const first = engine.last;
    session.nextSlide();
    first.onEnd();
    session.prevSlide();
    session.prevSlide();
    expect(session.getState()).toMatchObject({ slideIndex: 0, phase: 'playing' });
    expect(engine.last.text).toBe('Title');
  });

  it('a play press after "done" reads the slide again', () => {
    const { engine, session } = setup([{ plain: [seg('Only')] }]);
    session.start();
    engine.last.onEnd();
    expect(session.getState().notice).toBe('done');
    session.togglePause();
    expect(engine.last.text).toBe('Only');
    expect(session.getState()).toMatchObject({ phase: 'playing', notice: null });
  });

  it('does nothing after destroy', () => {
    const { engine, session } = setup(deck);
    session.start();
    const u = engine.last;
    session.destroy();
    u.onEnd();
    expect(session.start()).toBe(false);
    expect(engine.utterances).toHaveLength(1);
  });
});
