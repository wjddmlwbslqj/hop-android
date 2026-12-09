import { describe, expect, it } from 'vitest';
import { createWorkspaceTransferHub, type DeckOpenTransfer } from '../workspace-transfer';
import type { DocOutlineSource } from '../bridges/doc-outline-source';
import { createDeckFromDocument } from './doc-to-deck-model';
import { handOverMessageKey, sendDeckToSlides } from './doc-to-deck-send';
import { loadDocToDeckPrefs, saveDocToDeckPrefs, type PrefsStorage } from './doc-to-deck-prefs';
import { DEFAULT_DOC_TO_DECK_OPTIONS } from './doc-to-deck-options';

const source: DocOutlineSource = {
  entries: [
    { kind: 'heading', level: 1, text: '보고서', auto: false },
    { kind: 'heading', level: 2, text: '결과', auto: false },
    { kind: 'paragraph', text: '좋은 결과입니다.', listed: false, level: 0 },
  ],
  paragraphsTotal: 3,
  paragraphsScanned: 3,
  capped: { paragraphs: false, chars: false, time: false, paragraphText: false },
  cancelled: false,
};
const labels = { intro: '개요', chunkTitle: (n: number) => `내용 ${n}`, untitled: '제목 없음' };
const built = () => createDeckFromDocument({ source, fileName: 'r.docx', lang: 'ko', labels });

describe('sendDeckToSlides', () => {
  it('sends deck and name to the registered deck.open receiver', async () => {
    const hub = createWorkspaceTransferHub();
    const received: DeckOpenTransfer[] = [];
    hub.registerReceiver('deck.open', (payload) => { received.push(payload); });
    const result = built();
    const outcome = await sendDeckToSlides(hub, result);
    expect(outcome).toEqual({ ok: true, slideCount: 2 });
    expect(received).toHaveLength(1);
    expect(received[0].name).toBe('보고서.pptx');
    expect(received[0].deck.slides.map((s) => s.title)).toEqual(['보고서', '결과']);
  });

  it('reports a missing receiver, a refusal and a crashing receiver', async () => {
    const result = built();
    const none = createWorkspaceTransferHub();
    expect(await sendDeckToSlides(none, result)).toEqual({ ok: false, reason: 'no-receiver' });

    const refusing = createWorkspaceTransferHub();
    refusing.registerReceiver('deck.open', () => false);
    expect(await sendDeckToSlides(refusing, result)).toEqual({ ok: false, reason: 'rejected' });

    const crashing = createWorkspaceTransferHub();
    crashing.registerReceiver('deck.open', () => { throw new Error('boom'); });
    expect(await sendDeckToSlides(crashing, result)).toEqual({ ok: false, reason: 'receiver-error' });
  });

  it('never sends an empty result', async () => {
    const hub = createWorkspaceTransferHub();
    let calls = 0;
    hub.registerReceiver('deck.open', () => { calls += 1; });
    const empty = createDeckFromDocument({ source: { ...source, entries: [] }, fileName: 'e.docx', lang: 'ko', labels });
    expect(await sendDeckToSlides(hub, empty)).toEqual({ ok: false, reason: 'empty' });
    expect(calls).toBe(0);
  });

  it('maps every outcome to a message key', () => {
    expect(handOverMessageKey({ ok: true, slideCount: 3 })).toBe('hop.docToDeck.done');
    expect(handOverMessageKey({ ok: false, reason: 'no-receiver' })).toBe('hop.docToDeck.noReceiver');
    expect(handOverMessageKey({ ok: false, reason: 'rejected' })).toBe('hop.docToDeck.rejected');
    expect(handOverMessageKey({ ok: false, reason: 'receiver-error' })).toBe('hop.docToDeck.receiverError');
    expect(handOverMessageKey({ ok: false, reason: 'empty' })).toBe('hop.docToDeck.empty');
  });
});

describe('prefs', () => {
  const memory = (initial: Record<string, string> = {}): PrefsStorage & { data: Record<string, string> } => {
    const data = { ...initial };
    return { data, getItem: (k) => data[k] ?? null, setItem: (k, v) => { data[k] = v; } };
  };

  it('round-trips the remembered choices and never stores the title', () => {
    const storage = memory();
    saveDocToDeckPrefs(storage, { ...DEFAULT_DOC_TO_DECK_OPTIONS, title: '비밀 제목', themeId: 'coral', maxBullets: 4, notesFromBody: true });
    expect(storage.data['hop-doc-to-deck-options']).not.toContain('비밀');
    expect(loadDocToDeckPrefs(storage)).toEqual({
      coverSlide: true, sectionSlides: true, notesFromBody: true, includeAutoHeadings: true, maxBullets: 4, themeId: 'coral',
    });
  });

  it('starts from the headings-panel switch and validates garbage', () => {
    expect(loadDocToDeckPrefs(memory({ 'hop.headings.autoDetect': 'false' }))).toEqual({ includeAutoHeadings: false });
    expect(loadDocToDeckPrefs(memory({ 'hop-doc-to-deck-options': '{not json' }))).toEqual({});
    expect(loadDocToDeckPrefs(memory({ 'hop-doc-to-deck-options': '[1,2]' }))).toEqual({});
    expect(loadDocToDeckPrefs(memory({ 'hop-doc-to-deck-options': '{"themeId":"x","maxBullets":99}' }))).toEqual({ themeId: 'clean', maxBullets: 8 });
    expect(loadDocToDeckPrefs(null)).toEqual({});
    const throwing: PrefsStorage = { getItem: () => { throw new Error('denied'); }, setItem: () => { throw new Error('denied'); } };
    expect(loadDocToDeckPrefs(throwing)).toEqual({});
    expect(() => saveDocToDeckPrefs(throwing, DEFAULT_DOC_TO_DECK_OPTIONS)).not.toThrow();
  });
});
