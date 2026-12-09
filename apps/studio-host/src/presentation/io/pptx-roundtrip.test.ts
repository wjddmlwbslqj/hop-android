import { describe, expect, it } from 'vitest';
import { readZipEntries } from '../../core/docx/zip';
import { createSampleDeck, type SampleDeckId } from '../model/sample-decks';
import { normalizeDeck } from '../test-support/deck-normalize';
import { readPptxBytes } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const IDS: SampleDeckId[] = ['blank', 'pitch', 'report', 'lecture'];
const LANGS = ['ko', 'en'] as const;
const decoder = new TextDecoder();

describe('PPTX save -> reopen -> save is lossless for HOP-authored decks', () => {
  for (const id of IDS) {
    for (const lang of LANGS) {
      it(`${id} (${lang}): the reopened deck equals the saved deck`, async () => {
        const deck = createSampleDeck(id, lang);
        const restored = await readPptxBytes(await writePptxBytes(deck), deck.title);
        expect(normalizeDeck(restored)).toEqual(normalizeDeck(deck));
      });

      it(`${id} (${lang}): a second save writes the same slide, chart and theme parts`, async () => {
        const deck = createSampleDeck(id, lang);
        const first = await readZipEntries(await writePptxBytes(deck));
        const reopened = await readPptxBytes(await writePptxBytes(deck), deck.title);
        const second = await readZipEntries(await writePptxBytes(reopened));
        const parts = [...first.keys()].filter((name) => /^ppt\/(slides|charts|theme|notesSlides)\//.test(name) || name === 'ppt/presentation.xml');
        expect(parts.length).toBeGreaterThan(0);
        for (const name of parts) {
          expect(second.has(name), name).toBe(true);
          expect(decoder.decode(second.get(name)), name).toBe(decoder.decode(first.get(name)));
        }
        expect([...second.keys()].sort()).toEqual([...first.keys()].sort());
      });
    }
  }
});
