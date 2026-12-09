/**
 * The handout the export dialog builds (`runSlideExport`, format "handout") hydrated into the REAL rhwp engine:
 * one picture per slide for 1 / 2 / 3 / 6 slides per page, text and notes present, pages grow with the slide count.
 */
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { hydrateDocxDocumentIntoWasm, type DocxDocument, type DocxWasmTarget } from '../../core/docx';
import { createBlankDocument, loadRhwp, makePng } from '../../test-support/real-rhwp';
import { createRealDocBridge, listPictures, paragraphTexts } from '../../test-support/real-doc-bridge';
import { DEFAULT_EXPORT_OPTIONS } from '../model/export-options';
import { createSampleDeck } from '../model/sample-decks';
import { createBlankDeck, createSlideFromLayout, createTextElement, type PresentationDeck } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { runSlideExport, type ExportActionDeps } from './slide-export-actions';

type Doc = ReturnType<typeof createBlankDocument>;

function targetOf(doc: Doc, fileName: string): DocxWasmTarget {
  return {
    fileName,
    doc: doc as unknown as DocxWasmTarget['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
  };
}

const tr = (key: string, params?: Record<string, string | number>): string => {
  const table: Record<string, string> = {
    'hop.slideExport.handoutSuffix': 'handout',
    'hop.slideExport.slidesSuffix': 'slides',
    'hop.slideExport.notesLabel': 'Notes',
    'hop.slideExport.slideLabel': 'Slide {n}',
  };
  const base = table[key] ?? key;
  return params ? base.replace(/\{(\w+)\}/g, (_, name: string) => String(params[name])) : base;
};

async function buildHandout(deck: PresentationDeck, slidesPerPage: 1 | 2 | 3 | 6, includeContent: boolean): Promise<{ document: DocxDocument; fileName: string }> {
  let captured: { document: DocxDocument; fileName: string } | null = null;
  const deps: ExportActionDeps = {
    getDeck: () => deck,
    deliver: () => { throw new Error('a handout is opened, not delivered'); },
    openDocx: async (document, fileName) => {
      captured = { document, fileName };
      return { ok: true };
    },
    platform: () => 'other',
    tr,
    render: async () => ({ bytes: makePng(32, 18), pixelWidth: 32, pixelHeight: 18 }),
    yieldToUi: () => Promise.resolve(),
  };
  const outcome = await runSlideExport(deps, {
    options: { ...DEFAULT_EXPORT_OPTIONS, format: 'handout', handout: { slidesPerPage, includeNotes: true, includeContent } },
    onProgress: () => undefined,
    isCancelled: () => false,
  });
  expect(outcome.kind).toBe('opened');
  if (!captured) throw new Error('the handout was not handed over');
  return captured;
}

/** A deck of `count` slides with Korean, RTL and empty slides mixed in. */
function mixedDeck(count: number): PresentationDeck {
  const theme = getSlideTheme('clean');
  const para = (text: string) => ({ align: 'left' as const, bullet: 'none' as const, lineHeight: 1.25, runs: [{ text, fontSize: 20, fontFamily: 'Malgun Gothic', color: '#1E293B' }] });
  const deck = createBlankDeck('en', 'Mixed deck.pptx');
  deck.slides = Array.from({ length: count }, (_, i) => {
    const slide = createSlideFromLayout('blank', theme, 'en');
    slide.id = `m${i + 1}`;
    const lines = [['제목 ' + (i + 1), '본문 한 줄'], ['שלום עולם', 'مرحبا بالعالم'], []][i % 3];
    slide.elements = lines.length > 0 ? [createTextElement({ id: `m${i + 1}-t`, paragraphs: lines.map(para), y: 60, h: 120 })] : [];
    slide.notes = i % 2 === 0 ? `Notes for slide ${i + 1}` : '';
    return slide;
  });
  deck.activeSlideIndex = 0;
  return deck;
}

describe('slide handout in the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  for (const perPage of [1, 2, 3, 6] as const) {
    it(`${perPage} slide(s) per page: one picture per slide and the pages grow with the deck`, async () => {
      const deck = createSampleDeck('lecture', 'en');
      const { document, fileName } = await buildHandout(deck, perPage, perPage <= 2);
      expect(fileName).toMatch(/-handout\.docx$/);
      const doc = createBlankDocument();
      hydrateDocxDocumentIntoWasm(targetOf(doc, fileName), document, fileName);
      const bridge = createRealDocBridge(doc as never);
      expect(listPictures(bridge)).toHaveLength(deck.slides.length);
      expect(doc.pageCount()).toBeGreaterThanOrEqual(Math.ceil(deck.slides.length / perPage));
      expect(paragraphTexts(bridge).join('\n')).toContain('1. ');
    });
  }

  it('flows the thumbnails with the text and keeps list numbering out of the paragraphs after a list', async () => {
    const deck = createSampleDeck('lecture', 'en');
    const { document, fileName } = await buildHandout(deck, 1, true);
    const doc = createBlankDocument();
    hydrateDocxDocumentIntoWasm(targetOf(doc, fileName), document, fileName);
    const bridge = createRealDocBridge(doc as never);
    const pictures = listPictures(bridge);
    expect(pictures.length).toBeGreaterThan(0);
    for (const pic of pictures) {
      // a floating picture is anchored to the paper corner: all thumbnails would pile up over the text
      expect(bridge.getPictureProperties(0, pic.paraIdx, pic.controlIdx)).toMatchObject({ treatAsChar: true });
    }
    const texts = paragraphTexts(bridge);
    const headType = (para: number): string => (JSON.parse(doc.getParaPropertiesAt(0, para)) as { headType: string }).headType;
    const listItems = texts.map((_, i) => i).filter((i) => headType(i) === 'Number');
    expect(listItems.length).toBeGreaterThanOrEqual(3);
    const label = texts.findIndex((text) => text.startsWith('Notes'));
    expect(label).toBeGreaterThan(Math.max(...listItems.filter((i) => i < label)));
    expect(headType(label)).toBe('None');
    expect(headType(label + 1)).toBe('None');
  });

  it('keeps Korean, right-to-left and empty slides, and their notes, in a 14-slide handout', async () => {
    const deck = mixedDeck(14);
    const { document, fileName } = await buildHandout(deck, 2, true);
    const doc = createBlankDocument();
    hydrateDocxDocumentIntoWasm(targetOf(doc, fileName), document, fileName);
    const bridge = createRealDocBridge(doc as never);
    expect(listPictures(bridge)).toHaveLength(14);
    const text = paragraphTexts(bridge).join('\n');
    expect(text).toContain('제목 1');
    expect(text).toContain('שלום עולם');
    expect(text).toContain('Notes for slide 1');
    expect(doc.pageCount()).toBeGreaterThanOrEqual(7);
  });
});
