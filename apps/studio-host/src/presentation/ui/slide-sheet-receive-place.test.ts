import { afterEach, describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import '../../hop-i18n';
import { createBlankDeck, type PresentationDeck, type SlideElement } from '../model/slide-model';
import { occupiedRects, overlapArea } from '../model/slide-placement';
import { receiveChart, receiveTable, type SlideImportHost } from './slide-sheet-receive';

/** A host whose current slide follows `active` and that can add blank slides (like the real controller). */
function host(deck: PresentationDeck): SlideImportHost {
  let active = 0;
  return {
    isVisible: () => true,
    getDeck: () => deck,
    getSelection: () => ({ slideId: deck.slides[active].id, slideIndex: active, elementIds: [] }),
    addElement(slideId: string, element: SlideElement) {
      const slide = deck.slides.find((s) => s.id === slideId);
      slide?.elements.push(element);
      return Boolean(slide);
    },
    ensureUserDeck: () => false,
    insertBlankSlide() {
      deck.slides.splice(active + 1, 0, { ...deck.slides[active], id: `blank-${active + 1}`, elements: [] });
      active += 1;
      return true;
    },
  };
}

const chart = { spec: { kind: 'column' as const, title: 'T', categories: ['a', 'b'], series: [{ name: 'S', values: [1, 2] }], showLegend: true }, sourceLabel: 'x' };
const table = { rows: 6, cols: 4, cells: Array.from({ length: 6 }, (_r, r) => Array.from({ length: 4 }, (_c, c) => ({ text: `${r}${c}` }))) };

afterEach(() => setLocale('ko'));

describe('receiveChart placement and language (jr-16, jr-06)', () => {
  it('never covers the title / table of a full slide: the chart goes to a new slide after it', () => {
    setLocale('en');
    const deck = createBlankDeck('en');
    const h = host(deck);
    receiveTable(h, table, { name: 'Table' });
    const result = receiveChart(h, chart);
    expect(result.ok && result.slideIndex).toBe(1);
    expect(deck.slides).toHaveLength(2);
    const first = deck.slides[0];
    expect(first.elements.some((el) => el.kind === 'chart')).toBe(false);
    const placed = deck.slides[1].elements.find((el) => el.kind === 'chart');
    expect(placed).toBeDefined();
  });

  it('stays on the current slide when there is free room', () => {
    setLocale('en');
    const deck = createBlankDeck('en');
    deck.slides[0].elements = deck.slides[0].elements.filter((el) => el.kind === 'shape');
    const h = host(deck);
    receiveChart(h, chart);
    const placed = deck.slides[0].elements.find((el) => el.kind === 'chart');
    expect(deck.slides).toHaveLength(1);
    expect(placed).toBeDefined();
    const covered = occupiedRects({ elements: deck.slides[0].elements.filter((el) => el !== placed) }).reduce((s, r) => s + overlapArea(r, placed!), 0);
    expect(covered).toBe(0);
  });

  it('names the chart in the UI language (English UI -> "Chart", never "차트")', () => {
    setLocale('en');
    const deck = createBlankDeck('en');
    deck.slides[0].elements = [];
    receiveChart(host(deck), chart);
    expect(deck.slides[0].elements.find((el) => el.kind === 'chart')?.name).toBe('Chart');
    setLocale('ko');
    const ko = createBlankDeck('ko');
    ko.slides[0].elements = [];
    receiveChart(host(ko), chart);
    expect(ko.slides[0].elements.find((el) => el.kind === 'chart')?.name).toBe('차트');
  });
});
