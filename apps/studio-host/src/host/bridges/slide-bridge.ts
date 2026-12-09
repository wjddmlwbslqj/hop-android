/**
 * Slide side of the cross-workspace bridges: receives `slide.table`, `slide.chart` and `deck.open` on the transfer hub.
 *
 * The user may be in the sheet workspace while data arrives: the element is added to the current slide of the (lazily
 * available) slide host WITHOUT switching workspaces; the toast offers "Go to slides". `deck.open` is the exception:
 * it shows the slides first so the discard confirmation appears over the deck that would be replaced.
 */
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import type { PresentationDeck } from '../../presentation/model/slide-model';
import { createReceiveAnnouncer, type Notify } from '../../presentation/ui/slide-sheet-announce';
import { receiveChart, receiveTable, type SlideImportHost } from '../../presentation/ui/slide-sheet-receive';
import { workspaceTransferHub, type WorkspaceTransferHub } from '../workspace-transfer';

export interface SlideBridgeHost extends SlideImportHost {
  /** false when the user kept the current deck (the host's own `confirmDiscard` decides) */
  openDeck(deck: PresentationDeck, opts?: { markDirty?: boolean; name?: string }): Promise<boolean>;
}

export interface SlideBridgeDeps {
  /** Lazy: the slide host is created after the bridge is wired, and may be replaced. */
  getSlideHost(): SlideBridgeHost | null;
  /** Switch the UI to the slides workspace (also the "Go to slides" toast action). */
  showSlides(): void;
  notify?: Notify;
  hub?: WorkspaceTransferHub;
}

export interface SlideBridge {
  dispose(): void;
}

const defaultNotify: Notify = (message, action) => showToast({ message, ...(action ? { action } : {}) });

/** Structural check only: the deck comes from another workspace and must not crash the slide host. */
export function isDeckLike(value: unknown): value is PresentationDeck {
  const deck = value as Partial<PresentationDeck> | null;
  if (!deck || typeof deck !== 'object') return false;
  if (!Array.isArray(deck.slides) || deck.slides.length === 0) return false;
  if (!(Number(deck.slideWidthPt) > 0) || !(Number(deck.slideHeightPt) > 0)) return false;
  if (typeof deck.themeId !== 'string' || typeof deck.title !== 'string') return false;
  return deck.slides.every((slide) => Boolean(slide) && typeof slide.id === 'string' && Array.isArray(slide.elements));
}

export function mountSlideBridge(deps: SlideBridgeDeps): SlideBridge {
  const hub = deps.hub ?? workspaceTransferHub;
  const notify = deps.notify ?? defaultNotify;
  const announce = createReceiveAnnouncer(notify, deps.showSlides);
  const tableName = () => t('hop.slides.sheetTableName');

  const stops = [
    hub.registerReceiver('slide.table', (snapshot) => {
      const host = deps.getSlideHost();
      if (!host) return announce.table({ ok: false, reason: 'no-slide' });
      return announce.table(receiveTable(host, snapshot, { name: tableName() }));
    }),
    hub.registerReceiver('slide.chart', (payload) => {
      const host = deps.getSlideHost();
      if (!host) return announce.chart({ ok: false, reason: 'no-slide' });
      return announce.chart(receiveChart(host, payload));
    }),
    hub.registerReceiver('deck.open', async (payload) => {
      const host = deps.getSlideHost();
      if (!host || !isDeckLike(payload?.deck)) return false;
      deps.showSlides();
      return host.openDeck(payload.deck, { markDirty: true, ...(typeof payload.name === 'string' && payload.name ? { name: payload.name } : {}) });
    }),
  ];
  return { dispose: () => stops.forEach((stop) => stop()) };
}
