/**
 * Hand-over of a generated deck to the slides workspace through the workspace transfer hub (pure of DOM).
 * The receiver (`deck.open`) lives in the slides workspace; this module never imports it.
 */
import type { TransferFailure, WorkspaceTransferHub } from '../workspace-transfer';
import type { CreateDeckResult } from './doc-to-deck-model';

export type DeckHandOver =
  | { ok: true; slideCount: number }
  | { ok: false; reason: TransferFailure | 'empty' };

/** i18n key that explains a hand-over outcome (toast text). */
export type HandOverMessageKey =
  | 'hop.docToDeck.done'
  | 'hop.docToDeck.noReceiver'
  | 'hop.docToDeck.rejected'
  | 'hop.docToDeck.receiverError'
  | 'hop.docToDeck.empty';

export function handOverMessageKey(outcome: DeckHandOver): HandOverMessageKey {
  if (outcome.ok) return 'hop.docToDeck.done';
  switch (outcome.reason) {
    case 'no-receiver':
      return 'hop.docToDeck.noReceiver';
    case 'rejected':
      return 'hop.docToDeck.rejected';
    case 'empty':
      return 'hop.docToDeck.empty';
    default:
      return 'hop.docToDeck.receiverError';
  }
}

/** Sends the deck of a successful `createDeckFromDocument` result to the slides workspace. */
export async function sendDeckToSlides(
  hub: Pick<WorkspaceTransferHub, 'send'>,
  result: CreateDeckResult,
): Promise<DeckHandOver> {
  if (!result.ok) return { ok: false, reason: 'empty' };
  const sent = await hub.send('deck.open', { deck: result.deck, name: result.name });
  return sent.ok ? { ok: true, slideCount: result.deck.slides.length } : { ok: false, reason: sent.reason };
}
