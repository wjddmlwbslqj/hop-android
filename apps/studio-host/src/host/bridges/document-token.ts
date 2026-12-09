/**
 * A name for "the document that is open now", so a side pane can tell whether Apply still targets the document it
 * was opened for (doc-07).
 *
 * The engine's `documentGeneration` changes on every load, so switching to another tab and back gives the SAME
 * document a new generation; the tab id does not change. The tab id wins when the app knows one, the generation
 * is the fallback (single document, tabs not mounted yet).
 */
export function documentTokenOf(identity: string | null | undefined, generation: unknown): string | null {
  if (typeof identity === 'string' && identity !== '') return `tab:${identity}`;
  return typeof generation === 'number' && Number.isFinite(generation) ? `generation:${generation}` : null;
}
