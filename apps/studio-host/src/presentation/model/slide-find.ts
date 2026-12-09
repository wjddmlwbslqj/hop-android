/**
 * Find / replace across a presentation deck (pure; no DOM, no mutation of its inputs).
 *
 *   findInDeck(deck, query, options)            -> { matches, truncated }   document order
 *   nextMatchIndex / nextMatch(matches, active, dir)                          wraps around
 *   planReplace(deck, matches, replacement)     -> { deck: NEW deck, count, ... }
 *   planReplaceAll(deck, query, options, text)  -> same, for every occurrence
 *
 * Host protocol (undo): call `history.push(oldDeck)` once, then adopt `plan.deck` - one undo step per
 * "replace" / "replace all". After undo/redo the deck object is replaced, so re-run `findInDeck`
 * instead of caching matches; `nextMatchIndex` is positional and tolerates stale `active` values.
 */
export {
  createFindRegExp,
  findInDeck,
  makeContext,
  nextMatch,
  nextMatchIndex,
  slideSearchFields,
  DEFAULT_MAX_MATCHES,
  HARD_MAX_MATCHES,
} from './slide-find-core';
export type {
  FindOptions, FindResult, FindScope, FindTarget, MatchPosition, SearchField, SlideFindMatch,
} from './slide-find-core';
export { applyEditsToString, planReplace, planReplaceAll, spliceRuns } from './slide-replace';
export type { ReplacePlan } from './slide-replace';
