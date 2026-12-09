import { describe, expect, it } from 'vitest';
import { BACK_OVERLAYS, isBackRelevantMutation } from './android-back';

interface FakeEl {
  nodeType: number;
  matches(selector: string): boolean;
  querySelector(selector: string): unknown;
}

/** An element that matches `own` selectors and holds descendants matching `inner` ones. */
function el(own: string[] = [], inner: string[] = []): FakeEl {
  const hit = (list: string[], selector: string) => list.some((s) => selector.split(', ').includes(s));
  return { nodeType: 1, matches: (s) => hit(own, s), querySelector: (s) => (hit(inner, s) ? {} : null) };
}

const text = { nodeType: 3 };
const attr = (target: FakeEl, attributeName: string) => ({ type: 'attributes', attributeName, target, addedNodes: [], removedNodes: [] });
const child = (added: object[], removed: object[] = []) => ({ type: 'childList', target: el(), addedNodes: added, removedNodes: removed }) as never;

describe('android back overlays', () => {
  it('lists the presenter, doc-to-deck dialog, headings panel and selection pane', () => {
    const selectors = BACK_OVERLAYS.map((spec) => spec.selector);
    expect(selectors).toEqual(expect.arrayContaining(['#hop-slide-presenter', '#hop-doc-to-deck-backdrop', '#hop-headings-panel', '#hop-selection-pane']));
    expect(new Set(BACK_OVERLAYS.map((spec) => spec.key)).size).toBe(BACK_OVERLAYS.length);
  });

  it('ignores style and class churn that touches no overlay (grid scroll, drags)', () => {
    expect(isBackRelevantMutation(attr(el(), 'style'))).toBe(false);
    expect(isBackRelevantMutation(attr(el(), 'class'))).toBe(false);
    expect(isBackRelevantMutation(child([el(), text], [el()]))).toBe(false);
  });

  it('reacts to an overlay being added, removed or toggled', () => {
    expect(isBackRelevantMutation(child([el(['#hop-slide-presenter'])]))).toBe(true);
    expect(isBackRelevantMutation(child([], [el([], ['.hop-sh-find-bar'])]))).toBe(true);
    expect(isBackRelevantMutation(attr(el(['#hop-selection-pane']), 'hidden'))).toBe(true);
    expect(isBackRelevantMutation(attr(el(['.hop-ts-pane']), 'style'))).toBe(true);
  });

  it('reacts to a container toggle that can hide an overlay inside it, but not to its inline style', () => {
    const workspace = el([], ['.hop-sh-find-bar']);
    expect(isBackRelevantMutation(attr(workspace, 'hidden'))).toBe(true);
    expect(isBackRelevantMutation(attr(workspace, 'data-view-mode'))).toBe(true);
    expect(isBackRelevantMutation(attr(workspace, 'style'))).toBe(false);
  });
});
