import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  beginLoadingOverlay,
  resetLoadingOverlayForTest,
  yieldToNextPaint,
} from './loading-overlay';

interface FakeNode {
  id: string;
  className: string;
  textContent: string;
  hidden: boolean;
  attributes: Record<string, string>;
  children: FakeNode[];
  append: (...nodes: FakeNode[]) => void;
  appendChild: (node: FakeNode) => FakeNode;
  remove: () => void;
  setAttribute: (name: string, value: string) => void;
  querySelector: (selector: string) => FakeNode | null;
}

function installFakeDom() {
  const nodesById = new Map<string, FakeNode>();
  const makeNode = (): FakeNode => {
    const node: FakeNode = {
      id: '',
      className: '',
      textContent: '',
      hidden: false,
      attributes: {},
      children: [],
      append: (...children: FakeNode[]) => {
        for (const child of children) {
          node.children.push(child);
        }
      },
      appendChild: (child: FakeNode) => {
        node.children.push(child);
        if (child.id) nodesById.set(child.id, child);
        return child;
      },
      remove: () => {
        if (node.id) nodesById.delete(node.id);
      },
      setAttribute: (name: string, value: string) => {
        node.attributes[name] = value;
      },
      querySelector: (selector: string) => {
        const className = selector.startsWith('.') ? selector.slice(1) : selector;
        const queue = [...node.children];
        while (queue.length > 0) {
          const current = queue.shift()!;
          if (current.className === className) return current;
          queue.push(...current.children);
        }
        return null;
      },
    };
    return node;
  };
  const body = makeNode();
  (globalThis as { document?: unknown }).document = {
    body,
    createElement: () => makeNode(),
    getElementById: (id: string) => nodesById.get(id) ?? null,
  };
  return { nodesById };
}

describe('loading-overlay', () => {
  afterEach(() => {
    resetLoadingOverlayForTest();
    delete (globalThis as { document?: unknown }).document;
    delete (globalThis as { requestAnimationFrame?: unknown }).requestAnimationFrame;
  });

  it('mounts overlay safely as no-op when document is absent', async () => {
    const release = beginLoadingOverlay('문서 불러오는 중...');
    await expect(yieldToNextPaint()).resolves.toBeUndefined();
    expect(() => release()).not.toThrow();
    expect(() => release()).not.toThrow();
  });

  it('ref-counts concurrent acquisitions, updates label text, and hides idempotently', () => {
    const { nodesById } = installFakeDom();

    const releaseFirst = beginLoadingOverlay('첫 번째');
    const overlay = nodesById.get('hop-loading-overlay')!;
    expect(overlay).toBeDefined();
    expect(overlay.hidden).toBe(false);
    expect(overlay.attributes.role).toBe('status');
    expect(overlay.attributes['aria-live']).toBe('polite');
    expect(overlay.querySelector('.hop-loading-label')?.textContent).toBe('첫 번째');

    const releaseSecond = beginLoadingOverlay('두 번째');
    expect(overlay.querySelector('.hop-loading-label')?.textContent).toBe('두 번째');
    expect(overlay.hidden).toBe(false);

    releaseFirst();
    releaseFirst();
    expect(overlay.hidden).toBe(false);

    releaseSecond();
    expect(overlay.hidden).toBe(true);
  });

  it('yields via requestAnimationFrame when available', async () => {
    const raf = vi.fn((cb: FrameRequestCallback) => {
      cb(16);
      return 1;
    });
    (globalThis as { requestAnimationFrame?: unknown }).requestAnimationFrame = raf;

    await yieldToNextPaint();
    expect(raf).toHaveBeenCalledTimes(1);
  });
});
