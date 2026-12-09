/**
 * Height-to-text of the outline rows (wire-03).
 *
 * Sizing row by row (write height, read scrollHeight, write height) forced a synchronous layout of the growing list per
 * row: opening the outline of 400 slides took seconds (O(n^2)). Now:
 *  - `autosizeBatch` writes all, reads all, writes all: ONE forced layout per batch;
 *  - `createLazyAutosizer` sizes only rows that come near the viewport (IntersectionObserver), in one batch per callback,
 *    so opening a large outline costs no layout for the rows nobody sees yet. Without IntersectionObserver it sizes at once.
 */
export function autosizeBatch(inputs: readonly HTMLTextAreaElement[]): void {
  if (inputs.length === 0) return;
  for (const input of inputs) input.style.height = 'auto';
  const heights = inputs.map((input) => input.scrollHeight);
  inputs.forEach((input, i) => {
    if (heights[i] > 0) input.style.height = `${heights[i]}px`;
  });
}

export interface LazyAutosizer {
  /** size these rows when (or as soon as) they are near the viewport */
  request(inputs: Iterable<HTMLTextAreaElement>): void;
  /** the row is being typed in: size it now */
  now(input: HTMLTextAreaElement): void;
  forget(input: HTMLTextAreaElement): void;
  destroy(): void;
}

export function createLazyAutosizer(): LazyAutosizer {
  const Observer = typeof IntersectionObserver === 'function' ? IntersectionObserver : null;
  const observer = Observer
    ? new Observer((entries) => {
      const visible: HTMLTextAreaElement[] = [];
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        observer?.unobserve(entry.target);
        visible.push(entry.target as HTMLTextAreaElement);
      }
      autosizeBatch(visible);
    }, { rootMargin: '400px 0px' })
    : null;
  return {
    request(inputs) {
      if (!observer) {
        autosizeBatch(Array.from(inputs));
        return;
      }
      // re-observing reports the current intersection again: a visible row whose text changed is sized on the next frame
      for (const input of inputs) {
        observer.unobserve(input);
        observer.observe(input);
      }
    },
    now(input) {
      autosizeBatch([input]);
    },
    forget(input) {
      observer?.unobserve(input);
    },
    destroy() {
      observer?.disconnect();
    },
  };
}
