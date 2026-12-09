import { describe, expect, it } from 'vitest';
import { documentTokenOf } from './document-token';

describe('documentTokenOf (doc-07)', () => {
  it('keeps the same token for a tab while the engine generation changes (tab switch and back)', () => {
    expect(documentTokenOf('tab-1', 1)).toBe(documentTokenOf('tab-1', 3));
  });

  it('differs between tabs', () => {
    expect(documentTokenOf('tab-1', 1)).not.toBe(documentTokenOf('tab-2', 1));
  });

  it('falls back to the engine generation without a tab', () => {
    expect(documentTokenOf(null, 2)).toBe('generation:2');
    expect(documentTokenOf('', 2)).toBe('generation:2');
    expect(documentTokenOf(undefined, 2)).not.toBe(documentTokenOf(undefined, 3));
  });

  it('is unknown (null) when nothing identifies the document', () => {
    expect(documentTokenOf(null, undefined)).toBeNull();
    expect(documentTokenOf(undefined, Number.NaN)).toBeNull();
    expect(documentTokenOf(null, '1')).toBeNull();
  });

  it('never mixes a tab id with a generation number', () => {
    expect(documentTokenOf('7', 1)).not.toBe(documentTokenOf(null, 7));
  });
});
