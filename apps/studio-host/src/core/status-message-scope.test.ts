import { describe, expect, it } from 'vitest';
import { createStatusMessageScope } from './status-message-scope';

describe('createStatusMessageScope (jr-18)', () => {
  it('does not leave the deck name on the documents status bar', () => {
    const el = { textContent: 'doc.hwp: 3 pages' as string | null };
    const scope = createStatusMessageScope(() => el);
    scope.set('presentation', 'deck.pptx (5)');
    expect(el.textContent).toBe('doc.hwp: 3 pages');
    scope.switchTo('presentation');
    expect(el.textContent).toBe('deck.pptx (5)');
    scope.set('presentation', 'deck.pptx (6)');
    expect(el.textContent).toBe('deck.pptx (6)');
    scope.switchTo('document');
    expect(el.textContent).toBe('doc.hwp: 3 pages');
    scope.switchTo('spreadsheet');
    expect(el.textContent).toBe('');
    scope.switchTo('presentation');
    expect(el.textContent).toBe('deck.pptx (6)');
  });
});
