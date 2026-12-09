import { describe, expect, it } from 'vitest';
import { ko, en } from '../../hop-i18n/locales/features/slide-a11y';
import { GLYPH_BUTTON_LABEL_KEYS, isGlyphOnlyLabel } from './slide-ribbon-labels';

// jr-10: scan the ribbon source for buttons whose face is a glyph literal; each needs a localized accessible name.
const source = Object.values(import.meta.glob('./slide-ribbon.ts', { query: '?raw', import: 'default', eager: true }))[0] as string;

function glyphActions(): string[] {
  const actions: string[] = [];
  for (const m of source.matchAll(/mk(?:Btn|Pill)\(\s*'([^']*)',\s*'([^']+)'/g)) {
    if (isGlyphOnlyLabel(m[1])) actions.push(m[2]);
  }
  // shape buttons: mkBtn(icon, `shape-${id}`) from the [preset, icon, id] table
  for (const m of source.matchAll(/\['\w+', '[^']+', '(\w+)'\]/g)) actions.push(`shape-${m[1]}`);
  return actions;
}

describe('slide ribbon accessible names', () => {
  it('finds the glyph-only buttons in the source', () => {
    const actions = glyphActions();
    expect(actions).toContain('undo');
    expect(actions).toContain('align-left');
    expect(actions).toContain('shape-rect');
  });

  it('every glyph-only button has a ko + en name', () => {
    const missing = glyphActions().filter((action) => {
      const key = GLYPH_BUTTON_LABEL_KEYS[action];
      return !key || !(key in ko) || !(key in en);
    });
    expect(missing).toEqual([]);
  });

  it('classifies faces', () => {
    for (const glyph of ['↩', '⬅', '▭', 'B', 'A+', '1.', '16:9']) expect(isGlyphOnlyLabel(glyph), glyph).toBe(true);
    for (const text of ['+ New slide', '🔍 Find', '새 슬라이드', '홈', '⊞ 표']) expect(isGlyphOnlyLabel(text), text).toBe(false);
  });
});
