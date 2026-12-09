/**
 * Android System WebView floor (Chrome 90 assumed; no floor is documented): `color-mix()` (Chrome 111) and `:has()`
 * (Chrome 105) must degrade safely in the HOP stylesheets (wire-09). The sheet UI stylesheets (spreadsheet*.css) are
 * owned elsewhere and not scanned here.
 *  - a declaration using color-mix() is preceded by a plain declaration of the same property (old engines drop it);
 *  - a custom property holding color-mix() is only set inside `@supports (color: color-mix(...))` (a custom property
 *    parses on old engines and fails where it is used, so a preceding fallback would not help);
 *  - `:has()` only appears inside `@supports selector(:has(*))` or in a rule listed as cosmetic below (a sibling
 *    selector carries the same state for old engines).
 */
import { describe, expect, it } from 'vitest';

const sheets = import.meta.glob('./*.css', { query: '?raw', import: 'default', eager: true }) as Record<string, string>;
const files = Object.keys(sheets)
  .map((path) => path.replace('./', ''))
  .filter((name) => !name.startsWith('spreadsheet'));
const source = (file: string): string => sheets[`./${file}`];
/** pre-existing desktop-only grid tweak (style bar) and the checked-state highlights with sibling fallbacks */
const COSMETIC_HAS = ['.sb-field-grid:has(', '.hop-d2d-theme:has(', '.hop-sp-layout:has(', '.hop-sex-format:has('];

function stripComments(css: string): string {
  return css.replace(/\/\*[\s\S]*?\*\//g, (m) => m.replace(/[^\n]/g, ' '));
}

/** line numbers (1-based) that sit inside an `@supports (...)` block whose condition contains `needle` */
function supportsLines(css: string, needle: string): Set<number> {
  const lines = new Set<number>();
  const re = /@supports[^{]*\{/g;
  for (let m = re.exec(css); m; m = re.exec(css)) {
    if (!m[0].includes(needle)) continue;
    let depth = 1;
    let i = m.index + m[0].length;
    for (; i < css.length && depth > 0; i += 1) {
      if (css[i] === '{') depth += 1;
      else if (css[i] === '}') depth -= 1;
    }
    const first = css.slice(0, m.index).split('\n').length;
    const last = css.slice(0, i).split('\n').length;
    for (let n = first; n <= last; n += 1) lines.add(n);
  }
  return lines;
}

describe('stylesheet compatibility with older Android WebViews', () => {
  it('scans the HOP stylesheets', () => {
    expect(files.length).toBeGreaterThan(20);
  });

  for (const file of files) {
    it(`${file}: color-mix() has a fallback`, () => {
      const css = stripComments(source(file));
      const guarded = supportsLines(css, 'color-mix');
      const problems: string[] = [];
      css.split('\n').forEach((line, index) => {
        const re = /(?<![\w-])((?:--)?[a-z][a-z-]*)\s*:\s*[^;{}]*color-mix\(/g;
        for (let m = re.exec(line); m; m = re.exec(line)) {
          const prop = m[1];
          if (prop.startsWith('--')) {
            if (!guarded.has(index + 1)) problems.push(`${index + 1}: custom property ${prop} outside @supports`);
            continue;
          }
          const before = line.slice(0, m.index);
          const prev = index > 0 ? css.split('\n')[index - 1] : '';
          const fallback = new RegExp(`(^|[\\s;{])${prop}\\s*:(?![^;]*color-mix)`);
          if (!guarded.has(index + 1) && !fallback.test(before) && !fallback.test(prev)) problems.push(`${index + 1}: ${prop}`);
        }
      });
      expect(problems).toEqual([]);
    });

    it(`${file}: :has() is guarded or cosmetic`, () => {
      const css = stripComments(source(file));
      const guarded = supportsLines(css, ':has(');
      const problems: string[] = [];
      css.split('\n').forEach((line, index) => {
        if (!line.includes(':has(') || guarded.has(index + 1)) return;
        if (COSMETIC_HAS.some((allowed) => line.includes(allowed))) return;
        problems.push(`${index + 1}: ${line.trim().slice(0, 80)}`);
      });
      expect(problems).toEqual([]);
    });
  }
});
