import { describe, expect, it } from 'vitest';
import { CHART_PALETTE, chartPaletteColor } from '../charts/chart-palette';
import { HOP_APP_ACCENT, TABLE_HEADER_STYLE } from '../core/hop-brand-colors';
import { contrastRatio } from '../spreadsheet/engine/contrast';
import { parseCssRules, resolveToken, toHex6, type CssRule, type TokenScope } from '../test-support/css-tokens';
import { listFilesRecursive, readTextFile } from '../test-support/read-text-file';

/*
 * The token layer (styles/hop-tokens.css) is the contract of the three workspace chromes. This test reads the
 * stylesheets from disk, evaluates the tokens for the light theme, the app dark theme and the per-workspace
 * dark scope, and checks WCAG contrast of every text/surface pair the chromes rely on. It also pins the CSS
 * mirrors of the TypeScript colour constants and keeps legacy third-party brand colours out of the source.
 */

const HOP_CSS = readTextFile(new URL('./hop-tokens.css', import.meta.url));
const UPSTREAM_BASE_CSS = readTextFile(new URL('../../../../third_party/rhwp/rhwp-studio/src/styles/base.css', import.meta.url));

// Import order of style.css: hop-tokens.css first, then upstream base.css.
const hopRules = parseCssRules(HOP_CSS);
const baseRules = parseCssRules(UPSTREAM_BASE_CSS).map((rule) => ({ ...rule, order: rule.order + hopRules.length }));
const rules: CssRule[] = [...hopRules, ...baseRules];

const LIGHT_HTML = [':root'];
const DARK_HTML = [':root', ':root[data-theme-effective="dark"]', 'html[data-theme-effective="dark"]'];
const WORKSPACE = ['[data-view-dark="true"]'];

const scopes: Array<{ name: string; dark: boolean; scope: TokenScope }> = [
  { name: 'light', dark: false, scope: { html: new Set(LIGHT_HTML) } },
  { name: 'app dark theme', dark: true, scope: { html: new Set(DARK_HTML) } },
  { name: 'workspace dark on a light app', dark: true, scope: { html: new Set(LIGHT_HTML), workspace: new Set(WORKSPACE) } },
  { name: 'workspace dark on a dark app', dark: true, scope: { html: new Set(DARK_HTML), workspace: new Set(WORKSPACE) } },
];

function token(scope: TokenScope, name: string): string {
  const value = resolveToken(rules, scope, name);
  expect(value, `${name} must resolve`).toBeTruthy();
  return value as string;
}

function ratio(scope: TokenScope, fg: string, bg: string): number {
  const a = token(scope, fg);
  const b = token(scope, bg);
  const result = contrastRatio(a, b);
  expect(result, `${fg} (${a}) on ${bg} (${b}) must be a parsable pair`).not.toBeNull();
  return result as number;
}

const SURFACES = ['--hop-surface', '--hop-surface-raised', '--hop-surface-muted'];
const ACCENTS = ['--hop-doc-accent', '--hop-sheet-accent', '--hop-slide-accent'];

describe('hop-tokens.css: contrast (WCAG AA)', () => {
  for (const { name, scope } of scopes) {
    describe(name, () => {
      it('primary text reads on every surface (>= 7:1)', () => {
        for (const surface of SURFACES) expect(ratio(scope, '--hop-text', surface), surface).toBeGreaterThanOrEqual(7);
      });

      it('secondary and muted text read on every surface (>= 4.5:1)', () => {
        for (const surface of SURFACES) {
          expect(ratio(scope, '--hop-text-secondary', surface), `secondary on ${surface}`).toBeGreaterThanOrEqual(4.5);
          expect(ratio(scope, '--hop-text-muted', surface), `muted on ${surface}`).toBeGreaterThanOrEqual(4.5);
        }
      });

      it('accent ink (text, ring, border) reads on the base and muted surfaces (>= 4.5:1)', () => {
        for (const accent of ACCENTS) {
          expect(ratio(scope, accent, '--hop-surface'), `${accent} on surface`).toBeGreaterThanOrEqual(4.5);
          expect(ratio(scope, accent, '--hop-surface-muted'), `${accent} on muted`).toBeGreaterThanOrEqual(4.5);
        }
      });

      it('white text on a filled accent reads (>= 4.5:1)', () => {
        for (const accent of ACCENTS) expect(ratio(scope, '--hop-on-accent', `${accent}-solid`), accent).toBeGreaterThanOrEqual(4.5);
      });

      it('the document accent fill (--hop-accent) is the document solid accent', () => {
        expect(token(scope, '--hop-accent')).toBe(token(scope, '--hop-doc-accent-solid'));
      });

      it('focus ring and status inks are visible on the base surface', () => {
        expect(ratio(scope, '--hop-focus-ring', '--hop-surface'), 'focus ring').toBeGreaterThanOrEqual(3);
        expect(ratio(scope, '--hop-danger', '--hop-surface'), 'danger').toBeGreaterThanOrEqual(4.5);
        expect(ratio(scope, '--hop-warn', '--hop-surface'), 'warn').toBeGreaterThanOrEqual(4.5);
      });

      it('the table header text reads on its background (>= 7:1)', () => {
        expect(ratio(scope, '--hop-table-header-text', '--hop-table-header-bg')).toBeGreaterThanOrEqual(7);
      });
    });
  }

  it('chart series colours stay visible on the white chart frame (>= 3:1 graphics contrast)', () => {
    for (const color of CHART_PALETTE) expect(contrastRatio(color, '#ffffff'), color).toBeGreaterThanOrEqual(3);
  });

  it('white text on the TypeScript accents (document, sheet, slide) reads (>= 4.5:1)', () => {
    for (const color of Object.values(HOP_APP_ACCENT)) expect(contrastRatio('#ffffff', color), color).toBeGreaterThanOrEqual(4.5);
  });
});

describe('hop-tokens.css: dark scopes follow the app dark theme', () => {
  it('the workspace dark neutrals are exactly the upstream dark values', () => {
    const upstreamDark = new Map<string, string>();
    for (const rule of parseCssRules(UPSTREAM_BASE_CSS)) {
      if (!rule.selectors.includes(':root[data-theme-effective="dark"]')) continue;
      for (const d of rule.declarations) upstreamDark.set(d.name, d.value);
    }
    const workspace = hopRules.find((rule) => rule.selectors.includes('[data-view-dark="true"]') && rule.declarations.some((d) => d.name === '--ui-surface'));
    expect(workspace, 'workspace dark block').toBeTruthy();
    const neutrals = (workspace as CssRule).declarations.filter((d) => d.name.startsWith('--ui-') || d.name === '--focus-ring');
    expect(neutrals.length).toBeGreaterThan(15);
    for (const d of neutrals) expect(upstreamDark.get(d.name), d.name).toBe(d.value);
  });

  it('the dark accents share one definition for the app theme and the workspace scope', () => {
    const shared = hopRules.find((rule) => rule.selectors.includes('html[data-theme-effective="dark"]'));
    expect(shared?.selectors).toContain('[data-view-dark="true"]');
  });

  it('the neutral aliases are re-declared inside the workspace scope (so they follow its --ui-* values)', () => {
    const alias = hopRules.find((rule) => rule.declarations.some((d) => d.name === '--hop-surface'));
    expect(alias?.selectors).toEqual([':root', '[data-view-dark="true"]']);
  });
});

describe('hop-tokens.css: mirrors of the TypeScript constants', () => {
  const light: TokenScope = { html: new Set(LIGHT_HTML) };

  it('--hop-chart-N is CHART_PALETTE[N-1]', () => {
    CHART_PALETTE.forEach((color, i) => expect(toHex6(token(light, `--hop-chart-${i + 1}`)), `--hop-chart-${i + 1}`).toBe(color.toLowerCase()));
    expect(CHART_PALETTE).toHaveLength(6);
  });

  it('the light accents are HOP_APP_ACCENT and the table header is TABLE_HEADER_STYLE', () => {
    expect(toHex6(token(light, '--hop-doc-accent'))).toBe(HOP_APP_ACCENT.document.toLowerCase());
    expect(toHex6(token(light, '--hop-sheet-accent'))).toBe(HOP_APP_ACCENT.sheet.toLowerCase());
    expect(toHex6(token(light, '--hop-slide-accent'))).toBe(HOP_APP_ACCENT.slide.toLowerCase());
    expect(toHex6(token(light, '--hop-table-header-bg'))).toBe(TABLE_HEADER_STYLE.bg.toLowerCase());
    expect(toHex6(token(light, '--hop-table-header-text'))).toBe(TABLE_HEADER_STYLE.text.toLowerCase());
  });

  it('the palette helper wraps and tolerates odd indexes', () => {
    expect(chartPaletteColor(0)).toBe(CHART_PALETTE[0]);
    expect(chartPaletteColor(6)).toBe(CHART_PALETTE[0]);
    expect(chartPaletteColor(-1)).toBe(CHART_PALETTE[5]);
    expect(chartPaletteColor(2.9)).toBe(CHART_PALETTE[2]);
    expect(chartPaletteColor(Number.NaN)).toBe(CHART_PALETTE[0]);
  });
});

describe('stylesheets only use tokens that exist', () => {
  const styleDir = new URL('./', import.meta.url);
  const sheets = listFilesRecursive(styleDir, ['.css']).map((url) => ({ file: url.pathname.split('/').pop() as string, css: readTextFile(url) }));
  const defined = new Set<string>();
  for (const { css } of sheets) for (const m of css.matchAll(/(--hop-[\w-]+)\s*:/g)) defined.add(m[1]);
  // Custom properties that scripts set inline (`style.setProperty('--hop-x', ...)`) are declared by their code.
  const scripts = listFilesRecursive(new URL('../', import.meta.url), ['.ts']).filter((url) => !url.pathname.endsWith('.test.ts'));
  for (const url of scripts) for (const m of readTextFile(url).matchAll(/['"`](--hop-[\w-]+)['"`]/g)) defined.add(m[1]);

  it('every var(--hop-*) has a declaration somewhere', () => {
    const dangling: string[] = [];
    for (const { file, css } of sheets) {
      for (const m of css.matchAll(/var\(\s*(--hop-[\w-]+)/g)) if (!defined.has(m[1])) dangling.push(`${file}: ${m[1]}`);
    }
    expect(dangling).toEqual([]);
  });

  it('hop-tokens.css is the first import of style.css', () => {
    const style = readTextFile(new URL('../style.css', import.meta.url));
    expect(style.trimStart().startsWith("@import './styles/hop-tokens.css';")).toBe(true);
  });
});

describe('legacy third-party brand colours are gone from the source', () => {
  const BANNED_HEX = /#(?:d24726|107c41|2b579a|4472c4|185abd|e8f5e9|0f5132)\b/i;
  const OWN_FILES = new Set(['chart-palette.ts', 'hop-brand-colors.ts']);
  const sourceDir = new URL('../', import.meta.url);
  const sources = listFilesRecursive(sourceDir, ['.ts', '.css'])
    .filter((url) => !url.pathname.endsWith('.test.ts'))
    .map((url) => ({ file: url.pathname.slice(sourceDir.pathname.length), css: readTextFile(url) }));

  it('has no Office brand hex in non-test source or stylesheets', () => {
    const hits = sources.filter(({ css }) => BANNED_HEX.test(css)).map(({ file }) => file);
    expect(hits).toEqual([]);
  });

  it('keeps exactly one copy of the default chart palette (chart-palette.ts)', () => {
    const [a, b, c] = CHART_PALETTE;
    const copy = new RegExp(`['"]${a}['"]\\s*,\\s*['"]${b}['"]\\s*,\\s*['"]${c}['"]`, 'i');
    const hits = sources.filter(({ file, css }) => !OWN_FILES.has(file.split('/').pop() as string) && copy.test(css)).map(({ file }) => file);
    expect(hits).toEqual([]);
  });

  it('does not keep the former Office-colour palette list anywhere', () => {
    const legacy = /['"]#d24726['"]\s*,\s*['"]#2563eb['"]/i;
    expect(sources.filter(({ css }) => legacy.test(css)).map(({ file }) => file)).toEqual([]);
  });
});
