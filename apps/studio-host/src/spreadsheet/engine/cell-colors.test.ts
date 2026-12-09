import { describe, expect, it } from 'vitest';
import { readTextFile } from '../../test-support/read-text-file';
import { parseCssRules, resolveToken, toHex6 } from '../../test-support/css-tokens';
import { SHEET_DARK_SURFACE, resolveBorderColor, resolveCellColors } from './cell-colors';
import { contrastRatio, INK_DARK, INK_LIGHT } from './contrast';

describe('resolveCellColors', () => {
  it('leaves a plain cell to the theme tokens', () => {
    expect(resolveCellColors({ dark: false })).toEqual({});
    expect(resolveCellColors({ dark: true })).toEqual({});
  });

  it('gives a filled cell without text color a readable ink (light and dark theme alike)', () => {
    for (const dark of [false, true]) {
      expect(resolveCellColors({ bg: '#fef08a', dark })).toEqual({ bg: '#fef08a', color: INK_DARK });
      expect(resolveCellColors({ bg: '#107c41', dark })).toEqual({ bg: '#107c41', color: INK_LIGHT });
    }
  });

  it('never recolors an authored pair', () => {
    expect(resolveCellColors({ bg: '#fef08a', color: '#ffffff', dark: true })).toEqual({ bg: '#fef08a', color: '#ffffff' });
    expect(resolveCellColors({ bg: '#107c41', color: '#000000', dark: false })).toEqual({ bg: '#107c41', color: '#000000' });
  });

  it('keeps an authored text color untouched in the light theme', () => {
    expect(resolveCellColors({ color: '#111827', dark: false })).toEqual({ color: '#111827' });
    expect(resolveCellColors({ color: '#ffffff', dark: false })).toEqual({ color: '#ffffff' });
  });

  it('lifts authored dark ink on the dark surface so it stays readable, keeping bright colors as they are', () => {
    const lifted = resolveCellColors({ color: '#111827', dark: true }).color!;
    expect(contrastRatio(lifted, SHEET_DARK_SURFACE) ?? 0).toBeGreaterThanOrEqual(4.5);
    expect(resolveCellColors({ color: '#ffd166', dark: true })).toEqual({ color: '#ffd166' });
  });

  it('treats the number-format hint like an authored color, but yields to an unreadable fill', () => {
    expect(resolveCellColors({ hint: '#dc2626', dark: false })).toEqual({ color: '#dc2626' });
    expect(resolveCellColors({ hint: '#dc2626', bg: '#fef2f2', dark: false })).toEqual({ bg: '#fef2f2', color: '#dc2626' });
    // red on a red fill: the hint would vanish, so the cell falls back to the readable ink
    expect(resolveCellColors({ hint: '#dc2626', bg: '#dc2626', dark: false }).color).toBe(INK_LIGHT);
    // an authored color wins over the hint
    expect(resolveCellColors({ color: '#2563eb', hint: '#dc2626', dark: false })).toEqual({ color: '#2563eb' });
  });

  it('is deterministic and does not depend on the dark flag for filled cells', () => {
    const a = resolveCellColors({ bg: '#e8f5e9', dark: false });
    const b = resolveCellColors({ bg: '#e8f5e9', dark: true });
    expect(a).toEqual(b);
  });
});

describe('resolveBorderColor', () => {
  it('keeps borders as authored in the light theme', () => {
    expect(resolveBorderColor('#334155', '#334155', false)).toBe('#334155');
    expect(resolveBorderColor(undefined, '#334155', false)).toBe('#334155');
  });

  it('lifts the default slate border on the dark surface until it is visible', () => {
    const border = resolveBorderColor(undefined, '#334155', true);
    expect(contrastRatio(border, SHEET_DARK_SURFACE) ?? 0).toBeGreaterThanOrEqual(3);
  });
});

const sheetViewModesCss = readTextFile(new URL('../../styles/sheet-view-modes.css', import.meta.url));

describe('sheet-view-modes.css', () => {
  it('computes grid colors against the dark surface the shared workspace dark scope resolves to', () => {
    const tokens = parseCssRules(readTextFile(new URL('../../styles/hop-tokens.css', import.meta.url)));
    const scope = { html: new Set([':root']), workspace: new Set(['[data-view-dark="true"]']) };
    expect(toHex6(resolveToken(tokens, scope, '--ui-surface'))).toBe(SHEET_DARK_SURFACE);
    expect(sheetViewModesCss).not.toMatch(/--ui-surface\s*:/);
  });

  it('is scoped to the sheet root (never leaks onto the document UI)', () => {
    const css = sheetViewModesCss.replace(/\/\*[\s\S]*?\*\//g, '');
    const selectors = [...css.matchAll(/([^{}]+)\{[^{}]*\}/g)]
      .flatMap((match) => match[1].split(','))
      .map((selector) => selector.trim())
      .filter((selector) => selector && !selector.startsWith('@'));
    expect(selectors.length).toBeGreaterThan(10);
    for (const selector of selectors) {
      expect(selector, selector).toMatch(/\.hop-sh-|#studio-root\[data-sheet-focus="true"\] #(menu-bar|hop-doc-tabs)/);
    }
  });
});
