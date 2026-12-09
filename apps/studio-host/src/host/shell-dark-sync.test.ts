import { describe, expect, it } from 'vitest';
import { isShellDark } from './shell-dark-sync';

describe('isShellDark (jr-19)', () => {
  it('follows only the active workspace', () => {
    const both = { spreadsheet: true, presentation: false };
    expect(isShellDark('spreadsheet', both)).toBe(true);
    expect(isShellDark('presentation', both)).toBe(false);
    expect(isShellDark('document', { spreadsheet: true, presentation: true })).toBe(false);
    expect(isShellDark(undefined, both)).toBe(false);
  });
});
