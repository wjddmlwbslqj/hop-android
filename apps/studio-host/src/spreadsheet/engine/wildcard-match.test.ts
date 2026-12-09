import { describe, expect, it } from 'vitest';
import { compileWildcard, hasWildcardSyntax, wildcardMatches, wildcardTest } from './wildcard-match';

describe('wildcard matcher', () => {
  it('detects wildcard syntax only for * ? and tilde escapes', () => {
    expect(hasWildcardSyntax('abc')).toBe(false);
    expect(hasWildcardSyntax('a*')).toBe(true);
    expect(hasWildcardSyntax('a?')).toBe(true);
    expect(hasWildcardSyntax('a~*')).toBe(true);
    expect(hasWildcardSyntax('a~b')).toBe(false);
  });

  it('matches runs, single characters and literal escapes', () => {
    const test = (pattern: string, text: string) => wildcardTest(compileWildcard(pattern)!, text);
    expect(test('a*', 'Apple')).toBe(true);
    expect(test('*e', 'Apple')).toBe(true);
    expect(test('*pp*', 'Apple')).toBe(true);
    expect(test('a?ple', 'apple')).toBe(true);
    expect(test('a?ple', 'aple')).toBe(false);
    expect(test('*', '')).toBe(true);
    expect(test('?', '')).toBe(false);
    expect(test('a*b*c', 'aXXbYYc')).toBe(true);
    expect(test('a*b*c', 'aXXbYY')).toBe(false);
    expect(test('~*', '*')).toBe(true);
    expect(test('~*', 'a')).toBe(false);
    expect(test('a~?c', 'a?c')).toBe(true);
    expect(test('a~~c', 'a~c')).toBe(true);
  });

  it('is case-insensitive, handles Hangul and counts an astral character as one', () => {
    expect(wildcardMatches('한*', '한글 문서')).toBe(true);
    expect(wildcardMatches('?글', '한글')).toBe(true);
    expect(wildcardMatches('A?', 'a😀')).toBe(true);
    expect(wildcardMatches('A?', 'a😀😀')).toBe(false);
    expect(wildcardMatches('ÄB*', 'äbc')).toBe(true);
  });

  it('refuses patterns longer than 255 characters instead of matching them', () => {
    const long = `${'a'.repeat(300)}*`;
    expect(compileWildcard(long)).toBeNull();
    expect(wildcardMatches(long, 'a'.repeat(301))).toBe(false);
  });

  it('stays fast on patterns that make a backtracking regular expression explode', () => {
    const hostile = `${'a*'.repeat(120)}b`;
    const text = 'a'.repeat(20_000);
    const started = performance.now();
    expect(wildcardMatches(hostile, text)).toBe(false);
    expect(wildcardMatches(`${'*a'.repeat(100)}*`, `${text}b`)).toBe(true);
    expect(performance.now() - started).toBeLessThan(1500);
  });
});
