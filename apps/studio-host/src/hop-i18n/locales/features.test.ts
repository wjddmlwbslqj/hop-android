import { describe, expect, it } from 'vitest';
import hopKo from './ko';
import hopEn from './en';

// 기능별 카탈로그 규칙: 파일 이름이 키 접두어를 정하고, 어떤 키도 두 곳에 정의되지 않는다.

type FeatureModule = { ko: Record<string, string>; en: Record<string, string> };

const features = import.meta.glob<FeatureModule>('./features/*.ts', { eager: true });
const baseSources = import.meta.glob('./{ko,en}.ts', { query: '?raw', import: 'default', eager: true }) as Record<string, string>;

function prefixFor(path: string): string {
  const name = path.replace('./features/', '').replace(/\.ts$/, '');
  const camel = name.replace(/-([a-z0-9])/g, (_, c: string) => c.toUpperCase());
  return `hop.${camel}.`;
}

function baseKeys(source: string): string[] {
  return [...source.matchAll(/^\s*"(hop\.[^"]+)":/gm)].map((match) => match[1]);
}

describe('feature catalogs', () => {
  it('keeps ko and en keys identical in each feature file', () => {
    for (const [path, module] of Object.entries(features)) {
      expect(Object.keys(module.en).sort(), path).toEqual(Object.keys(module.ko).sort());
    }
  });

  it('only defines keys under the prefix derived from the file name', () => {
    for (const [path, module] of Object.entries(features)) {
      const prefix = prefixFor(path);
      const stray = Object.keys(module.ko).filter((key) => !key.startsWith(prefix));
      expect(stray, `${path} must use ${prefix}*`).toEqual([]);
    }
  });

  it('never defines a key twice across the base catalogs and feature files', () => {
    const seen = new Map<string, string>();
    const duplicates: string[] = [];
    const record = (key: string, owner: string) => {
      const previous = seen.get(key);
      if (previous) duplicates.push(`${key}: ${previous} / ${owner}`);
      else seen.set(key, owner);
    };
    for (const [path, source] of Object.entries(baseSources)) {
      if (path.endsWith('/ko.ts')) baseKeys(source).forEach((key) => record(key, 'base'));
    }
    for (const [path, module] of Object.entries(features)) {
      Object.keys(module.ko).forEach((key) => record(key, path));
    }
    expect(duplicates).toEqual([]);
  });

  it('exposes feature keys through the merged catalogs', () => {
    for (const module of Object.values(features)) {
      for (const [key, value] of Object.entries(module.ko)) expect(hopKo[key as keyof typeof hopKo]).toBe(value);
      for (const [key, value] of Object.entries(module.en)) expect(hopEn[key as keyof typeof hopEn]).toBe(value);
    }
  });
});
