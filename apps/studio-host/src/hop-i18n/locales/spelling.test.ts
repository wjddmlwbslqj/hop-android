import { describe, expect, it } from 'vitest';
import hopKo from './ko';

// cq-03: one spelling for one feature. The base catalog says '소리 내어 읽기' (standard spacing); no catalog may
// show the unspaced '소리내어'.
type FeatureModule = { ko: Record<string, string> };

const features = import.meta.glob<FeatureModule>('./features/*.ts', { eager: true });

describe('Korean UI spelling', () => {
  it("never shows '소리내어' (base and feature catalogs)", () => {
    const offenders: string[] = [];
    const scan = (source: string, catalog: Record<string, string>) => {
      for (const [key, value] of Object.entries(catalog)) if (value.includes('소리내어')) offenders.push(`${source}:${key}`);
    };
    scan('ko.ts', hopKo as unknown as Record<string, string>);
    for (const [path, module] of Object.entries(features)) scan(path, module.ko);
    expect(offenders).toEqual([]);
  });
});
