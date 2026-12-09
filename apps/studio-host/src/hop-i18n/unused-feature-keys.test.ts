import { describe, expect, it } from 'vitest';
import { listFilesRecursive, readTextFile } from '../test-support/read-text-file';

/**
 * cq-08: every feature-catalog key must have a production consumer. A key counts as used when its literal
 * appears in a production .ts/.html file, when it is the `.one` plural form of a used key (hop-i18n/plural.ts),
 * or when a production file builds it from a literal prefix (`'hop.x.' + id`, `` `hop.x.${id}` ``).
 */
type FeatureModule = { ko: Record<string, string> };
const features = import.meta.glob<FeatureModule>('./locales/features/*.ts', { eager: true });

const srcRoot = new URL('../', import.meta.url);
const productionText = listFilesRecursive(srcRoot, ['.ts'])
  .filter((file) => !/\.test\.ts$/.test(file.pathname))
  .filter((file) => !file.pathname.includes('/hop-i18n/locales/') && !file.pathname.includes('/test-support/'))
  .map((file) => readTextFile(file))
  .join('\n') + readTextFile(new URL('../../index.html', import.meta.url));

function builtFromPrefix(key: string): boolean {
  const parts = key.split('.');
  for (let i = parts.length - 1; i >= 2; i -= 1) {
    const prefix = `${parts.slice(0, i).join('.')}.`;
    if (productionText.includes(`'${prefix}' +`) || productionText.includes(`\`${prefix}\${`)) return true;
  }
  return false;
}

function isUsed(key: string): boolean {
  const base = key.endsWith('.one') ? key.slice(0, -'.one'.length) : key;
  return productionText.includes(`'${base}'`) || productionText.includes(`"${base}"`) || builtFromPrefix(base);
}

describe('feature catalog keys', () => {
  it('has no keys without a production consumer', () => {
    const unused = Object.values(features).flatMap((module) => Object.keys(module.ko)).filter((key) => !isUsed(key));
    expect(unused).toEqual([]);
  });
});
