import { describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { t } from '../hop-i18n';
import { ACTION_CATEGORY_KEYS, ACTION_NEED_REASON_KEYS } from '../host/wordcraft/tell-me-modes';
import { SLIDE_COMMANDS, SLIDE_COMMAND_IDS, isSlideCommandId } from './slide-command-ids';
import { SLIDE_ACTION_ROWS, buildSlideActionDefs } from './slide-tell-me-actions';

const HANGUL = /[가-힣]/;
const LATIN = /[a-z]{3}/i;

describe('slide Tell Me actions: completeness', () => {
  it('has a row for every SLIDE_COMMANDS id (add one row per new id)', () => {
    const missing = SLIDE_COMMAND_IDS.filter((id) => !SLIDE_ACTION_ROWS[id]);
    expect(missing, `add a row in presentation/slide-tell-me-actions.ts for: ${missing.join(', ')}`).toEqual([]);
  });

  it('has no row for an id that no longer exists', () => {
    const stale = Object.keys(SLIDE_ACTION_ROWS).filter((id) => !isSlideCommandId(id));
    expect(stale).toEqual([]);
  });

  it('builds one action per id, in the order of SLIDE_COMMANDS, without duplicates, labelled by the spec', () => {
    const defs = buildSlideActionDefs();
    expect(defs.map((def) => def.id)).toEqual([...SLIDE_COMMAND_IDS]);
    expect(new Set(defs.map((def) => def.id)).size).toBe(defs.length);
    for (const spec of SLIDE_COMMANDS) expect(defs.find((def) => def.id === spec.id)?.labelKey).toBe(spec.labelKey);
  });

  it.each(['ko', 'en'] as const)('every label is translated in %s and every row has ko + en keywords', (locale) => {
    setLocale(locale);
    const problems: string[] = [];
    for (const def of buildSlideActionDefs()) {
      const label = t(def.labelKey);
      if (!label || label === def.labelKey) problems.push(`${def.id}: label key ${def.labelKey} has no ${locale} text`);
      if (!HANGUL.test(def.keywords)) problems.push(`${def.id}: keywords lack Korean words`);
      if (!LATIN.test(def.keywords)) problems.push(`${def.id}: keywords lack English words`);
      if (!(def.category in ACTION_CATEGORY_KEYS)) problems.push(`${def.id}: unknown category ${def.category}`);
      if (def.needs && !(def.needs in ACTION_NEED_REASON_KEYS)) problems.push(`${def.id}: unknown need ${def.needs}`);
      if (/WordCraft|DeckCraft|GridCraft|ShowCraft/i.test(`${label} ${def.keywords}`)) problems.push(`${def.id}: external product name`);
    }
    expect(problems).toEqual([]);
  });

  it('labels are unique inside the palette, so two rows never read the same', () => {
    setLocale('en');
    const labels = buildSlideActionDefs().map((def) => t(def.labelKey));
    const duplicates = labels.filter((label, index) => labels.indexOf(label) !== index);
    expect(duplicates).toEqual([]);
  });

  it('declares the selection / deck preconditions', () => {
    const needs = Object.fromEntries(buildSlideActionDefs().map((def) => [def.id, def.needs]));
    expect(needs['slide:delete-object']).toBe('object');
    expect(needs['slide:bold']).toBe('text-object');
    expect(needs['slide:delete']).toBe('many-slides');
    expect(needs['slide:next']).toBe('next-slide');
    expect(needs['slide:previous']).toBe('prev-slide');
    expect(needs['slide:stop-read-aloud']).toBe('reading');
    // work from a fresh start
    for (const id of ['slide:new', 'slide:start-show', 'slide:find', 'slide:outline', 'slide:insert-table', 'slide:insert-chart', 'slide:export-pptx']) {
      expect(needs[id], id).toBeUndefined();
    }
  });
});
