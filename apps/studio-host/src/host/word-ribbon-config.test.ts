import { describe, expect, it } from 'vitest';
import upstreamEn from '@upstream/i18n/locales/en';
import upstreamKo from '@upstream/i18n/locales/ko';
import hopEn from '../hop-i18n/locales/en';
import hopKo from '../hop-i18n/locales/ko';
import {
  WORD_ALIGN_COMMANDS,
  WORD_ARRANGE_COMMANDS,
  WORD_CHAR_STYLE_COMMANDS,
  WORD_CLIPBOARD_COMMANDS,
  WORD_EDITING_COMMANDS,
  WORD_INSERT_COMMANDS,
  WORD_MARGIN_PRESETS,
  WORD_PARA_LIST_COMMANDS,
  WORD_QUICK_STYLES,
  WORD_REVIEW_COMMANDS,
  WORD_TAB_DEFS,
  WORD_VIEW_COMMANDS,
  type WordRibbonCommandDef,
} from './word-ribbon-config';

const RIBBON_COMMAND_LISTS: Record<string, readonly WordRibbonCommandDef[]> = {
  clipboard: WORD_CLIPBOARD_COMMANDS,
  charStyle: WORD_CHAR_STYLE_COMMANDS,
  align: WORD_ALIGN_COMMANDS,
  paraList: WORD_PARA_LIST_COMMANDS,
  editing: WORD_EDITING_COMMANDS,
  insert: WORD_INSERT_COMMANDS,
  arrange: WORD_ARRANGE_COMMANDS,
  review: WORD_REVIEW_COMMANDS,
  view: WORD_VIEW_COMMANDS,
};

const koKeys = new Set([...Object.keys(upstreamKo), ...Object.keys(hopKo)]);
const enKeys = new Set([...Object.keys(upstreamEn), ...Object.keys(hopEn)]);
const cmds = (list: readonly WordRibbonCommandDef[]) => list.map((def) => def.cmd);

describe('Word ribbon configuration invariants', () => {
  it.each(Object.entries(RIBBON_COMMAND_LISTS))('%s: well-formed ids, no duplicates, an icon for every button', (_name, list) => {
    for (const def of list) {
      expect(def.cmd, def.cmd).toMatch(/^[a-z]+:[a-z]+(-[a-z]+)*$/);
      expect(def.iconText?.length ?? 0, `${def.cmd} icon`).toBeGreaterThan(0);
    }
    expect(new Set(cmds(list)).size).toBe(list.length);
  });

  it('every ribbon label, tab label, style chip and margin button is translated in Korean and English', () => {
    const keys = [
      ...Object.values(RIBBON_COMMAND_LISTS).flat().map((def) => def.labelKey),
      ...WORD_TAB_DEFS.map((def) => def.labelKey),
      ...WORD_QUICK_STYLES.map((def) => def.labelKey),
      ...WORD_MARGIN_PRESETS.map((def) => def.labelKey),
    ];
    expect(keys.filter((key) => !koKeys.has(key))).toEqual([]);
    expect(keys.filter((key) => !enKeys.has(key))).toEqual([]);
  });

  it('declares the tabs in Word order', () => {
    expect(WORD_TAB_DEFS.map((def) => def.id)).toEqual(['home', 'insert', 'layout', 'review', 'view']);
  });

  it('only state buttons name a state, and each state is bound to exactly one button', () => {
    const states = [...WORD_CHAR_STYLE_COMMANDS, ...WORD_ALIGN_COMMANDS].flatMap((def) => (def.activeWhen ? [def.activeWhen] : []));
    expect(new Set(states).size).toBe(states.length);
    expect([...states].sort()).toEqual(['bold', 'center', 'italic', 'justify', 'left', 'right', 'strikethrough', 'underline']);
  });
});

describe('Hangul parity additions to the ribbon', () => {
  it('the clipboard group offers Format Painter after the basic clipboard commands', () => {
    expect(cmds(WORD_CLIPBOARD_COMMANDS)).toEqual([
      'edit:undo', 'edit:redo', 'edit:cut', 'edit:copy', 'edit:paste', 'edit:format-copy',
    ]);
    expect(WORD_CLIPBOARD_COMMANDS.at(-1)?.labelKey).toBe('command.edit.formatCopy.label');
  });

  it('the view tab has the paragraph/formatting marks, and Slides right after Sheets', () => {
    const view = cmds(WORD_VIEW_COMMANDS);
    expect(view).toEqual(expect.arrayContaining(['view:para-mark', 'view:ctrl-mark', 'view:presentation']));
    expect(view.indexOf('view:presentation')).toBe(view.indexOf('view:spreadsheet') + 1);
    expect(WORD_VIEW_COMMANDS.find((def) => def.cmd === 'view:presentation')?.labelKey).toBe('hop.appSwitcher.slides');
    expect(WORD_VIEW_COMMANDS.find((def) => def.cmd === 'view:spreadsheet')?.labelKey).toBe('hop.appSwitcher.sheet');
  });

  it('keeps everything the ribbon offered before (nothing was deleted)', () => {
    const view = cmds(WORD_VIEW_COMMANDS);
    for (const cmd of [
      'view:page-panel', 'view:headings-panel', 'view:selection-pane', 'view:slide-sorter', 'view:slideshow',
      'design:themes', 'view:grid-guides', 'view:dark-pages', 'view:focus-mode', 'view:zoom-fit-width',
      'view:zoom-fit-page', 'view:zoom-in', 'view:zoom-out', 'file:export-pdf', 'file:export-images',
      'file:print', 'view:spreadsheet',
    ]) {
      expect(view, cmd).toContain(cmd);
    }
    expect(cmds(WORD_CLIPBOARD_COMMANDS).slice(0, 5)).toEqual(['edit:undo', 'edit:redo', 'edit:cut', 'edit:copy', 'edit:paste']);
  });

  it('offers the side-canvas diagram/chart insert and edit buttons exactly once', () => {
    const insertCmds = cmds(WORD_INSERT_COMMANDS);
    expect(insertCmds.filter((cmd) => /chart|diagram|graphic/.test(cmd))).toEqual([
      'insert:diagram',
      'insert:chart',
      'insert:graphic-edit',
    ]);
  });
});

describe('quick styles and margin presets (shared with the Hangul toolbar)', () => {
  it('headings shrink from level 1 to 3, all stay larger than Normal, and only Normal is not bold', () => {
    const [normal, h1, h2, h3] = WORD_QUICK_STYLES;
    expect(normal.bold).toBe(false);
    expect([h1, h2, h3].every((style) => style.bold)).toBe(true);
    expect(h1.fontSizeHu).toBeGreaterThan(h2.fontSizeHu);
    expect(h2.fontSizeHu).toBeGreaterThan(h3.fontSizeHu);
    expect(h3.fontSizeHu).toBeGreaterThan(normal.fontSizeHu);
  });

  it('every colour is a 6-digit hex and every size is a whole HWPUNIT value', () => {
    for (const style of WORD_QUICK_STYLES) {
      expect(style.textColor).toMatch(/^#[0-9A-Fa-f]{6}$/);
      expect(Number.isInteger(style.fontSizeHu)).toBe(true);
    }
    for (const preset of WORD_MARGIN_PRESETS) {
      expect(Number.isInteger(preset.topBottomHu) && Number.isInteger(preset.leftRightHu)).toBe(true);
      expect(preset.topBottomHu).toBeGreaterThan(0);
      expect(preset.leftRightHu).toBeGreaterThan(0);
    }
  });
});
