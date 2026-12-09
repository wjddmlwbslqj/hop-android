import { describe, expect, it, vi } from 'vitest';
import { SLIDE_COMMAND_EVENT, SLIDE_COMMAND_IDS } from '../../presentation/slide-command-ids';
import { SHEET_COMMAND_EVENT, SHEET_COMMAND_IDS } from '../../spreadsheet/sheet-command-ids';
import type { SheetProbeHost } from '../../spreadsheet/sheet-tell-me-probe';
import type { SlideProbeHost } from '../../presentation/slide-tell-me-probe';
import { createModeProviders } from './tell-me-providers';

const sheetHost = {} as SheetProbeHost;
const slideHost = {} as SlideProbeHost;

function setup(hosts: { sheet?: SheetProbeHost | null; slide?: SlideProbeHost | null } = { sheet: sheetHost, slide: slideHost }) {
  const emit = vi.fn();
  const providers = createModeProviders({ getSheetHost: () => hosts.sheet, getSlideHost: () => hosts.slide, emit });
  const byMode = (mode: string) => providers.find((provider) => provider.mode === mode)!;
  return { emit, sheet: byMode('spreadsheet'), slide: byMode('presentation') };
}

describe('Tell Me mode providers', () => {
  it('has one provider per workspace and mirrors the command id lists exactly', () => {
    const { sheet, slide } = setup();
    expect(sheet.listActions().map((def) => def.id)).toEqual([...SHEET_COMMAND_IDS]);
    expect(slide.listActions().map((def) => def.id)).toEqual([...SLIDE_COMMAND_IDS]);
  });

  it('runs a sheet action through the existing sheet command event', () => {
    const { emit, sheet } = setup();
    expect(sheet.run('sheet:sort-asc')).toBe(true);
    expect(emit).toHaveBeenCalledTimes(1);
    expect(emit).toHaveBeenCalledWith(SHEET_COMMAND_EVENT, { id: 'sheet:sort-asc' });
  });

  it('runs a slide action through the existing slide command event', () => {
    const { emit, slide } = setup();
    expect(slide.run('slide:start-show')).toBe(true);
    expect(emit).toHaveBeenCalledWith(SLIDE_COMMAND_EVENT, { id: 'slide:start-show' });
  });

  it('refuses ids of the other workspace, unknown ids and prototype-ish ids without emitting', () => {
    const { emit, sheet, slide } = setup();
    expect(sheet.run('slide:new')).toBe(false);
    expect(slide.run('sheet:find')).toBe(false);
    for (const id of ['', 'sheet:nope', '__proto__', 'constructor', 'edit:undo', 'format:bold']) {
      expect(sheet.run(id), id).toBe(false);
      expect(slide.run(id), id).toBe(false);
    }
    expect(emit).not.toHaveBeenCalled();
  });

  it('does not emit while the workspace host is not mounted yet, and reads the host lazily', () => {
    const hosts: { sheet: SheetProbeHost | null; slide: SlideProbeHost | null } = { sheet: null, slide: null };
    const { emit, sheet, slide } = setup(hosts);
    expect(sheet.run('sheet:find')).toBe(false);
    expect(slide.run('slide:find')).toBe(false);
    expect(emit).not.toHaveBeenCalled();
    hosts.sheet = sheetHost;
    expect(sheet.run('sheet:find')).toBe(true);
    expect(emit).toHaveBeenCalledTimes(1);
  });

  it('hands out a fresh probe per palette opening', () => {
    const { sheet } = setup({ sheet: null, slide: null });
    expect(sheet.createProbe()).not.toBe(sheet.createProbe());
    // no host: every need counts as met
    expect(sheet.createProbe()('data')).toBe(true);
  });
});
