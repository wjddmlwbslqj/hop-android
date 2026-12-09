import { describe, expect, it, vi } from 'vitest';
import type { CommandServices, EditorContext } from '@/upstream/commands';
import { setLocale } from '@/upstream/i18n';
import '../hop-i18n';
import { SHEET_COMMAND_EVENT, SHEET_COMMAND_IDS, isSheetCommandId } from './sheet-command-ids';
import { sheetWorkspaceCommands } from './sheet-send-commands';

function servicesWithBus(emit: (event: string, payload?: unknown) => void): CommandServices {
  return { eventBus: { emit } } as unknown as CommandServices;
}

describe('sheet workspace commands', () => {
  it('only registers ids the sheet host understands', () => {
    for (const command of sheetWorkspaceCommands) {
      expect(command.id.startsWith('sheet:')).toBe(true);
      expect(isSheetCommandId(command.id)).toBe(true);
      expect(SHEET_COMMAND_IDS).toContain(command.id);
    }
  });

  it('offers the four send actions, find / replace, print, statistics and read aloud', () => {
    const ids = sheetWorkspaceCommands.map((command) => command.id);
    expect(ids).toEqual([
      'sheet:find',
      'sheet:replace',
      'sheet:send-table-to-slide',
      'sheet:send-chart-to-slide',
      'sheet:send-table-to-doc',
      'sheet:send-chart-to-doc',
      'sheet:print',
      'sheet:print-selection',
      'sheet:stats',
      'sheet:read-aloud',
      'sheet:stop-read-aloud',
    ]);
  });

  it('are hidden outside the spreadsheet workspace (no #studio-root in node = document mode)', () => {
    for (const command of sheetWorkspaceCommands) {
      expect(command.canExecute?.({} as EditorContext)).toBe(false);
    }
  });

  it('forward the id through the event bus', () => {
    const emit = vi.fn();
    const send = sheetWorkspaceCommands.find((command) => command.id === 'sheet:send-chart-to-doc');
    send?.execute(servicesWithBus(emit), undefined);
    expect(emit).toHaveBeenCalledWith(SHEET_COMMAND_EVENT, { id: 'sheet:send-chart-to-doc' });
  });

  it('label the print commands in both languages', () => {
    const print = sheetWorkspaceCommands.find((command) => command.id === 'sheet:print');
    setLocale('ko');
    expect(print?.label).toBe('시트 인쇄 / PDF로 저장');
    setLocale('en');
    expect(print?.label).toBe('Print sheet / Save as PDF');
    setLocale('ko');
  });

  it('label statistics and read aloud in both languages', () => {
    const byId = (id: string) => sheetWorkspaceCommands.find((command) => command.id === id);
    setLocale('ko');
    expect(byId('sheet:stats')?.label).toBe('시트 통계 보기');
    expect(byId('sheet:read-aloud')?.label).toBe('시트 소리 내어 읽기');
    expect(byId('sheet:stop-read-aloud')?.label).toBe('시트 읽기 멈추기');
    setLocale('en');
    expect(byId('sheet:stats')?.label).toBe('Show sheet statistics');
    expect(byId('sheet:read-aloud')?.label).toBe('Read sheet aloud');
    expect(byId('sheet:stop-read-aloud')?.label).toBe('Stop reading the sheet');
    setLocale('ko');
  });

  it('read their labels lazily so a language switch is honoured', () => {
    const send = sheetWorkspaceCommands.find((command) => command.id === 'sheet:send-table-to-slide');
    setLocale('ko');
    expect(send?.label).toBe('슬라이드로 표 보내기');
    setLocale('en');
    expect(send?.label).toBe('Send table to slide');
    setLocale('ko');
  });
});
