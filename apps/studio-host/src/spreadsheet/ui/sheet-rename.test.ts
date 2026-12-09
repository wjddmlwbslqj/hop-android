import { describe, expect, it } from 'vitest';
import { en, ko } from '../../hop-i18n/locales/features/sheet-rename';
import { MAX_SHEET_NAME_LENGTH, validateSheetName, type SheetNameError } from '../engine/sheet-name';
import { createEmptySheet } from '../engine/workbook-model';
import { workbookOf } from '../test-support/grid-fixtures';
import { sheetNameErrorMessage, type RenameTranslate } from './sheet-rename';

const translator = (catalog: Record<string, string>): RenameTranslate => (key, params = {}) =>
  (catalog[key] ?? key).replace(/\{(\w+)\}/g, (_, name: string) => String(params[name] ?? `{${name}}`));

const ALL_ERRORS: SheetNameError[] = ['empty', 'tooLong', 'invalidChars', 'edgeQuote', 'duplicate'];

describe('sheet rename messages (sh-07)', () => {
  it('has a distinct, fully resolved message per rejection reason in ko and en', () => {
    for (const catalog of [ko, en]) {
      const translate = translator(catalog);
      const messages = ALL_ERRORS.map((error) => sheetNameErrorMessage(error, translate));
      expect(new Set(messages).size).toBe(ALL_ERRORS.length);
      for (const message of messages) {
        expect(message).not.toMatch(/hop\.sheetRename|[{}]/);
        expect(message.length).toBeGreaterThan(5);
      }
    }
  });

  it('states the 31-character limit and the forbidden characters', () => {
    expect(sheetNameErrorMessage('tooLong', translator(en))).toContain(String(MAX_SHEET_NAME_LENGTH));
    expect(sheetNameErrorMessage('tooLong', translator(ko))).toContain(String(MAX_SHEET_NAME_LENGTH));
    expect(sheetNameErrorMessage('invalidChars', translator(en))).toContain('[ ] : * ? / \\');
  });

  it('maps what the validator rejects to a message', () => {
    const wb = workbookOf(createEmptySheet('Sales', 'a'), createEmptySheet('Costs', 'b'));
    const cases: Array<[string, SheetNameError]> = [
      ['', 'empty'], ['   ', 'empty'], ['x'.repeat(32), 'tooLong'], ['a:b', 'invalidChars'], ['a/b', 'invalidChars'],
      ["'q", 'edgeQuote'], ['sales', 'duplicate'],
    ];
    for (const [name, expected] of cases) {
      const error = validateSheetName(wb, name, 1);
      expect(error, name).toBe(expected);
      expect(sheetNameErrorMessage(error!, translator(en))).not.toBe('');
    }
    expect(validateSheetName(wb, 'Costs', 1)).toBeNull(); // the sheet being renamed may keep its own name
    expect(validateSheetName(wb, 'x'.repeat(31), 1)).toBeNull();
  });
});
