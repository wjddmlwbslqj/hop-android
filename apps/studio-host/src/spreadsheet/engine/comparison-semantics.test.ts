import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from './calc-engine';
import { createWorkbook, getCell, setCellRaw } from './workbook-model';

function evaluate(formula: string, cells: Record<string, string> = {}): unknown {
  const wb = createWorkbook();
  const sheet = wb.sheets[0];
  for (const [ref, raw] of Object.entries(cells)) {
    setCellRaw(sheet, Number(ref.slice(1)) - 1, ref.charCodeAt(0) - 65, raw);
  }
  setCellRaw(sheet, 9, 9, formula);
  recalculateWorkbook(wb);
  return getCell(sheet, 9, 9)?.value;
}

describe('comparison operators follow Excel semantics', () => {
  it.each([['=A1=0'], ['=A1=""'], ['=A1=FALSE'], ['=0=A1'], ['=A1=A2']])('a blank cell takes the other side\'s type: %s', (formula) => {
    expect(evaluate(formula)).toBe(true);
  });

  it('a blank cell is not equal to a non-empty value of that type', () => {
    expect(evaluate('=A1=1')).toBe(false);
    expect(evaluate('=A1="x"')).toBe(false);
    expect(evaluate('=A1=TRUE')).toBe(false);
    expect(evaluate('=A1<1')).toBe(true);
  });

  it('orders mixed types number < text < boolean', () => {
    expect(evaluate('=10<"2"')).toBe(true);
    expect(evaluate('=2<"10"')).toBe(true);
    expect(evaluate('="z"<TRUE')).toBe(true);
    expect(evaluate('=TRUE>999')).toBe(true);
    expect(evaluate('=1="1"')).toBe(false);
    expect(evaluate('=A1>B1', { A1: 'abc', B1: '5' })).toBe(true);
  });

  it('keeps same-type comparisons', () => {
    expect(evaluate('=2<10')).toBe(true);
    expect(evaluate('="abc"="ABC"')).toBe(true);
    expect(evaluate('="10"<"2"')).toBe(true);
    expect(evaluate('=FALSE<TRUE')).toBe(true);
  });

  it('reuses a formula across recalculations', () => {
    expect(evaluate('=A1+1', { A1: '1' })).toBe(2);
    expect(evaluate('=A1+1', { A1: '41' })).toBe(42);
  });
});
