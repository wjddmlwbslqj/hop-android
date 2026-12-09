import { describe, expect, it } from 'vitest';
import { recalculateWorkbook } from './calc-engine';
import { cellKey, createEmptySheet, createWorkbook, getCell, type Workbook } from './workbook-model';

function book(fill: (set: (row: number, col: number, raw: string) => void) => void, extra?: (wb: Workbook) => void): Workbook {
  const sheet = createEmptySheet('S', 's');
  const wb = createWorkbook('t.xlsx', [sheet]);
  fill((row, col, raw) => {
    const num = Number(raw);
    sheet.cells[cellKey(row, col)] = { raw, value: raw.startsWith('=') || raw === '' || Number.isNaN(num) ? (raw.startsWith('=') ? null : raw) : num };
  });
  extra?.(wb);
  recalculateWorkbook(wb);
  return wb;
}

const value = (wb: Workbook, row: number, col: number) => getCell(wb.sheets[0], row, col)?.value;

describe('large ranges are never silently truncated (sh-04)', () => {
  it('SUM / COUNT / AVERAGE / MAX over 5000 rows read every row', () => {
    const wb = book((set) => {
      for (let r = 0; r < 5000; r += 1) set(r, 0, '1');
      set(0, 2, '=SUM(A1:A5000)');
      set(1, 2, '=COUNT(A1:A5000)');
      set(2, 2, '=AVERAGE(A1:A5000)');
      set(3, 2, '=MAX(A1:A5000)+SUMPRODUCT(A1:A5000,A1:A5000)');
    });
    expect(value(wb, 0, 2)).toBe(5000);
    expect(value(wb, 1, 2)).toBe(5000);
    expect(value(wb, 2, 2)).toBe(1);
    expect(value(wb, 3, 2)).toBe(5001);
  });

  it('a range wider than 200 columns is read completely', () => {
    const wb = book((set) => {
      for (let c = 0; c < 300; c += 1) set(0, c, '2');
      set(1, 0, '=SUM(A1:KZ1)');
    });
    expect(value(wb, 1, 0)).toBe(600);
  });

  it('a range far larger than the used area is cut to the used area without changing the result', () => {
    const wb = book((set) => {
      for (let r = 0; r < 30; r += 1) set(r, 0, String(r + 1));
      set(0, 2, '=SUM(A1:A1000000)');
      set(1, 2, '=COUNTBLANK(A1:A1000)');
      set(2, 2, '=COUNTIF(A1:A1000,"")');
      set(3, 2, '=VLOOKUP(30,A1:B1000000,2,FALSE)');
      set(4, 2, '=INDEX(A1:A1000000,500000)');
    });
    expect(value(wb, 0, 2)).toBe(465);
    expect(value(wb, 1, 2)).toBe(970);
    expect(value(wb, 2, 2)).toBe(970);
    expect(value(wb, 3, 2)).toBe(0);
    expect(value(wb, 4, 2)).toBe(0);
  });

  it('a range that cannot be read at all reports an error instead of a partial sum', () => {
    const wb = book((set) => {
      set(0, 0, '1');
      set(1_000_000, 0, '1');
      set(0, 1, '1');
      set(0, 3, '=SUM(A1:B1048576)');
    });
    expect(value(wb, 0, 3)).toEqual({ error: '#VALUE!' });
  });
});

describe('whole column / row references (sh-09)', () => {
  const fill = (set: (row: number, col: number, raw: string) => void) => {
    set(0, 0, 'Item');
    set(0, 1, 'Qty');
    ['a', 'b', 'a', 'c'].forEach((item, i) => {
      set(i + 1, 0, item);
      set(i + 1, 1, String((i + 1) * 10));
    });
    set(0, 3, '=SUM(B:B)');
    set(1, 3, '=AVERAGE(B:B)');
    set(2, 3, '=COUNTA(A:A)');
    set(3, 3, '=SUMIF(A:A,"a",B:B)');
    set(4, 3, '=SUM(1:1)+SUM(2:3)');
    set(5, 3, '=SUM(A:B)');
    set(6, 3, '=ROWS(A:A)+COLUMNS(1:1)');
    set(7, 3, '=COUNTBLANK(B:B)');
  };

  it('evaluates A:A, B:B, A:B, 1:1 and 2:3 bounded to the used area', () => {
    const wb = book(fill);
    expect(value(wb, 0, 3)).toBe(100);
    expect(value(wb, 1, 3)).toBe(25);
    expect(value(wb, 2, 3)).toBe(5);
    expect(value(wb, 3, 3)).toBe(40);
    // SUM(1:1) = D1 (100); SUM(2:3) = 10 + 25 + 20 + 5
    expect(value(wb, 4, 3)).toBe(160);
    expect(value(wb, 5, 3)).toBe(100);
  });

  it('keeps the Excel dimensions of whole columns and rows for ROWS / COLUMNS and counts the blanks below the data', () => {
    const wb = book(fill);
    expect(value(wb, 6, 3)).toBe(1_048_576 + 16_384);
    expect(value(wb, 7, 3)).toBe(1_048_576 - 5);
  });

  it('accepts $ anchors and a sheet prefix', () => {
    const wb = book((set) => {
      set(0, 0, '3');
      set(1, 0, '4');
      set(5, 2, '=SUM($A:$A)');
      set(6, 2, '=SUM(S!A:A)');
      set(7, 2, '=SUM(S!$1:$2)');
    });
    expect(value(wb, 5, 2)).toBe(7);
    expect(value(wb, 6, 2)).toBe(7);
    expect(value(wb, 7, 2)).toBe(7);
  });

  it('rejects nonsense such as A:5 or a missing sheet with #REF! / #VALUE! rather than a number', () => {
    const wb = book((set) => {
      set(0, 0, '3');
      set(0, 2, '=SUM(Nope!A:A)');
    });
    expect(value(wb, 0, 2)).toEqual({ error: '#REF!' });
  });
});

describe('array arithmetic inside aggregates (sh-09)', () => {
  const fill = (set: (row: number, col: number, raw: string) => void) => {
    [1, 2, 3].forEach((n, i) => {
      set(i, 0, String(n));
      set(i, 1, String(n * 10));
      set(i, 2, ['x', 'y', 'x'][i]);
    });
    set(0, 4, '=SUM(A1:A3*B1:B3)');
    set(1, 4, '=SUMPRODUCT((C1:C3="x")*(B1:B3))');
    set(2, 4, '=SUM(A1:A3+10)');
    set(3, 4, '=SUMPRODUCT(--(A1:A3>1),B1:B3)');
    set(4, 4, '=MAX(A1:A3*B1:B3)');
    set(5, 4, '=AVERAGE(B1:B3/A1:A3)');
    set(6, 4, '=SUM(-A1:A3)');
    set(7, 4, '=SUM(A1:A3*C1:C3)');
    set(8, 4, '=SUM(A1:A3*B1:B2)');
    set(9, 4, '=A1:A3*2');
  };

  it('multiplies, adds and compares element-wise before aggregating', () => {
    const wb = book(fill);
    expect(value(wb, 0, 4)).toBe(140);
    expect(value(wb, 1, 4)).toBe(40);
    expect(value(wb, 2, 4)).toBe(36);
    expect(value(wb, 3, 4)).toBe(50);
    expect(value(wb, 4, 4)).toBe(90);
    expect(value(wb, 5, 4)).toBe(10);
    expect(value(wb, 6, 4)).toBe(-6);
  });

  it('reports #VALUE! for text elements and #N/A for mismatched shapes (like Excel), and a plain cell stays #VALUE!', () => {
    const wb = book(fill);
    expect(value(wb, 7, 4)).toEqual({ error: '#VALUE!' });
    expect(value(wb, 8, 4)).toEqual({ error: '#N/A' });
    expect(value(wb, 9, 4)).toEqual({ error: '#VALUE!' });
  });

  it('keeps scalar arithmetic untouched', () => {
    const wb = book((set) => {
      set(0, 0, '4');
      set(0, 1, '=SUM(A1*2,A1+1)');
    });
    expect(value(wb, 0, 1)).toBe(13);
  });
});

describe('wildcards in COUNTIF / SUMIF / MATCH use the linear matcher (wire-08)', () => {
  it('matches * ? and ~ escapes, case-insensitively', () => {
    const wb = book((set) => {
      ['Apple', 'apricot', 'Banana', 'a*c', 'ab'].forEach((text, i) => set(i, 0, text));
      [1, 2, 4, 8, 16].forEach((n, i) => set(i, 1, String(n)));
      set(0, 3, '=COUNTIF(A1:A5,"a*")');
      set(1, 3, '=COUNTIF(A1:A5,"?p*")');
      set(2, 3, '=COUNTIF(A1:A5,"a~*c")');
      set(3, 3, '=SUMIF(A1:A5,"*an*",B1:B5)');
      set(4, 3, '=MATCH("b*",A1:A5,0)');
      set(5, 3, '=COUNTIF(A1:A5,"<>a*")');
    });
    expect(value(wb, 0, 3)).toBe(4);
    expect(value(wb, 1, 3)).toBe(2);
    expect(value(wb, 2, 3)).toBe(1);
    expect(value(wb, 3, 3)).toBe(4);
    expect(value(wb, 4, 3)).toBe(3);
    expect(value(wb, 5, 3)).toBe(1);
  });

  it('a hostile pattern against a long text finishes immediately (no backtracking blow-up)', () => {
    const hostile = `${'a*'.repeat(40)}b`;
    const text = 'a'.repeat(4000);
    const started = performance.now();
    const wb = book((set) => {
      set(0, 0, text);
      set(0, 1, `=COUNTIF(A1,"${hostile}")`);
      set(0, 2, `=MATCH("${hostile}",A1,0)`);
    });
    expect(performance.now() - started).toBeLessThan(500);
    expect(value(wb, 0, 1)).toBe(0);
    expect(value(wb, 0, 2)).toEqual({ error: '#N/A' });
  });
});

describe('ROUND follows spreadsheet rounding (sh-10)', () => {
  it('rounds half away from zero, also for negative numbers and negative digits', () => {
    const wb = book((set) => {
      const formulas = [
        '=ROUND(2.5,0)', '=ROUND(-2.5,0)', '=ROUND(1.005,2)', '=ROUND(-1.005,2)', '=ROUND(1234.5678,-2)',
        '=ROUND(-1250,-2)', '=ROUNDUP(-2.1,0)', '=ROUNDDOWN(-2.9,0)', '=ROUNDUP(2.1,0)', '=ROUND(0.5,0)', '=ROUND(-0.4,0)',
      ];
      formulas.forEach((f, i) => set(i, 0, f));
    });
    expect([...Array(11).keys()].map((r) => value(wb, r, 0))).toEqual([3, -3, 1.01, -1.01, 1200, -1300, -3, -2, 3, 1, 0]);
  });
});
