import { describe, expect, it } from 'vitest';
import { formatShape, scanFormulaRefs, shiftFormulaRefs } from './formula-refs';
import { adjustShape, applyStructuralEditToFormula, mapIndex, mapSpan, type StructuralEdit } from './structure-refs';

const insertRow = (at: number, count = 1): StructuralEdit => ({ axis: 'row', kind: 'insert', at, count });
const deleteRow = (at: number, count = 1): StructuralEdit => ({ axis: 'row', kind: 'delete', at, count });
const insertCol = (at: number, count = 1): StructuralEdit => ({ axis: 'col', kind: 'insert', at, count });
const deleteCol = (at: number, count = 1): StructuralEdit => ({ axis: 'col', kind: 'delete', at, count });

describe('scanFormulaRefs', () => {
  it('finds cells, ranges, whole columns, whole rows and sheet prefixes in order', () => {
    const refs = scanFormulaRefs("=SUM(A1:B2)+'My Sheet'!$C$3+Data!A:A+Data!2:4");
    expect(refs.map((r) => [r.sheet, r.shape.kind, formatShape(r.shape)])).toEqual([
      [null, 'range', 'A1:B2'],
      ['My Sheet', 'cell', '$C$3'],
      ['Data', 'cols', 'A:A'],
      ['Data', 'rows', '2:4'],
    ]);
  });

  it('ignores string literals, function names that look like cells and error literals', () => {
    expect(scanFormulaRefs('=LOG10(A1)&"B2"&ATAN2(1,2)')).toHaveLength(1);
    expect(scanFormulaRefs('=#REF!+Data!#REF!')).toHaveLength(0);
  });

  it('keeps an unquoted sheet name that looks like a cell (Q1!A1) as a sheet, not a reference', () => {
    const refs = scanFormulaRefs('=Q1!A1');
    expect(refs).toHaveLength(1);
    expect(refs[0].sheet).toBe('Q1');
  });
});

describe('shiftFormulaRefs (copy / fill / sort)', () => {
  it('moves relative parts, keeps $ parts, strings and sheet names', () => {
    expect(shiftFormulaRefs('=SUM(A1:$B$2,"C3")', 2, 1)).toBe('=SUM(B3:$B$2,"C3")');
    expect(shiftFormulaRefs("=Data!A1+'Q1 Sales'!B2", 1, 0)).toBe("=Data!A2+'Q1 Sales'!B3");
    expect(shiftFormulaRefs('=A$1+$A1', 3, 3)).toBe('=D$1+$A4');
  });

  it('shifts whole-column and whole-row references only along their own axis', () => {
    expect(shiftFormulaRefs('=SUM(A:B)+SUM(1:2)', 4, 1)).toBe('=SUM(B:C)+SUM(5:6)');
    expect(shiftFormulaRefs('=SUM($A:$B)', 4, 4)).toBe('=SUM($A:$B)');
  });

  it('turns a reference that would leave the sheet into #REF! instead of clamping it', () => {
    expect(shiftFormulaRefs('=A1+B5', -1, 0)).toBe('=#REF!+B4');
    expect(shiftFormulaRefs('=Data!A1', -1, 0)).toBe('=Data!#REF!');
  });

  it('leaves non-formulas and zero shifts alone', () => {
    expect(shiftFormulaRefs('A1', 5, 5)).toBe('A1');
    expect(shiftFormulaRefs('=a1+B2', 0, 0)).toBe('=a1+B2');
  });
});

describe('mapIndex / mapSpan', () => {
  it('moves lines on insert and drops deleted lines', () => {
    expect(mapIndex(4, insertRow(2))).toBe(5);
    expect(mapIndex(1, insertRow(2))).toBe(1);
    expect(mapIndex(2, deleteRow(2, 2))).toBeNull();
    expect(mapIndex(5, deleteRow(2, 2))).toBe(3);
  });

  it('grows a span for an insert inside it, moves it for an insert above, shrinks it on delete', () => {
    expect(mapSpan(0, 2, insertRow(1))).toEqual([0, 3]);
    expect(mapSpan(0, 2, insertRow(0))).toEqual([1, 3]);
    expect(mapSpan(0, 2, insertRow(3))).toEqual([0, 2]);
    expect(mapSpan(1, 4, deleteRow(0))).toEqual([0, 3]);
    expect(mapSpan(1, 4, deleteRow(2, 2))).toEqual([1, 2]);
    expect(mapSpan(2, 3, deleteRow(2, 2))).toBeNull();
    expect(mapSpan(2, 6, deleteRow(0, 4))).toEqual([0, 2]);
  });
});

describe('adjustShape / applyStructuralEditToFormula', () => {
  it('rewrites A1 references and ranges for row edits on the same sheet', () => {
    expect(applyStructuralEditToFormula('=SUM(A1:A3)', 'S', 'S', insertRow(1))).toBe('=SUM(A1:A4)');
    expect(applyStructuralEditToFormula('=SUM(A1:A3)+B5', 'S', 'S', insertRow(0))).toBe('=SUM(A2:A4)+B6');
    expect(applyStructuralEditToFormula('=SUM(A2:A5)', 'S', 'S', deleteRow(1))).toBe('=SUM(A2:A4)');
    expect(applyStructuralEditToFormula('=$B$3*C$4', 'S', 'S', deleteRow(0))).toBe('=$B$2*C$3');
  });

  it('produces #REF! for a deleted cell and for a fully deleted range, keeping a sheet prefix', () => {
    expect(applyStructuralEditToFormula('=A2+A3', 'S', 'S', deleteRow(1))).toBe('=#REF!+A2');
    expect(applyStructuralEditToFormula('=SUM(A2:A3)', 'S', 'S', deleteRow(1, 2))).toBe('=SUM(#REF!)');
    expect(applyStructuralEditToFormula('=Data!B2', 'Other', 'Data', deleteRow(1))).toBe('=Data!#REF!');
  });

  it('only touches references that resolve to the edited sheet', () => {
    expect(applyStructuralEditToFormula('=Data!A5+A5', 'Other', 'Data', insertRow(0))).toBe('=Data!A6+A5');
    expect(applyStructuralEditToFormula('=Data!A5+A5', 'Data', 'Data', insertRow(0))).toBe('=Data!A6+A6');
    expect(applyStructuralEditToFormula("='my sheet'!A5", 'Other', 'My Sheet', insertRow(0))).toBe("='my sheet'!A6");
  });

  it('handles column edits, including whole-column references', () => {
    expect(applyStructuralEditToFormula('=SUM(B1:D1)', 'S', 'S', insertCol(2))).toBe('=SUM(B1:E1)');
    expect(applyStructuralEditToFormula('=SUM(B:D)+SUM(1:3)', 'S', 'S', deleteCol(1))).toBe('=SUM(B:C)+SUM(1:3)');
    expect(applyStructuralEditToFormula('=SUM(B:D)+SUM(1:3)', 'S', 'S', insertRow(0))).toBe('=SUM(B:D)+SUM(2:4)');
    expect(applyStructuralEditToFormula('=B1', 'S', 'S', deleteCol(1))).toBe('=#REF!');
  });

  it('keeps untouched references exactly as typed', () => {
    expect(applyStructuralEditToFormula('=a1+B$9', 'S', 'S', insertRow(20))).toBe('=a1+B$9');
  });

  it('adjustShape keeps the direction of a reversed range', () => {
    const shape = scanFormulaRefs('=A5:A2')[0].shape;
    expect(formatShape(adjustShape(shape, insertRow(0))!)).toBe('A3:A6');
  });
});
