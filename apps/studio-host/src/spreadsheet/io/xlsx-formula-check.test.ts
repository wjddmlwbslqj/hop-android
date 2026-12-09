import { describe, expect, it } from 'vitest';
import { isStorableFormula, MAX_FORMULA_LENGTH } from './xlsx-formula-check';

const valid = [
  'SUM(A1:B2)',
  'A1+B1*2',
  '-A1^2',
  '2^-2',
  '(A1+B1)*C1',
  'IF(A1>0,"y","n")',
  'IF(A1,,2)',
  'SUM(A1,)',
  'NOW()',
  'FOO(1)',
  'unknownName',
  'SUM(A:A)',
  'SUM(1:1)',
  'SUM($A$1:$B$2)',
  "'My Sheet'!A1+Sheet2!B2",
  "SUM('My ''Q1'' Sheet'!A1:B3)",
  'Sheet1!A:A',
  'SUM(Sheet1:Sheet3!A1)',
  '[1]Sheet1!A1',
  'Table1[Column1]',
  'SUM(Table1[[#This Row],[Col A]])',
  'A1:B5 B2:C9',
  'A1&" "&B1',
  'A1<>B1',
  'A1>=B1',
  '50%',
  'SUM({1,2;3,4})',
  'INDEX(A1:C3,2,2):C3',
  'A1:INDEX(B:B,3)',
  '"a ""quoted"" text"',
  '#REF!+1',
  'IFERROR(1/0,"x")',
  'SUM((A1,B2))',
  '_xlfn.CONCAT(A1,B1)',
  'SUM(매출!A1:A3)',
  'TRUE',
  '1E+3*.5',
];

const invalid = [
  '',
  '   ',
  'SUM(A1:)',
  'SUM(A1',
  'SUM(A1))',
  '1+',
  '*2',
  '1 2',
  'A1 "x"',
  '"unterminated',
  "'unterminated sheet'!A1+'",
  'A1==B1',
  'A1=>B1',
  '@A1',
  'SUM(A1;;)x',
  'IF(A1,"a",)(',
  'A1#',
  '{1,2',
  '{}',
  'SUM(A1,B1',
  '=SUM(A1)',
  'A1+#BOGUS!',
  'SUM(1,2)}',
  '“x”',
];

describe('isStorableFormula (sh-11)', () => {
  it.each(valid)('accepts %s', (body) => {
    expect(isStorableFormula(body)).toBe(true);
  });

  it.each(invalid)('rejects %s', (body) => {
    expect(isStorableFormula(body)).toBe(false);
  });

  it('enforces the file-format limits for length, nesting and argument count', () => {
    expect(isStorableFormula(`1${'+1'.repeat(100)}`)).toBe(true);
    expect(isStorableFormula(`1+"${'x'.repeat(MAX_FORMULA_LENGTH)}"`)).toBe(false);
    expect(isStorableFormula(`${'('.repeat(64)}1${')'.repeat(64)}`)).toBe(false);
    expect(isStorableFormula(`${'('.repeat(30)}1${')'.repeat(30)}`)).toBe(true);
    expect(isStorableFormula(`SUM(${Array.from({ length: 256 }, () => '1').join(',')})`)).toBe(false);
    expect(isStorableFormula(`SUM(${Array.from({ length: 255 }, () => '1').join(',')})`)).toBe(true);
  });
});
