import { describe, expect, it } from 'vitest';
import { addFunctionPrefix, fromFileFormula, stripFunctionPrefix, toFileFormula } from './xlsx-formula-text';

describe('future function prefixes (sh-08)', () => {
  it('reads Excel spellings back to the names HOP knows', () => {
    expect(fromFileFormula('_xlfn.CONCAT(A1,B1)')).toBe('=CONCAT(A1,B1)');
    expect(fromFileFormula('_xlfn.IFS(A1>1,"a",TRUE,"b")')).toBe('=IFS(A1>1,"a",TRUE,"b")');
    expect(fromFileFormula('_xlfn.XLOOKUP(A1,B:B,C:C)')).toBe('=XLOOKUP(A1,B:B,C:C)');
    expect(fromFileFormula('_xlfn._xlws.FILTER(A1:A5,B1:B5>1)')).toBe('=FILTER(A1:A5,B1:B5>1)');
    expect(fromFileFormula('_xlfn.STDEV.S(A1:A9)+_xlfn.RANK.EQ(A1,A1:A9)')).toBe('=STDEV.S(A1:A9)+RANK.EQ(A1,A1:A9)');
    expect(fromFileFormula('SUM(A1:A3)')).toBe('=SUM(A1:A3)');
  });

  it('keeps prefixed names HOP cannot map (never silently drops the prefix of an unknown function)', () => {
    expect(fromFileFormula('_xlfn.NOT_A_REAL_FUNCTION(A1)')).toBe('=_xlfn.NOT_A_REAL_FUNCTION(A1)');
    expect(stripFunctionPrefix('_xlfn.FOO')).toBe('_xlfn.FOO');
  });

  it('writes newer functions with the prefix Excel requires', () => {
    expect(toFileFormula('=CONCAT(A1,B1)')).toBe('_xlfn.CONCAT(A1,B1)');
    expect(toFileFormula('=ifs(A1>1,"a",TRUE,"b")')).toBe('_xlfn.IFS(A1>1,"a",TRUE,"b")');
    expect(toFileFormula('=IFNA(VLOOKUP(A1,B:C,2,0),"-")')).toBe('_xlfn.IFNA(VLOOKUP(A1,B:C,2,0),"-")');
    expect(toFileFormula('=SWITCH(A1,1,"x","y")+XOR(TRUE,FALSE)+TEXTJOIN(",",TRUE,A1:A3)')).toBe(
      '_xlfn.SWITCH(A1,1,"x","y")+_xlfn.XOR(TRUE,FALSE)+_xlfn.TEXTJOIN(",",TRUE,A1:A3)',
    );
    expect(toFileFormula('=SORT(A1:A5)')).toBe('_xlfn._xlws.SORT(A1:A5)');
    expect(addFunctionPrefix('SUM')).toBe('SUM');
  });

  it('does not touch classic functions, strings, sheet names or names that merely look like future functions', () => {
    expect(toFileFormula('=SUM(A1:A3)+IF(A1>0,1,2)+VLOOKUP(A1,B:C,2,0)')).toBe('SUM(A1:A3)+IF(A1>0,1,2)+VLOOKUP(A1,B:C,2,0)');
    expect(toFileFormula('="CONCAT(x)"&A1')).toBe('"CONCAT(x)"&A1');
    expect(toFileFormula("='IFS(1)'!A1")).toBe("'IFS(1)'!A1");
    expect(toFileFormula('=CONCAT&A1')).toBe('CONCAT&A1');
    expect(toFileFormula('=Table1[IFS(x)]')).toBe('Table1[IFS(x)]');
  });

  it('is stable: file -> HOP -> file reproduces the stored text', () => {
    const stored = '_xlfn.CONCAT(A1,"-",_xlfn.TEXTJOIN(",",TRUE,B1:B3))+MAX(1,2)';
    expect(toFileFormula(fromFileFormula(stored))).toBe(stored);
  });

  it('converts localized `;` separators but keeps array-constant row separators and string text', () => {
    expect(toFileFormula('=SUM(A1;B1;"a;b")')).toBe('SUM(A1,B1,"a;b")');
    expect(toFileFormula('=SUM({1,2;3,4})')).toBe('SUM({1,2;3,4})');
    expect(toFileFormula('=IF(A1>1;"y";"n")')).toBe('IF(A1>1,"y","n")');
  });
});
