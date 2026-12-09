/**
 * What the `.xlsx` writer had to change to produce a file Excel opens without a repair prompt.
 * The workbook in memory is never modified; the report only tells the user about the saved copy.
 */
export interface XlsxWriteReport {
  /** Cells whose text was cut to Excel's 32,767-character limit. */
  truncatedTexts: number;
  /** Formulas Excel cannot parse (e.g. `=SUM(A1:)`): saved as plain text so nothing typed is lost. */
  invalidFormulas: number;
  /** Formulas that point into parts HOP does not write (external workbooks, tables): saved as their last value. */
  valueOnlyFormulas: number;
  /** Circular references: Excel recalculates them, the stored result is an error value. */
  circularReferences: number;
}

export function createWriteReport(): XlsxWriteReport {
  return { truncatedTexts: 0, invalidFormulas: 0, valueOnlyFormulas: 0, circularReferences: 0 };
}

/** True when the saved file differs from what the user sees in HOP in a way worth one line of notice. */
export function hasWriteIssues(report: XlsxWriteReport): boolean {
  return report.truncatedTexts > 0 || report.invalidFormulas > 0 || report.valueOnlyFormulas > 0 || report.circularReferences > 0;
}
