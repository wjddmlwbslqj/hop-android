import { defineFeatureCatalog } from '../define';

// 시트 크기 제한 안내 (spreadsheet/ui/sheet-status-bar.ts, spreadsheet/ui/sheet-print.ts)
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.sheetLimits.gridRows': '{limit}행 이후의 {rows}행은 화면에 표시되지 않습니다. 데이터는 파일에 그대로 남아 있습니다.',
    'hop.sheetLimits.gridCols': '{limit}열 이후의 {cols}열은 화면에 표시되지 않습니다. 데이터는 파일에 그대로 남아 있습니다.',
    'hop.sheetLimits.gridBoth': '{limit}행·{colLimit}열을 넘는 영역(행 {rows}개, 열 {cols}개)은 화면에 표시되지 않습니다. 데이터는 파일에 그대로 남아 있습니다.',
    'hop.sheetLimits.printOmittedRows': '인쇄할 내용이 너무 커서 마지막 {rows}행은 제외했습니다. 범위를 나누어 인쇄해 주세요.',
  },
  {
    'hop.sheetLimits.gridRows': 'The {rows} rows after row {limit} are not shown. Their data stays in the file.',
    'hop.sheetLimits.gridCols': 'The {cols} columns after column {limit} are not shown. Their data stays in the file.',
    'hop.sheetLimits.gridBoth': 'Cells beyond row {limit} and column {colLimit} ({rows} rows, {cols} columns) are not shown. Their data stays in the file.',
    'hop.sheetLimits.printOmittedRows': 'The printout would be too large, so the last {rows} rows were left out. Print the range in parts.',
  },
);
