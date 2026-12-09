import { defineFeatureCatalog } from '../define';

// 시트 인쇄 / PDF 저장 (spreadsheet/ui/sheet-print.ts, sheet-ribbon-panels.ts, sheet-send-commands.ts)
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.sheetPrint.pill': '인쇄·PDF',
    'hop.sheetPrint.print': '시트 인쇄 / PDF로 저장',
    'hop.sheetPrint.printTip': '사용한 범위 전체를 인쇄하거나 PDF로 저장합니다',
    'hop.sheetPrint.printSelection': '선택 영역 인쇄',
    'hop.sheetPrint.printSelectionTip': '선택한 범위만 인쇄하거나 PDF로 저장합니다',
    'hop.sheetPrint.cmdPrint': '시트 인쇄 / PDF로 저장',
    'hop.sheetPrint.cmdPrintSelection': '선택 영역 인쇄',
    'hop.sheetPrint.nothing': '인쇄할 내용이 없습니다. 값이 있는 셀을 먼저 입력하세요.',
    'hop.sheetPrint.preparing': '시트를 인쇄용으로 준비하는 중…',
    'hop.sheetPrint.failed': '인쇄하지 못했습니다. 잠시 후 다시 시도해 주세요.',
    'hop.sheetPrint.jobSheet': '{name} - {sheet}',
  },
  {
    'hop.sheetPrint.pill': 'Print / PDF',
    'hop.sheetPrint.print': 'Print sheet / Save as PDF',
    'hop.sheetPrint.printTip': 'Print everything the sheet holds, or save it as a PDF',
    'hop.sheetPrint.printSelection': 'Print selection',
    'hop.sheetPrint.printSelectionTip': 'Print only the selected range, or save it as a PDF',
    'hop.sheetPrint.cmdPrint': 'Print sheet / Save as PDF',
    'hop.sheetPrint.cmdPrintSelection': 'Print selection',
    'hop.sheetPrint.nothing': 'There is nothing to print yet. Enter some values first.',
    'hop.sheetPrint.preparing': 'Preparing the sheet for printing…',
    'hop.sheetPrint.failed': 'Could not print. Please try again.',
    'hop.sheetPrint.jobSheet': '{name} - {sheet}',
  },
);
