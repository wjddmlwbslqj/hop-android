import { defineFeatureCatalog } from '../define';

// 작업 영역 사이의 파일 열기·닫기·실패 안내 (core/workspace-file-open.ts, core/open-failure.ts)
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.shellJourneys.sheetDiscardTitle': '저장하지 않은 시트',
    'hop.shellJourneys.sheetDiscardMessage': '현재 시트에 저장하지 않은 변경이 있습니다.\n변경을 버리고 새 파일을 열까요?',
    'hop.shellJourneys.openFailed.corrupt': '{name} 파일이 손상되었거나 완전하지 않아 열 수 없습니다.',
    'hop.shellJourneys.openFailed.empty': '{name} 파일이 비어 있어 열 수 없습니다.',
    'hop.shellJourneys.openFailed.wrongType': '{name} 파일의 내용이 확장자와 맞지 않아 열 수 없습니다.',
    'hop.shellJourneys.openFailed.generic': '{name} 파일을 열 수 없습니다.',
    'hop.shellJourneys.chartTruncated': '차트 데이터가 커서 항목 {categories}개, 계열 {series}개까지만 보냈습니다.',
    'hop.shellJourneys.chartCategoriesTruncated': '차트 데이터가 커서 앞쪽 항목 {categories}개까지만 보냈습니다.',
    'hop.shellJourneys.chartSeriesTruncated': '차트 데이터가 커서 계열 {series}개까지만 보냈습니다.',
  },
  {
    'hop.shellJourneys.sheetDiscardTitle': 'Unsaved sheet',
    'hop.shellJourneys.sheetDiscardMessage': 'The current sheet has unsaved changes.\nDiscard them and open the new file?',
    'hop.shellJourneys.openFailed.corrupt': '{name} is damaged or incomplete and cannot be opened.',
    'hop.shellJourneys.openFailed.empty': '{name} is empty and cannot be opened.',
    'hop.shellJourneys.openFailed.wrongType': 'The contents of {name} do not match its file type, so it cannot be opened.',
    'hop.shellJourneys.openFailed.generic': '{name} cannot be opened.',
    'hop.shellJourneys.chartTruncated': 'The chart data is large, so only the first {categories} categories and {series} series were sent.',
    'hop.shellJourneys.chartCategoriesTruncated': 'The chart data is large, so only the first {categories} categories were sent.',
    'hop.shellJourneys.chartSeriesTruncated': 'The chart data is large, so only the first {series} series were sent.',
  },
);
