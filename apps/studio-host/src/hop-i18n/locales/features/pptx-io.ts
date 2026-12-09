import { defineFeatureCatalog } from '../define';

// PPTX 가져오기/내보내기에서 그대로 옮기지 못한 부분을 알리는 안내 (presentation/io/pptx-import-notice.ts)
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.pptxIo.noticeSummary': '파일을 열었지만 일부는 그대로 가져오지 못했습니다: {details}',
    'hop.pptxIo.clauseSeparator': ', ',
    'hop.pptxIo.clauseCharts': '차트 {count}개는 가장 가까운 종류로 바꿔 표시했습니다',
    'hop.pptxIo.clauseCharts.one': '차트 {count}개는 가장 가까운 종류로 바꿔 표시했습니다',
    'hop.pptxIo.clauseShapes': '도형 {count}개는 사각형으로 표시했습니다',
    'hop.pptxIo.clauseShapes.one': '도형 {count}개는 사각형으로 표시했습니다',
    'hop.pptxIo.clauseTables': '표 {count}개의 병합 셀은 개별 셀로 풀었습니다',
    'hop.pptxIo.clauseTables.one': '표 {count}개의 병합 셀은 개별 셀로 풀었습니다',
    'hop.pptxIo.clauseImages': '이미지 {count}개는 이 화면에서 표시할 수 없지만 파일에는 그대로 남깁니다',
    'hop.pptxIo.clauseImages.one': '이미지 {count}개는 이 화면에서 표시할 수 없지만 파일에는 그대로 남깁니다',
    'hop.pptxIo.clauseSkipped': '지원하지 않는 개체 {count}개는 가져오지 않았습니다',
    'hop.pptxIo.clauseSkipped.one': '지원하지 않는 개체 {count}개는 가져오지 않았습니다',
    'hop.pptxIo.exportSkippedImages': '이미지 {count}개는 파일에 담지 못해 제외했습니다.',
    'hop.pptxIo.exportSkippedImages.one': '이미지 {count}개는 파일에 담지 못해 제외했습니다.',
  },
  {
    'hop.pptxIo.noticeSummary': 'The file was opened, but part of it could not be imported as it was: {details}',
    'hop.pptxIo.clauseSeparator': '; ',
    'hop.pptxIo.clauseCharts': '{count} charts shown as the closest supported type',
    'hop.pptxIo.clauseCharts.one': '{count} chart shown as the closest supported type',
    'hop.pptxIo.clauseShapes': '{count} shapes shown as rectangles',
    'hop.pptxIo.clauseShapes.one': '{count} shape shown as a rectangle',
    'hop.pptxIo.clauseTables': 'merged cells in {count} tables were split into single cells',
    'hop.pptxIo.clauseTables.one': 'merged cells in {count} table were split into single cells',
    'hop.pptxIo.clauseImages': '{count} pictures cannot be shown here but stay in the file',
    'hop.pptxIo.clauseImages.one': '{count} picture cannot be shown here but stays in the file',
    'hop.pptxIo.clauseSkipped': '{count} unsupported objects were not imported',
    'hop.pptxIo.clauseSkipped.one': '{count} unsupported object was not imported',
    'hop.pptxIo.exportSkippedImages': '{count} pictures could not be stored in the file and were left out.',
    'hop.pptxIo.exportSkippedImages.one': '{count} picture could not be stored in the file and was left out.',
  },
);
