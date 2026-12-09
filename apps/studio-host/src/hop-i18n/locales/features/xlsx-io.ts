import { defineFeatureCatalog } from '../define';

// 다른 프로그램에서 만든 XLSX를 열고 저장할 때의 안내 (spreadsheet/io/xlsx-notice.ts, spreadsheet/ui/sheet-foreign-notice.ts)
// - 열 때: HOP이 저장하지 못하는 내용을 한 번에 알린다.
// - 처음 저장할 때: 원본을 덮어쓰지 않고 사본으로 저장할지 묻는다.
// - 저장한 뒤: 파일에 맞게 바꿔서 저장한 셀이 있으면 알린다.
export const { ko, en } = defineFeatureCatalog(
  {
    // 저장되지 않는 내용의 종류. {n}은 개수
    'hop.xlsxIo.kindPicture': '그림 {n}개',
    'hop.xlsxIo.kindShape': '도형·텍스트 상자 {n}개',
    'hop.xlsxIo.kindChart': '지원하지 않는 종류의 차트 {n}개',
    'hop.xlsxIo.kindChartSimplified': '단순한 차트로 바뀌어 열린 차트 {n}개',
    'hop.xlsxIo.kindPivotTable': '피벗 테이블 {n}개',
    'hop.xlsxIo.kindTable': '서식이 있는 표 {n}개',
    'hop.xlsxIo.kindHyperlink': '하이퍼링크 {n}개',
    'hop.xlsxIo.kindSparkline': '스파크라인 {n}개',
    'hop.xlsxIo.kindExternalLink': '다른 통합 문서로 가는 링크 {n}개',
    'hop.xlsxIo.kindConditionalFormat': '지원하지 않는 조건부 서식 {n}개',
    'hop.xlsxIo.kindDataValidation': '확장 데이터 유효성 검사 {n}개',
    'hop.xlsxIo.kindProtection': '시트·통합 문서 보호 {n}개',
    'hop.xlsxIo.kindHiddenSheet': '숨겨진 시트 {n}개(열면 보이게 됩니다)',
    'hop.xlsxIo.listSeparator': ', ',
    // 파일을 열었을 때 한 번 보이는 안내
    'hop.xlsxIo.openNotice': '이 파일에는 HOP이 저장하지 못하는 내용이 있습니다.\n{list}\n저장하면 이 내용은 빠집니다. 원본은 그대로 두고 사본으로 저장할 수 있습니다.',
    'hop.xlsxIo.openNoticeOk': '확인',
    // 처음 저장할 때 묻는 창
    'hop.xlsxIo.saveCopyTitle': '사본으로 저장',
    'hop.xlsxIo.saveCopyMessage': '원본 파일에는 HOP이 저장하지 못하는 내용이 있습니다.\n{list}\n\n원본을 덮어쓰지 않도록 "{name}" 사본으로 저장합니다.',
    'hop.xlsxIo.copySuffix': ' (HOP 사본)',
    // 저장한 뒤, 파일에 맞게 바꿔서 저장한 내용
    'hop.xlsxIo.writeHeader': '저장했습니다. 일부 내용은 파일에 맞게 바꿔서 저장했습니다.',
    'hop.xlsxIo.writeTruncated': '32,767자를 넘어 잘린 셀: {n}개',
    'hop.xlsxIo.writeInvalidFormula': '수식으로 저장할 수 없어 입력한 그대로 텍스트로 저장한 셀: {n}개',
    'hop.xlsxIo.writeValueOnly': '다른 통합 문서·표를 가리켜 값만 저장한 수식: {n}개',
    'hop.xlsxIo.writeCircular': '순환 참조라 #VALUE! 오류로 저장한 셀: {n}개',
  },
  {
    'hop.xlsxIo.kindPicture': 'Pictures: {n}',
    'hop.xlsxIo.kindShape': 'Shapes and text boxes: {n}',
    'hop.xlsxIo.kindChart': 'Charts of an unsupported type: {n}',
    'hop.xlsxIo.kindChartSimplified': 'Charts opened as a simpler chart: {n}',
    'hop.xlsxIo.kindPivotTable': 'Pivot tables: {n}',
    'hop.xlsxIo.kindTable': 'Formatted tables: {n}',
    'hop.xlsxIo.kindHyperlink': 'Hyperlinks: {n}',
    'hop.xlsxIo.kindSparkline': 'Sparklines: {n}',
    'hop.xlsxIo.kindExternalLink': 'Links to other workbooks: {n}',
    'hop.xlsxIo.kindConditionalFormat': 'Unsupported conditional formats: {n}',
    'hop.xlsxIo.kindDataValidation': 'Extended data validations: {n}',
    'hop.xlsxIo.kindProtection': 'Sheet or workbook protection: {n}',
    'hop.xlsxIo.kindHiddenSheet': 'Hidden sheets (shown once opened): {n}',
    'hop.xlsxIo.listSeparator': '; ',
    'hop.xlsxIo.openNotice': 'This file has content HOP cannot save.\n{list}\nSaving leaves it out. You can save a copy to keep the original untouched.',
    'hop.xlsxIo.openNoticeOk': 'OK',
    'hop.xlsxIo.saveCopyTitle': 'Save a copy',
    'hop.xlsxIo.saveCopyMessage': 'The original file has content HOP cannot save.\n{list}\n\nTo keep the original safe, HOP saves a copy named "{name}".',
    'hop.xlsxIo.copySuffix': ' (HOP copy)',
    'hop.xlsxIo.writeHeader': 'Saved. Some content was changed to fit the file.',
    'hop.xlsxIo.writeTruncated': 'Cells cut off at 32,767 characters: {n}',
    'hop.xlsxIo.writeInvalidFormula': 'Cells saved as the text you typed because they are not valid formulas: {n}',
    'hop.xlsxIo.writeValueOnly': 'Formulas saved as values because they point to other workbooks or tables: {n}',
    'hop.xlsxIo.writeCircular': 'Circular-reference cells saved as #VALUE! errors: {n}',
  },
);
