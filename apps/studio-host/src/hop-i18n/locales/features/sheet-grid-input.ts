import { defineFeatureCatalog } from '../define';

// 시트 격자 입력 보완: 자동 합계 버튼, 붙여넣기 범위 잘림 알림, CSV 인코딩 안내/선택, CSV(BOM) 내보내기
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.sheetGridInput.autoSum': '자동 합계',
    'hop.sheetGridInput.pasteClamped': '시트 범위를 벗어난 부분은 붙여넣지 않았습니다 ({rows}×{cols}까지)',
    'hop.sheetGridInput.pasteOutside': '붙여넣을 위치가 시트 범위를 벗어났습니다',
    'hop.sheetGridInput.csvLegacyKorean': '한국어 완성형(CP949) 인코딩으로 열었습니다',
    'hop.sheetGridInput.csvUnknownEncoding': '문자 인코딩을 확실히 알 수 없어 UTF-8로 열었습니다',
    'hop.sheetGridInput.csvReopenAsKorean': 'CP949로 다시 열기',
    'hop.sheetGridInput.csvReopenAsUtf8': 'UTF-8로 다시 열기',
    'hop.sheetGridInput.exportCsvBom': 'CSV (UTF-8, BOM 포함)',
  },
  {
    'hop.sheetGridInput.autoSum': 'AutoSum',
    'hop.sheetGridInput.pasteClamped': 'The part outside the sheet was not pasted (up to {rows}×{cols})',
    'hop.sheetGridInput.pasteOutside': 'The paste position is outside the sheet',
    'hop.sheetGridInput.csvLegacyKorean': 'Opened with the Korean legacy encoding (CP949)',
    'hop.sheetGridInput.csvUnknownEncoding': 'The text encoding is unclear; opened as UTF-8',
    'hop.sheetGridInput.csvReopenAsKorean': 'Reopen as CP949',
    'hop.sheetGridInput.csvReopenAsUtf8': 'Reopen as UTF-8',
    'hop.sheetGridInput.exportCsvBom': 'CSV (UTF-8 with BOM)',
  },
);
