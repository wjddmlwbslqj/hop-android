import { defineFeatureCatalog } from '../define';

// 시트 탭 이름 바꾸기 입력창 (spreadsheet/ui/sheet-rename.ts)
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.sheetRename.label': '시트 이름',
    'hop.sheetRename.empty': '시트 이름을 입력하세요.',
    'hop.sheetRename.tooLong': '시트 이름은 {max}자까지 입력할 수 있습니다.',
    'hop.sheetRename.invalidChars': '시트 이름에는 {chars} 문자를 쓸 수 없습니다.',
    'hop.sheetRename.edgeQuote': "시트 이름은 작은따옴표(')로 시작하거나 끝날 수 없습니다.",
    'hop.sheetRename.duplicate': '같은 이름의 시트가 이미 있습니다.',
  },
  {
    'hop.sheetRename.label': 'Sheet name',
    'hop.sheetRename.empty': 'Enter a sheet name.',
    'hop.sheetRename.tooLong': 'A sheet name can have up to {max} characters.',
    'hop.sheetRename.invalidChars': 'A sheet name cannot contain {chars}.',
    'hop.sheetRename.edgeQuote': "A sheet name cannot start or end with an apostrophe (').",
    'hop.sheetRename.duplicate': 'A sheet with this name already exists.',
  },
);
