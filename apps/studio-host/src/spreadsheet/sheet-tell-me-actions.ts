/**
 * Tell Me actions of the sheet workspace: one entry per `SHEET_COMMAND_IDS` id.
 *
 * Adding a sheet command: append the id to `SHEET_COMMAND_IDS` and ONE row here (label key, ko + en keywords,
 * category, optional precondition). `sheet-tell-me-actions.test.ts` fails with the list of ids that still lack a row,
 * and an id without a row still shows up (labelled with its id) rather than silently vanishing.
 * Labels reuse the ribbon / registry keys where they read well on their own; the rest live in
 * `hop-i18n/locales/features/tell-me-modes.ts`.
 */
import type { ActionCategory, ActionNeed, ModeActionDef } from '../host/wordcraft/tell-me-modes';
import { SHEET_COMMAND_IDS, type SheetCommandId } from './sheet-command-ids';

interface SheetActionRow {
  labelKey: string;
  /** Korean + English words people type for it */
  keywords: string;
  category: ActionCategory;
  shortcut?: string;
  needs?: ActionNeed;
}

const CHART_WORDS = '차트 그래프 삽입 만들기 chart graph insert create plot';

export const SHEET_ACTION_ROWS: Readonly<Partial<Record<SheetCommandId, SheetActionRow>>> = {
  'sheet:find': { labelKey: 'hop.tellMeModes.sheetFind', category: 'edit', shortcut: 'Ctrl+F', keywords: '찾기 검색 find search lookup' },
  'sheet:replace': { labelKey: 'hop.tellMeModes.sheetReplace', category: 'edit', shortcut: 'Ctrl+H', keywords: '바꾸기 찾아 바꾸기 치환 replace substitute' },
  'sheet:send-table-to-slide': {
    labelKey: 'hop.sheetSend.cmdTableToSlide',
    category: 'send',
    needs: 'data',
    keywords: '표 보내기 슬라이드 발표 프레젠테이션 table send slide presentation export',
  },
  'sheet:send-chart-to-slide': {
    labelKey: 'hop.sheetSend.cmdChartToSlide',
    category: 'send',
    needs: 'chart',
    keywords: '차트 보내기 슬라이드 발표 프레젠테이션 chart send slide presentation export',
  },
  'sheet:send-chart-to-doc': {
    labelKey: 'hop.sheetSend.cmdChartToDoc',
    category: 'send',
    needs: 'chart',
    keywords: '차트 보내기 문서 한글 워드 chart send document word hangul export',
  },
  'sheet:send-table-to-doc': {
    labelKey: 'hop.sheet.insertToDoc',
    category: 'send',
    needs: 'data',
    keywords: '표 보내기 문서 삽입 한글 워드 table send insert document word hangul',
  },
  'sheet:save-xlsx': { labelKey: 'hop.sheet.exportXlsx', category: 'file', keywords: '저장 내보내기 엑셀 통합 문서 xlsx save export excel workbook' },
  'sheet:convert-format': { labelKey: 'hop.xlsLegacy.tellMeConvert', category: 'file', keywords: '형식 변환 다른 형식으로 저장 xls xlsx 97 convert format save as legacy' },
  'sheet:save-csv': { labelKey: 'hop.tellMeModes.sheetSaveCsv', category: 'file', keywords: '저장 내보내기 쉼표 csv save export comma separated text' },
  'sheet:undo': { labelKey: 'hop.tellMeModes.sheetUndo', category: 'edit', shortcut: 'Ctrl+Z', keywords: '실행 취소 되돌리기 undo revert' },
  'sheet:redo': { labelKey: 'hop.tellMeModes.sheetRedo', category: 'edit', shortcut: 'Ctrl+Y', keywords: '다시 실행 redo repeat' },
  'sheet:sort-asc': {
    labelKey: 'hop.sheet.sortAsc',
    category: 'data',
    needs: 'data',
    keywords: '정렬 오름차순 가나다 작은 순서 sort ascending a to z order smallest first',
  },
  'sheet:sort-desc': {
    labelKey: 'hop.sheet.sortDesc',
    category: 'data',
    needs: 'data',
    keywords: '정렬 내림차순 큰 순서 sort descending z to a order largest first',
  },
  'sheet:filter': { labelKey: 'hop.sheet.filter', category: 'data', needs: 'data', keywords: '필터 거르기 자동 필터 조건 filter autofilter narrow criteria' },
  'sheet:freeze-top': { labelKey: 'hop.sheet.freezeTop', category: 'view', keywords: '틀 고정 첫 행 머리글 freeze panes top row header' },
  'sheet:freeze-col': { labelKey: 'hop.sheet.freezeCol', category: 'view', keywords: '틀 고정 첫 열 freeze panes first column' },
  'sheet:freeze-selection': { labelKey: 'hop.sheet.freezeSelection', category: 'view', keywords: '틀 고정 선택 위치 freeze panes selection cursor' },
  'sheet:unfreeze': { labelKey: 'hop.sheet.unfreeze', category: 'view', keywords: '틀 고정 취소 해제 unfreeze panes release' },
  'sheet:chart-column': { labelKey: 'hop.tellMeModes.sheetChartColumn', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 세로 막대 column vertical bar` },
  'sheet:chart-bar': { labelKey: 'hop.tellMeModes.sheetChartBar', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 가로 막대 bar horizontal` },
  'sheet:chart-line': { labelKey: 'hop.tellMeModes.sheetChartLine', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 꺾은선 선 추세 line trend` },
  'sheet:chart-area': { labelKey: 'hop.tellMeModes.sheetChartArea', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 영역 area` },
  'sheet:chart-pie': { labelKey: 'hop.tellMeModes.sheetChartPie', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 원형 파이 비율 pie share` },
  'sheet:chart-doughnut': { labelKey: 'hop.tellMeModes.sheetChartDoughnut', category: 'chart', needs: 'chart-data', keywords: `${CHART_WORDS} 도넛 원형 doughnut donut ring` },
  'sheet:autosum': { labelKey: 'hop.tellMeModes.sheetAutosum', category: 'data', keywords: '합계 자동 합계 더하기 총합 수식 sum total autosum add formula' },
  'sheet:cards-view': { labelKey: 'hop.sheet.cardsView', category: 'view', keywords: '카드 보기 모바일 목록 cards view mobile list' },
  'sheet:gridlines': { labelKey: 'hop.sheet.gridlines', category: 'view', keywords: '눈금선 격자 선 gridlines grid lines' },
  'sheet:show-formulas': { labelKey: 'hop.sheet.showFormulas', category: 'view', keywords: '수식 표시 보기 formulas show display' },
  'sheet:add-sheet': { labelKey: 'hop.sheet.addSheet', category: 'edit', keywords: '시트 추가 새 시트 탭 워크시트 add sheet new tab worksheet' },
  'sheet:merge': { labelKey: 'hop.sheet.merge', category: 'edit', keywords: '병합 셀 합치기 가운데 merge cells combine center' },
  'sheet:insert-row': { labelKey: 'hop.sheet.insertRow', category: 'edit', keywords: '행 삽입 추가 줄 insert row add line' },
  'sheet:delete-row': { labelKey: 'hop.sheet.deleteRow', category: 'edit', keywords: '행 삭제 지우기 줄 delete remove row line' },
  'sheet:insert-col': { labelKey: 'hop.sheet.insertCol', category: 'edit', keywords: '열 삽입 추가 칸 insert column add' },
  'sheet:delete-col': { labelKey: 'hop.sheet.deleteCol', category: 'edit', keywords: '열 삭제 지우기 칸 delete remove column' },
  'sheet:print': { labelKey: 'hop.sheetPrint.cmdPrint', category: 'print', shortcut: 'Ctrl+P', keywords: '인쇄 프린트 pdf 저장 print save as pdf' },
  'sheet:print-selection': {
    labelKey: 'hop.sheetPrint.cmdPrintSelection',
    category: 'print',
    shortcut: 'Ctrl+Shift+P',
    keywords: '선택 영역 인쇄 프린트 print selection range',
  },
  'sheet:stats': {
    labelKey: 'hop.sheetInsights.cmdStats',
    category: 'tools',
    keywords: '시트 통계 통계 창 셀 개수 사용한 셀 수식 개수 차트 개수 합계 평균 선택 영역 요약 숨은 행 오류 값 현황 단어 수 글자 수 word count sheet statistics stats window used cells formulas charts sum average count selection summary hidden rows errors overview',
  },
  'sheet:read-aloud': {
    labelKey: 'hop.sheetInsights.cmdRead',
    category: 'tools',
    keywords: '시트 읽기 소리 내어 읽기 낭독 읽어 주기 음성 행 읽기 선택 영역 시트 전체 머리글 값 TTS read sheet aloud speak text to speech narrate rows selection whole sheet header value voice',
  },
  'sheet:stop-read-aloud': {
    labelKey: 'hop.sheetInsights.cmdStop',
    category: 'tools',
    needs: 'reading',
    keywords: '시트 읽기 멈추기 낭독 중지 정지 읽기 끝내기 소리 끄기 stop reading sheet stop speaking end read aloud silence',
  },
  'sheet:dark-mode': { labelKey: 'hop.sheetView.cmdDarkMode', category: 'view', keywords: '어두운 모드 다크 야간 밤 dark mode night theme' },
  'sheet:focus-mode': { labelKey: 'hop.sheetView.cmdFocusMode', category: 'view', keywords: '집중 모드 전체 화면 방해 금지 focus mode distraction free fullscreen' },
};

/** Fallback for an id that has no row yet: still offered, labelled with its id (the completeness test names it). */
function fallbackAction(id: string): ModeActionDef {
  return { id, labelKey: id, category: 'edit', keywords: id.replace(/[:_-]/g, ' ') };
}

export function buildSheetActionDefs(): ModeActionDef[] {
  return SHEET_COMMAND_IDS.map((id) => {
    const row = SHEET_ACTION_ROWS[id];
    return row ? { id, ...row } : fallbackAction(id);
  });
}
