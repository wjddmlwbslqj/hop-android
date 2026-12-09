import { HOP_APP_ACCENT, TABLE_HEADER_STYLE } from '../../core/hop-brand-colors';
import { recalculateWorkbook } from './calc-engine';
import { parseUserInput } from './number-format';
import {
  cellKey,
  createEmptySheet,
  createWorkbook,
  type CellStyle,
  type Workbook,
  type Worksheet,
} from './workbook-model';

export type SampleWorkbookId = 'blank' | 'sales' | 'budget' | 'grades';

function put(
  sheet: Worksheet,
  row: number,
  col: number,
  raw: string,
  style?: CellStyle,
  note?: string,
): void {
  sheet.cells[cellKey(row, col)] = {
    raw,
    value: raw.startsWith('=') ? null : parseUserInput(raw).value,
    ...(style ? { style } : {}),
    ...(note ? { note } : {}),
  };
}

const HDR_STYLE: CellStyle = {
  bold: true,
  bg: HOP_APP_ACCENT.sheet,
  color: '#FFFFFF',
  hAlign: 'center',
};

const SUB_HDR: CellStyle = {
  bold: true,
  bg: TABLE_HEADER_STYLE.bg,
  color: TABLE_HEADER_STYLE.text,
  borders: { bottom: { style: 'thin', color: HOP_APP_ACCENT.sheet } },
};

const TOTAL_ROW: CellStyle = {
  bold: true,
  bg: '#F1F5F9',
  borders: { top: { style: 'thin', color: '#334155' }, bottom: { style: 'double', color: '#334155' } },
};

export function createSampleWorkbook(id: SampleWorkbookId, lang: 'ko' | 'en' = 'ko'): Workbook {
  const isEn = lang === 'en';
  if (id === 'blank') {
    const wb = createWorkbook(
      isEn ? 'Workbook.xlsx' : '통합 문서.xlsx',
      [createEmptySheet(isEn ? 'Sheet1' : '시트1', 'sheet-1')],
    );
    recalculateWorkbook(wb);
    return wb;
  }

  if (id === 'sales') {
    const s1 = createEmptySheet(isEn ? 'Sales Summary' : '매출 요약', 'sheet-sales');
    s1.colWidths = { 0: 140, 1: 110, 2: 110, 3: 110, 4: 110, 5: 120 };
    s1.freeze = { row: 2, col: 0 };

    put(s1, 0, 0, isEn ? 'Q1-Q4 Product Sales Dashboard' : '분기별 제품 매출 현황', {
      bold: true,
      fontSizePt: 13,
      color: HOP_APP_ACCENT.sheet,
    });
    const cur = isEn ? '$#,##0' : '₩#,##0';
    const headers = isEn
      ? ['Product', 'Q1', 'Q2', 'Q3', 'Q4', 'Annual Total']
      : ['품목', '1분기', '2분기', '3분기', '4분기', '연간 합계'];
    headers.forEach((h, c) => put(s1, 1, c, h, HDR_STYLE));

    const rows: Array<[string, number, number, number, number]> = isEn
      ? [
          ['Alpha Pro', 18400, 21500, 24900, 28300],
          ['Cloud Suite', 12600, 15200, 16800, 19400],
          ['Studio Pack', 9800, 11400, 13200, 14900],
          ['Mobile Addon', 6400, 7900, 9100, 11200],
        ]
      : [
          ['알파 프로', 1840000, 2150000, 2490000, 2830000],
          ['클라우드 팩', 1260000, 1520000, 1680000, 1940000],
          ['스튜디오 에디션', 980000, 1140000, 1320000, 1490000],
          ['모바일 확장', 640000, 790000, 910000, 1120000],
        ];
    rows.forEach((row, idx) => {
      const r = 2 + idx;
      put(s1, r, 0, row[0]);
      put(s1, r, 1, String(row[1]), { numFmt: cur, hAlign: 'right' });
      put(s1, r, 2, String(row[2]), { numFmt: cur, hAlign: 'right' });
      put(s1, r, 3, String(row[3]), { numFmt: cur, hAlign: 'right' });
      put(s1, r, 4, String(row[4]), { numFmt: cur, hAlign: 'right' });
      put(s1, r, 5, `=SUM(B${r + 1}:E${r + 1})`, { bold: true, numFmt: cur, hAlign: 'right' });
    });

    put(s1, 6, 0, isEn ? 'Total' : '총계', TOTAL_ROW);
    for (let c = 1; c <= 5; c += 1) {
      const colLetter = String.fromCharCode(65 + c);
      put(s1, 6, c, `=SUM(${colLetter}3:${colLetter}6)`, { ...TOTAL_ROW, numFmt: cur, hAlign: 'right' });
    }
    put(s1, 7, 0, isEn ? 'Average / SKU' : '품목 평균', SUB_HDR);
    for (let c = 1; c <= 5; c += 1) {
      const colLetter = String.fromCharCode(65 + c);
      put(s1, 7, c, `=AVERAGE(${colLetter}3:${colLetter}6)`, { ...SUB_HDR, numFmt: cur, hAlign: 'right' });
    }

    s1.charts.push({
      id: 'chart-sales',
      type: 'column',
      title: isEn ? 'Quarterly Revenue by Product' : '제품별 분기 매출',
      dataRange: 'A2:E6',
      x: 40,
      y: 250,
      width: 440,
      height: 230,
    });

    const s2 = createEmptySheet(isEn ? 'Targets' : '목표 비교', 'sheet-targets');
    s2.colWidths = { 0: 150, 1: 130, 2: 120 };
    put(s2, 0, 0, isEn ? 'Metric' : '지표', HDR_STYLE);
    put(s2, 0, 1, isEn ? 'Value' : '값', HDR_STYLE);
    put(s2, 1, 0, isEn ? 'Annual Revenue' : '연간 총매출');
    put(s2, 1, 1, isEn ? "='Sales Summary'!F7" : "='매출 요약'!F7", { numFmt: cur, bold: true });
    put(s2, 2, 0, isEn ? 'Best Product Revenue' : '최고 품목 매출');
    put(s2, 2, 1, isEn ? "=MAX('Sales Summary'!F3:F6)" : "=MAX('매출 요약'!F3:F6)", { numFmt: cur });

    const wb = createWorkbook(isEn ? 'Sales Dashboard.xlsx' : '매출 대시보드.xlsx', [s1, s2]);
    recalculateWorkbook(wb);
    return wb;
  }

  if (id === 'budget') {
    const s = createEmptySheet(isEn ? 'Monthly Budget' : '월간 가계부', 'sheet-budget');
    s.colWidths = { 0: 145, 1: 115, 2: 115, 3: 115, 4: 95 };
    s.freeze = { row: 1, col: 0 };
    const cur = isEn ? '$#,##0' : '₩#,##0';

    const headers = isEn
      ? ['Category', 'Budget', 'Actual', 'Remaining', 'Used %']
      : ['항목', '예산', '지출', '잔액', '사용률'];
    headers.forEach((h, c) => put(s, 0, c, h, HDR_STYLE));

    const items: Array<[string, number, number]> = isEn
      ? [
          ['Housing', 1600, 1600],
          ['Groceries', 650, 590],
          ['Utilities', 240, 275],
          ['Transport', 220, 180],
          ['Dining Out', 300, 340],
          ['Savings', 800, 800],
        ]
      : [
          ['주거/관리비', 950000, 950000],
          ['식비', 550000, 485000],
          ['공과금/통신', 210000, 238000],
          ['교통비', 160000, 132000],
          ['문화/여가', 250000, 290000],
          ['저축/투자', 700000, 700000],
        ];
    items.forEach((row, idx) => {
      const r = 1 + idx;
      put(s, r, 0, row[0]);
      put(s, r, 1, String(row[1]), { numFmt: cur, hAlign: 'right' });
      put(s, r, 2, String(row[2]), { numFmt: cur, hAlign: 'right' });
      put(s, r, 3, `=B${r + 1}-C${r + 1}`, { numFmt: cur, hAlign: 'right' });
      put(s, r, 4, `=IFERROR(C${r + 1}/B${r + 1},0)`, { numFmt: '0.0%', hAlign: 'right' });
    });

    put(s, 7, 0, isEn ? 'Total' : '합계', TOTAL_ROW);
    put(s, 7, 1, '=SUM(B2:B7)', { ...TOTAL_ROW, numFmt: cur, hAlign: 'right' });
    put(s, 7, 2, '=SUM(C2:C7)', { ...TOTAL_ROW, numFmt: cur, hAlign: 'right' });
    put(s, 7, 3, '=SUM(D2:D7)', { ...TOTAL_ROW, numFmt: cur, hAlign: 'right' });
    put(s, 7, 4, '=C8/B8', { ...TOTAL_ROW, numFmt: '0.0%', hAlign: 'right' });

    s.conditionalRules.push(
      {
        id: 'cf-used-scale',
        kind: 'colorScale',
        range: { startRow: 1, startCol: 4, endRow: 6, endCol: 4 },
        minColor: '#86EFAC',
        midColor: '#FEF08A',
        maxColor: '#FCA5A5',
      },
      {
        id: 'cf-overspent',
        kind: 'lt',
        range: { startRow: 1, startCol: 3, endRow: 6, endCol: 3 },
        operand: '0',
        bg: '#FEE2E2',
        color: '#B91C1C',
      },
    );

    s.charts.push({
      id: 'chart-budget',
      type: 'bar',
      title: isEn ? 'Budget vs Actual' : '예산 대비 지출',
      dataRange: 'A1:C7',
      x: 40,
      y: 260,
      width: 440,
      height: 220,
    });

    const wb = createWorkbook(isEn ? 'Household Budget.xlsx' : '가계부 예산표.xlsx', [s]);
    recalculateWorkbook(wb);
    return wb;
  }

  // grades
  const s = createEmptySheet(isEn ? 'Gradebook' : '성적표', 'sheet-grades');
  s.colWidths = { 0: 120, 1: 85, 2: 85, 3: 85, 4: 95, 5: 80, 6: 80 };
  s.freeze = { row: 1, col: 0 };
  s.filter = { range: { startRow: 0, startCol: 0, endRow: 6, endCol: 6 }, columns: {} };
  const headers = isEn
    ? ['Student', 'Midterm', 'Final', 'Project', 'Average', 'Grade', 'Rank']
    : ['학생명', '중간고사', '기말고사', '과제', '평균', '등급', '석차'];
  headers.forEach((h, c) => put(s, 0, c, h, HDR_STYLE));

  const students: Array<[string, number, number, number]> = isEn
    ? [
        ['Minjun Kim', 94, 96, 92],
        ['Seoyeon Lee', 88, 91, 95],
        ['Jihoon Park', 76, 82, 84],
        ['Yuna Choi', 91, 89, 93],
        ['Hyunwoo Jung', 68, 74, 79],
        ['Haeun Kang', 97, 95, 98],
      ]
    : [
        ['김민준', 94, 96, 92],
        ['이서연', 88, 91, 95],
        ['박지훈', 76, 82, 84],
        ['최유나', 91, 89, 93],
        ['정현우', 68, 74, 79],
        ['강하은', 97, 95, 98],
      ];
  students.forEach((st, idx) => {
    const r = 1 + idx;
    const rn = r + 1;
    put(s, r, 0, st[0]);
    put(s, r, 1, String(st[1]), { hAlign: 'right' });
    put(s, r, 2, String(st[2]), { hAlign: 'right' });
    put(s, r, 3, String(st[3]), { hAlign: 'right' });
    put(s, r, 4, `=AVERAGE(B${rn}:D${rn})`, { numFmt: '0.0', bold: true, hAlign: 'right' });
    put(s, r, 5, `=IFS(E${rn}>=90,"A",E${rn}>=80,"B",E${rn}>=70,"C",TRUE,"D")`, { hAlign: 'center', bold: true });
    put(s, r, 6, `=RANK(E${rn},$E$2:$E$7)`, { hAlign: 'center' });
  });

  put(s, 7, 0, isEn ? 'Class Avg' : '전체 평균', TOTAL_ROW);
  put(s, 7, 4, '=AVERAGE(E2:E7)', { ...TOTAL_ROW, numFmt: '0.0', hAlign: 'right' });
  put(s, 7, 5, '=COUNTIF(F2:F7,"A")', { ...TOTAL_ROW, hAlign: 'center' });

  s.conditionalRules.push(
    {
      id: 'cf-grades-bar',
      kind: 'dataBar',
      range: { startRow: 1, startCol: 4, endRow: 6, endCol: 4 },
      barColor: 'rgba(16, 124, 65, 0.25)',
    },
    {
      id: 'cf-grade-a',
      kind: 'eq',
      range: { startRow: 1, startCol: 5, endRow: 6, endCol: 5 },
      operand: 'A',
      bg: '#DCFCE7',
      color: '#166534',
    },
  );

  const wb = createWorkbook(isEn ? 'Gradebook.xlsx' : '성적표.xlsx', [s]);
  recalculateWorkbook(wb);
  return wb;
}
