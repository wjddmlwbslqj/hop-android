import {
  BUILTIN_DOCX_STYLES,
  DEFAULT_DOCX_PAGE_SETUP,
  type DocxBlock,
  type DocxDocument,
  type DocxParagraph,
  type DocxRun,
  type DocxRunStyle,
  type DocxTable,
  type DocxTableRow,
} from '../docx/docx-model';
import type { DocxExportWasm } from '../docx/docx-export';

const MD_EXT_RE = /\.(md|markdown|txt)$/i;
const DEFAULT_FONT = '맑은 고딕';

export function isMarkdownOrTextFileName(fileName: string): boolean {
  return MD_EXT_RE.test(fileName.trim().split(/[?#]/, 1)[0] ?? '');
}

function parseJsonValue<T>(raw: unknown, fallback: T): T {
  if (raw === undefined || raw === null) return fallback;
  if (typeof raw === 'string') {
    try {
      return JSON.parse(raw) as T;
    } catch {
      return fallback;
    }
  }
  return raw as T;
}

function parseInlineMarkdownRuns(line: string, baseStyle: DocxRunStyle = {}): DocxRun[] {
  const tokenRe = /(\*\*[^*]+\*\*|\*[^*]+\*|~~[^~]+~~|`[^`]+`)/g;
  const runs: DocxRun[] = [];
  let lastIdx = 0;

  for (const match of line.matchAll(tokenRe)) {
    const idx = match.index ?? 0;
    if (idx > lastIdx) {
      runs.push({ text: line.slice(lastIdx, idx), style: { fontFamily: DEFAULT_FONT, ...baseStyle } });
    }
    const token = match[0];
    if (token.startsWith('**')) {
      runs.push({
        text: token.slice(2, -2),
        style: { fontFamily: DEFAULT_FONT, ...baseStyle, bold: true },
      });
    } else if (token.startsWith('~~')) {
      runs.push({
        text: token.slice(2, -2),
        style: { fontFamily: DEFAULT_FONT, ...baseStyle, strikethrough: true },
      });
    } else if (token.startsWith('`')) {
      runs.push({
        text: token.slice(1, -1),
        style: { ...baseStyle, fontFamily: 'Consolas', highlightColor: '#f3f4f6' },
      });
    } else {
      runs.push({
        text: token.slice(1, -1),
        style: { fontFamily: DEFAULT_FONT, ...baseStyle, italic: true },
      });
    }
    lastIdx = idx + token.length;
  }

  if (lastIdx < line.length) {
    runs.push({ text: line.slice(lastIdx), style: { fontFamily: DEFAULT_FONT, ...baseStyle } });
  }
  return runs.length > 0 ? runs : [{ text: '', style: { fontFamily: DEFAULT_FONT, ...baseStyle } }];
}

function isTableDividerRow(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed.includes('|') || !trimmed.includes('-')) return false;
  return /^\|?(\s*:?-{3,}:?\s*\|)+\s*:?-{3,}:?\s*\|?$/.test(trimmed) ||
    /^\|(\s*:?-{3,}:?\s*\|)+$/.test(trimmed);
}

function splitTableCells(line: string): string[] {
  const inner = line.trim().replace(/^\|/, '').replace(/\|$/, '');
  return inner.split('|').map((cell) => cell.trim());
}

function makeTable(rowLines: string[]): DocxTable {
  const parsedRows: string[][] = [];
  let hasHeader = false;
  for (let i = 0; i < rowLines.length; i += 1) {
    if (i === 1 && isTableDividerRow(rowLines[i])) {
      hasHeader = true;
      continue;
    }
    parsedRows.push(splitTableCells(rowLines[i]));
  }
  const colCount = Math.max(1, ...parsedRows.map((r) => r.length));
  const rows: DocxTableRow[] = parsedRows.map((cells, rIdx) => ({
    cells: Array.from({ length: colCount }, (_, cIdx) => ({
      colSpan: 1,
      rowSpan: 1,
      mergedSkip: false,
      paragraphs: [
        {
          kind: 'paragraph' as const,
          style: { alignment: 'left', lineSpacingPercent: 115 },
          runs: parseInlineMarkdownRuns(cells[cIdx] ?? '', {
            fontSizeHu: 1050,
            ...(hasHeader && rIdx === 0 ? { bold: true } : {}),
          }),
        },
      ],
    })),
  }));
  return { kind: 'table', rows };
}

export function parseMarkdownToDocxDoc(input: string, isPlainText = false): DocxDocument {
  const lines = input.replace(/\r\n?/g, '\n').split('\n');
  if (isPlainText) {
    const blocks: DocxParagraph[] = lines.map((line) => ({
      kind: 'paragraph',
      style: { alignment: 'left', lineSpacingPercent: 115 },
      runs: [{ text: line, style: { fontFamily: DEFAULT_FONT, fontSizeHu: 1100 } }],
    }));
    return {
      pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP },
      blocks: blocks.length > 0 ? blocks : [{ kind: 'paragraph', style: {}, runs: [] }],
    };
  }

  const blocks: DocxBlock[] = [];
  let inCodeFence = false;
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    if (line.trim().startsWith('```')) {
      inCodeFence = !inCodeFence;
      i += 1;
      continue;
    }
    if (inCodeFence) {
      blocks.push({
        kind: 'paragraph',
        style: { marginLeftHu: 1000, lineSpacingPercent: 115 },
        runs: [{ text: line, style: { fontFamily: 'Consolas', fontSizeHu: 1000 } }],
      });
      i += 1;
      continue;
    }

    if (line.trim().startsWith('|') && i + 1 < lines.length && isTableDividerRow(lines[i + 1])) {
      const tableLines: string[] = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        tableLines.push(lines[i]);
        i += 1;
      }
      blocks.push(makeTable(tableLines));
      continue;
    }

    const headingMatch = /^(#{1,4})\s+(.+)$/.exec(line);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const preset =
        level === 1
          ? BUILTIN_DOCX_STYLES.Heading1
          : level === 2
            ? BUILTIN_DOCX_STYLES.Heading2
            : BUILTIN_DOCX_STYLES.Heading3;
      blocks.push({
        kind: 'paragraph',
        style: { ...preset.para },
        runs: parseInlineMarkdownRuns(headingMatch[2].trim(), preset.run),
      });
      i += 1;
      continue;
    }

    if (/^\s*([-*_])\1{2,}\s*$/.test(line)) {
      blocks.push({
        kind: 'paragraph',
        style: { spacingBeforeHu: 600, spacingAfterHu: 600 },
        runs: [{ text: '────────────────────────────────────────', style: { fontFamily: DEFAULT_FONT, fontSizeHu: 900, textColor: '#9ca3af' } }],
      });
      i += 1;
      continue;
    }

    const bulletMatch = /^\s*[-*+]\s+(.+)$/.exec(line);
    if (bulletMatch) {
      blocks.push({
        kind: 'paragraph',
        style: { marginLeftHu: 1200, lineSpacingPercent: 120, spacingAfterHu: 250 },
        runs: parseInlineMarkdownRuns(`• ${bulletMatch[1]}`, { fontSizeHu: 1100 }),
      });
      i += 1;
      continue;
    }

    const quoteMatch = /^>\s*(.*)$/.exec(line);
    if (quoteMatch) {
      blocks.push({
        kind: 'paragraph',
        style: { marginLeftHu: 1600, lineSpacingPercent: 120, spacingAfterHu: 300 },
        runs: parseInlineMarkdownRuns(quoteMatch[1], { fontSizeHu: 1100, italic: true, textColor: '#4b5563' }),
      });
      i += 1;
      continue;
    }

    if (!line.trim()) {
      if (blocks.length > 0) {
        blocks.push({ kind: 'paragraph', style: { lineSpacingPercent: 115 }, runs: [] });
      }
      i += 1;
      continue;
    }

    blocks.push({
      kind: 'paragraph',
      style: { alignment: 'left', lineSpacingPercent: 115, spacingAfterHu: 300 },
      runs: parseInlineMarkdownRuns(line, { fontSizeHu: 1100 }),
    });
    i += 1;
  }

  return {
    pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP },
    blocks: blocks.length > 0 ? blocks : [{ kind: 'paragraph', style: {}, runs: [] }],
  };
}

function wrapMarkdownRun(text: string, props: Record<string, unknown>, isHeading: boolean): string {
  const clean = text.replace(/[\u0000-\u0008\u000b-\u001f\ufffc]/g, '');
  if (!clean) return '';
  let out = clean;
  if (props.strikethrough === true) out = `~~${out}~~`;
  if (props.italic === true) out = `*${out}*`;
  if (props.bold === true && !isHeading) out = `**${out}**`;
  return out;
}

export function exportWasmToMarkdown(wasm: DocxExportWasm): string {
  const doc = (wasm.doc ?? wasm) as DocxExportWasm;
  const pageCount = Math.max(1, wasm.pageCount || 1);
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);

  const tablesByPara = new Map<string, number[]>();
  const seenTables = new Set<string>();
  for (let page = 0; page < pageCount; page += 1) {
    const layout = parseJsonValue<{
      controls?: Array<{ type: string; secIdx?: number; paraIdx?: number; controlIdx?: number; cellPath?: unknown[]; headerFooter?: unknown }>;
    }>(doc.getPageControlLayout?.(page), {});
    for (const ctrl of layout.controls ?? []) {
      if (ctrl.type !== 'table' || ctrl.headerFooter || (ctrl.cellPath && ctrl.cellPath.length > 0)) continue;
      if (typeof ctrl.secIdx !== 'number' || typeof ctrl.paraIdx !== 'number' || typeof ctrl.controlIdx !== 'number') continue;
      const key = `${ctrl.secIdx}:${ctrl.paraIdx}:${ctrl.controlIdx}`;
      if (seenTables.has(key)) continue;
      seenTables.add(key);
      const paraKey = `${ctrl.secIdx}:${ctrl.paraIdx}`;
      const list = tablesByPara.get(paraKey) ?? [];
      list.push(ctrl.controlIdx);
      tablesByPara.set(paraKey, list);
    }
  }

  const lines: string[] = [];
  for (let sec = 0; sec < sectionCount; sec += 1) {
    const paraCount = doc.getParagraphCount(sec);
    for (let para = 0; para < paraCount; para += 1) {
      const len = doc.getParagraphLength(sec, para);
      const text = len > 0 ? doc.getTextRange(sec, para, 0, len) : '';
      const tableIndices = tablesByPara.get(`${sec}:${para}`) ?? [];

      if (len > 0) {
        const firstProps = parseJsonValue<Record<string, unknown>>(doc.getCharPropertiesAt?.(sec, para, 0), {});
        const firstSize = Number(firstProps.fontSize ?? 1100);
        const firstBold = firstProps.bold === true;
        const headingPrefix =
          firstSize >= 1800 ? '# ' : firstSize >= 1500 ? '## ' : firstSize >= 1250 && firstBold ? '### ' : '';

        const runs = parseJsonValue<Array<{ startOffset: number; endOffset: number }>>(
          doc.getCharShapeRuns?.(sec, para, 0, len),
          [{ startOffset: 0, endOffset: len }],
        );
        const formatted = runs
          .map((run) => {
            const slice = text.slice(run.startOffset, run.endOffset);
            const props = parseJsonValue<Record<string, unknown>>(doc.getCharPropertiesAt?.(sec, para, run.startOffset), {});
            return wrapMarkdownRun(slice, props, headingPrefix.length > 0);
          })
          .join('');
        if (formatted.startsWith('• ')) {
          lines.push(`- ${formatted.slice(2)}`);
        } else {
          lines.push(`${headingPrefix}${formatted}`);
        }
      } else if (tableIndices.length === 0 && para > 0 && para < paraCount - 1) {
        lines.push('');
      }

      for (const ci of tableIndices) {
        const bboxes = parseJsonValue<Array<{ row?: number; col?: number; rowSpan?: number; colSpan?: number }>>(
          doc.getTableCellBboxes?.(sec, para, ci),
          [],
        );
        if (bboxes.length === 0) continue;
        const maxRow = Math.max(...bboxes.map((b) => Number(b.row ?? 0) + Number(b.rowSpan ?? 1) - 1));
        const maxCol = Math.max(...bboxes.map((b) => Number(b.col ?? 0) + Number(b.colSpan ?? 1) - 1));
        const grid: string[][] = Array.from({ length: maxRow + 1 }, () => Array(maxCol + 1).fill(''));
        bboxes.forEach((cell, cellIdx) => {
          const cpCount = doc.getCellParagraphCount?.(sec, para, ci, cellIdx) ?? 0;
          const cellText: string[] = [];
          for (let cp = 0; cp < cpCount; cp += 1) {
            const cpLen = doc.getCellParagraphLength?.(sec, para, ci, cellIdx, cp) ?? 0;
            if (cpLen > 0) cellText.push(doc.getTextInCell?.(sec, para, ci, cellIdx, cp, 0, cpLen) ?? '');
          }
          const r = Number(cell.row ?? 0);
          const c = Number(cell.col ?? 0);
          if (r < grid.length && c < grid[r].length) {
            grid[r][c] = cellText.join(' ').replace(/\|/g, '\\|').trim();
          }
        });
        if (grid.length > 0) {
          lines.push('');
          lines.push(`| ${grid[0].join(' | ')} |`);
          lines.push(`| ${grid[0].map(() => '---').join(' | ')} |`);
          for (let r = 1; r < grid.length; r += 1) {
            lines.push(`| ${grid[r].join(' | ')} |`);
          }
          lines.push('');
        }
      }
    }
  }

  return `${lines.join('\n').replace(/\n{3,}/g, '\n\n').trimEnd()}\n`;
}
