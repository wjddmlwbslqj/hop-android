import type { DocParagraph, DocReadStats } from './doc-model';

const PARAGRAPH_END = '\r';
const CELL_MARK = '\x07';
const PAGE_BREAK = '\x0c';
const LINE_BREAK = '\x0b';
const FIELD_BEGIN = '\x13';
const FIELD_SEPARATOR = '\x14';
const FIELD_END = '\x15';
const PICTURE_MARKS = new Set(['\x01', '\x08']);
const NOTE_MARKS = new Set(['\x02', '\x05']);
const NON_BREAKING_HYPHEN = '\x1e';

interface SplitState {
  paragraphs: DocParagraph[];
  current: string;
  pageBreakPending: boolean;
  lastWasCellEnd: boolean;
  fieldStack: ('instruction' | 'result')[];
  stats: Omit<DocReadStats, 'hasHeadersOrNotes'>;
}

function flushParagraph(state: SplitState): void {
  const text = state.current;
  state.paragraphs.push({ runs: text ? [{ text }] : [], ...(state.pageBreakPending ? { pageBreakBefore: true } : {}) });
  state.current = '';
  state.pageBreakPending = false;
}

function handleCellMark(state: SplitState): void {
  if (state.lastWasCellEnd) {
    state.current = state.current.replace(/\t$/, '');
    flushParagraph(state);
    state.lastWasCellEnd = false;
    return;
  }
  state.current += '\t';
  state.stats.tableCells += 1;
  state.lastWasCellEnd = true;
}

function handleFieldChar(state: SplitState, ch: string): void {
  if (ch === FIELD_BEGIN) {
    state.fieldStack.push('instruction');
    state.stats.fields += 1;
  } else if (ch === FIELD_SEPARATOR) {
    if (state.fieldStack.length > 0) state.fieldStack[state.fieldStack.length - 1] = 'result';
  } else {
    state.fieldStack.pop();
  }
}

function handleControl(state: SplitState, ch: string): boolean {
  if (ch === PARAGRAPH_END) flushParagraph(state);
  else if (ch === CELL_MARK) { handleCellMark(state); return true; }
  else if (ch === PAGE_BREAK) {
    if (state.current) flushParagraph(state);
    state.pageBreakPending = true;
  } else if (ch === LINE_BREAK) flushParagraph(state);
  else if (PICTURE_MARKS.has(ch)) state.stats.pictures += 1;
  else if (NOTE_MARKS.has(ch)) state.stats.noteReferences += 1;
  else if (ch === NON_BREAKING_HYPHEN) state.current += '-';
  return false;
}

function isControlChar(ch: string): boolean {
  return ch < ' ' && ch !== '\t';
}

/** Splits .doc main-document text into paragraphs, keeping field results and dropping field instructions. */
export function splitDocText(text: string): { paragraphs: DocParagraph[]; stats: Omit<DocReadStats, 'hasHeadersOrNotes'> } {
  const state: SplitState = {
    paragraphs: [], current: '', pageBreakPending: false, lastWasCellEnd: false, fieldStack: [],
    stats: { tableCells: 0, pictures: 0, fields: 0, noteReferences: 0 },
  };
  for (const ch of text) {
    if (ch === FIELD_BEGIN || ch === FIELD_SEPARATOR || ch === FIELD_END) {
      handleFieldChar(state, ch);
      continue;
    }
    if (state.fieldStack.includes('instruction')) continue;
    const endedCell = isControlChar(ch) ? handleControl(state, ch) : ((state.current += ch), false);
    if (!endedCell) state.lastWasCellEnd = false;
  }
  if (state.current || state.pageBreakPending) flushParagraph(state);
  return { paragraphs: state.paragraphs, stats: state.stats };
}
