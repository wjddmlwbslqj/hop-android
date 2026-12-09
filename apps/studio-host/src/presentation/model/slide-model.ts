import { t } from '../../hop-i18n';
import { getSlideTheme, type SlideTheme, type SlideThemeId } from './themes';

export type SlideAspectRatio = '16:9' | '4:3';
export type SlideLayoutKind = 'title' | 'title-content' | 'section' | 'two-column' | 'blank';
export type SlideTransitionType = 'none' | 'fade' | 'push' | 'wipe' | 'zoom' | 'morph';
export type ElementAnimationEffect = 'none' | 'appear' | 'fadeIn' | 'flyIn' | 'zoomIn';
export type TextAlign = 'left' | 'center' | 'right';
export type VerticalAlign = 'top' | 'middle' | 'bottom';
/** `column` = vertical bars, `bar` = horizontal bars (UI labels: 세로 막대 / 가로 막대). */
export type SlideChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';

/** Pie and doughnut charts draw (and are written for) the first series only. */
export function isCircularChartType(type: SlideChartType): boolean {
  return type === 'pie' || type === 'doughnut';
}

export type ShapePreset =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'rightArrow'
  | 'leftArrow'
  | 'upArrow'
  | 'downArrow'
  | 'star5'
  | 'callout'
  | 'line'
  | 'arrowLine';

export interface TextRun {
  text: string;
  fontSize?: number;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
}

export interface TextParagraph {
  runs: TextRun[];
  align?: TextAlign;
  bullet?: 'none' | 'bullet' | 'number';
  lineHeight?: number;
  /**
   * Outline / indent level (0 = top level, max 8). Absent means 0. Written to PPTX as `lvl` +
   * `marL`/`indent` and read back; renderers that do not know it simply show a flat list.
   */
  level?: number;
}

export interface SlideTableCell {
  text: string;
  fill?: string;
  color?: string;
  bold?: boolean;
  align?: TextAlign;
}

export interface SlideTableRow {
  cells: SlideTableCell[];
  height?: number;
}

export interface SlideChartSeries {
  name: string;
  color: string;
  values: number[];
}

export interface SlideElementBase {
  id: string;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  opacity: number;
  zIndex: number;
  animation: ElementAnimationEffect;
  locked?: boolean;
}

export interface TextElement extends SlideElementBase {
  kind: 'text';
  paragraphs: TextParagraph[];
  fill?: string;
  stroke?: string;
  strokeWidth?: number;
  verticalAlign: VerticalAlign;
}

export interface ShapeElement extends SlideElementBase {
  kind: 'shape';
  preset: ShapePreset;
  fill: string;
  fillGradient?: { from: string; to: string; angleDeg: number };
  stroke: string;
  strokeWidth: number;
  shadow?: boolean;
  paragraphs: TextParagraph[];
  verticalAlign: VerticalAlign;
}

export interface ImageElement extends SlideElementBase {
  kind: 'image';
  dataUrl: string;
  mime: string;
  alt?: string;
  stroke?: string;
  strokeWidth?: number;
}

export interface TableElement extends SlideElementBase {
  kind: 'table';
  rows: SlideTableRow[];
  colWidths: number[];
  borderColor: string;
  headerRow?: boolean;
  stripedRows?: boolean;
}

/** How the series of a column / bar / line / area chart combine (absent = `clustered`); pie / doughnut ignore it. */
export type SlideChartGrouping = 'clustered' | 'stacked' | 'percentStacked';

export interface ChartElement extends SlideElementBase {
  kind: 'chart';
  chartType: SlideChartType;
  title: string;
  categories: string[];
  series: SlideChartSeries[];
  showLegend: boolean;
  /** Stacking read from / written to the PPTX chart part (`c:grouping`); absent = clustered. */
  grouping?: SlideChartGrouping;
  /** `c:gapWidth` (0..500) / `c:overlap` (-100..100) of a bar chart, kept so a re-save does not change the spacing. */
  gapWidth?: number;
  overlap?: number;
}

export type SlideElement = TextElement | ShapeElement | ImageElement | TableElement | ChartElement;

export interface Slide {
  id: string;
  title: string;
  layout: SlideLayoutKind;
  bg?: string;
  bgGradient?: { from: string; to: string; angleDeg: number };
  transition: SlideTransitionType;
  transitionMs: number;
  notes: string;
  elements: SlideElement[];
}

export interface PresentationDeck {
  title: string;
  aspectRatio: SlideAspectRatio;
  slideWidthPt: number;
  slideHeightPt: number;
  themeId: SlideThemeId;
  slides: Slide[];
  activeSlideIndex: number;
}

export const EMU_PER_PT = 12700;

export function ptToEmu(pt: number): number {
  return Math.round(pt * EMU_PER_PT);
}

export function emuToPt(emu: number): number {
  return emu / EMU_PER_PT;
}

export function aspectDimensionsPt(aspect: SlideAspectRatio): { widthPt: number; heightPt: number } {
  return aspect === '4:3' ? { widthPt: 720, heightPt: 540 } : { widthPt: 960, heightPt: 540 };
}

let idCounter = 1;
export function createId(prefix = 'el'): string {
  idCounter += 1;
  return `${prefix}-${Date.now().toString(36)}-${idCounter.toString(36)}`;
}

export function cloneDeck(deck: PresentationDeck): PresentationDeck {
  return JSON.parse(JSON.stringify(deck)) as PresentationDeck;
}

export class DeckHistory {
  private undoStack: PresentationDeck[] = [];
  private redoStack: PresentationDeck[] = [];

  constructor(private readonly maxEntries = 60) {}

  push(snapshot: PresentationDeck): void {
    this.undoStack.push(cloneDeck(snapshot));
    if (this.undoStack.length > this.maxEntries) this.undoStack.shift();
    this.redoStack = [];
  }

  canUndo(): boolean { return this.undoStack.length > 0; }
  canRedo(): boolean { return this.redoStack.length > 0; }

  undo(current: PresentationDeck): PresentationDeck | null {
    const prev = this.undoStack.pop();
    if (!prev) return null;
    this.redoStack.push(cloneDeck(current));
    return prev;
  }

  redo(current: PresentationDeck): PresentationDeck | null {
    const next = this.redoStack.pop();
    if (!next) return null;
    this.undoStack.push(cloneDeck(current));
    return next;
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }
}

export function paragraphsToPlainText(paragraphs: TextParagraph[]): string {
  return paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
}

export function plainTextToParagraphs(text: string, template?: TextParagraph): TextParagraph[] {
  const sampleRun = template?.runs[0] ?? {};
  const lines = text.split(/\r?\n/);
  return (lines.length ? lines : ['']).map((line) => ({
    align: template?.align ?? 'left',
    bullet: template?.bullet ?? 'none',
    lineHeight: template?.lineHeight ?? 1.25,
    runs: [{ ...sampleRun, text: line }],
  }));
}

function nextZIndex(slide?: Slide): number {
  if (!slide || slide.elements.length === 0) return 1;
  return Math.max(...slide.elements.map((el) => el.zIndex)) + 1;
}

export function createTextElement(
  opts: Partial<TextElement> & { text?: string; fontSize?: number; color?: string; bold?: boolean; align?: TextAlign; bullet?: 'none' | 'bullet' | 'number' },
): TextElement {
  const fontSize = opts.fontSize ?? 20;
  const paragraphs: TextParagraph[] = opts.paragraphs ?? [
    {
      align: opts.align ?? 'left',
      bullet: opts.bullet ?? 'none',
      lineHeight: 1.25,
      runs: [{ text: opts.text ?? t('hop.brandingLeaks.textPlaceholder'), fontSize, fontFamily: '맑은 고딕', bold: Boolean(opts.bold), color: opts.color ?? '#1E293B' }],
    },
  ];
  return {
    kind: 'text',
    id: opts.id ?? createId('txt'),
    name: opts.name ?? t('hop.brandingLeaks.nameTextBox'),
    x: opts.x ?? 80,
    y: opts.y ?? 140,
    w: opts.w ?? 360,
    h: opts.h ?? 72,
    rotation: opts.rotation ?? 0,
    opacity: opts.opacity ?? 1,
    zIndex: opts.zIndex ?? 1,
    animation: opts.animation ?? 'none',
    verticalAlign: opts.verticalAlign ?? 'top',
    ...(opts.fill ? { fill: opts.fill } : {}),
    ...(opts.stroke ? { stroke: opts.stroke } : {}),
    ...(opts.strokeWidth !== undefined ? { strokeWidth: opts.strokeWidth } : {}),
    paragraphs,
  };
}

export function createShapeElement(
  preset: ShapePreset,
  theme: SlideTheme,
  opts: Partial<ShapeElement> & { text?: string; textColor?: string } = {},
): ShapeElement {
  const isLine = preset === 'line' || preset === 'arrowLine';
  return {
    kind: 'shape',
    id: opts.id ?? createId('shp'),
    name: opts.name ?? t('hop.brandingLeaks.nameShape', { preset }),
    preset,
    x: opts.x ?? 180,
    y: opts.y ?? 160,
    w: opts.w ?? (isLine ? 220 : 180),
    h: opts.h ?? (isLine ? 32 : 120),
    rotation: opts.rotation ?? 0,
    opacity: opts.opacity ?? 1,
    zIndex: opts.zIndex ?? 1,
    animation: opts.animation ?? 'none',
    fill: opts.fill ?? (isLine ? 'none' : theme.accent1),
    ...(opts.fillGradient ? { fillGradient: opts.fillGradient } : {}),
    stroke: opts.stroke ?? (isLine ? theme.accent1 : theme.shapeStroke),
    strokeWidth: opts.strokeWidth ?? (isLine ? 3 : 1.5),
    shadow: opts.shadow ?? false,
    verticalAlign: opts.verticalAlign ?? 'middle',
    paragraphs: opts.paragraphs ?? (opts.text
      ? [{ align: 'center', bullet: 'none', lineHeight: 1.2, runs: [{ text: opts.text, fontSize: 16, fontFamily: theme.bodyFont, bold: true, color: opts.textColor ?? '#FFFFFF' }] }]
      : []),
  };
}

export function createImageElement(
  dataUrl: string,
  mime: string,
  opts: Partial<ImageElement> = {},
): ImageElement {
  return {
    kind: 'image',
    id: opts.id ?? createId('img'),
    name: opts.name ?? t('hop.brandingLeaks.nameImage'),
    dataUrl,
    mime,
    x: opts.x ?? 140,
    y: opts.y ?? 120,
    w: opts.w ?? 320,
    h: opts.h ?? 220,
    rotation: opts.rotation ?? 0,
    opacity: opts.opacity ?? 1,
    zIndex: opts.zIndex ?? 1,
    animation: opts.animation ?? 'none',
    ...(opts.alt ? { alt: opts.alt } : {}),
    ...(opts.stroke ? { stroke: opts.stroke } : {}),
    ...(opts.strokeWidth !== undefined ? { strokeWidth: opts.strokeWidth } : {}),
  };
}

/** Content of a table inserted without data (follows the UI language). */
function defaultTableRows(): string[][] {
  return [
    [t('hop.slides.colHeader'), t('hop.brandingLeaks.tableHeaderValue'), t('hop.brandingLeaks.tableHeaderNote')],
    [t('hop.brandingLeaks.tableQuarter1'), '120', t('hop.brandingLeaks.tableStatusDone')],
    [t('hop.brandingLeaks.tableQuarter2'), '155', t('hop.brandingLeaks.tableStatusProgress')],
  ];
}

export function createTableElement(
  rowsData: string[][],
  theme: SlideTheme,
  opts: Partial<TableElement> = {},
): TableElement {
  const safeRows = rowsData.length ? rowsData : defaultTableRows();
  const cols = Math.max(1, ...safeRows.map((r) => r.length));
  const totalW = opts.w ?? 560;
  const colW = Math.round(totalW / cols);
  const rows: SlideTableRow[] = safeRows.map((line, rIdx) => ({
    height: 44,
    cells: Array.from({ length: cols }, (_v, cIdx) => ({
      text: line[cIdx] ?? '',
      fill: rIdx === 0 ? theme.tableHeaderBg : rIdx % 2 === 1 ? theme.surface : theme.tableStripeBg,
      color: rIdx === 0 ? theme.tableHeaderText : theme.bodyColor,
      bold: rIdx === 0,
      align: 'center' as TextAlign,
    })),
  }));
  return {
    kind: 'table',
    id: opts.id ?? createId('tbl'),
    name: opts.name ?? t('hop.brandingLeaks.nameTable'),
    x: opts.x ?? 120,
    y: opts.y ?? 150,
    w: totalW,
    h: opts.h ?? Math.max(110, rows.length * 44),
    rotation: opts.rotation ?? 0,
    opacity: opts.opacity ?? 1,
    zIndex: opts.zIndex ?? 1,
    animation: opts.animation ?? 'none',
    rows,
    colWidths: opts.colWidths ?? Array.from({ length: cols }, () => colW),
    borderColor: opts.borderColor ?? '#CBD5E1',
    headerRow: opts.headerRow ?? true,
    stripedRows: opts.stripedRows ?? true,
  };
}

export function createChartElement(
  chartType: SlideChartType,
  theme: SlideTheme,
  /** the UI language of the default texts (no default: an English UI must never get Korean names, jr-06) */
  lang: 'ko' | 'en',
  opts: Partial<ChartElement> = {},
): ChartElement {
  return {
    kind: 'chart',
    id: opts.id ?? createId('cht'),
    name: opts.name ?? (lang === 'ko' ? '차트' : 'Chart'),
    chartType,
    title: opts.title ?? (lang === 'ko' ? '분기별 성과 추이' : 'Quarterly Performance'),
    categories: opts.categories ?? (lang === 'ko' ? ['1분기', '2분기', '3분기', '4분기'] : ['Q1', 'Q2', 'Q3', 'Q4']),
    series: opts.series ?? [
      { name: lang === 'ko' ? '목표' : 'Target', color: theme.accent1, values: [120, 145, 170, 210] },
      { name: lang === 'ko' ? '실적' : 'Actual', color: theme.accent2, values: [132, 160, 185, 228] },
    ],
    showLegend: opts.showLegend ?? true,
    ...(opts.grouping && opts.grouping !== 'clustered' ? { grouping: opts.grouping } : {}),
    ...(opts.gapWidth !== undefined ? { gapWidth: opts.gapWidth } : {}),
    ...(opts.overlap !== undefined ? { overlap: opts.overlap } : {}),
    x: opts.x ?? 120,
    y: opts.y ?? 130,
    w: opts.w ?? 460,
    h: opts.h ?? 300,
    rotation: opts.rotation ?? 0,
    opacity: opts.opacity ?? 1,
    zIndex: opts.zIndex ?? 1,
    animation: opts.animation ?? 'none',
  };
}

export function createSlideFromLayout(
  layout: SlideLayoutKind,
  theme: SlideTheme,
  lang: 'ko' | 'en',
  widthPt = 960,
  heightPt = 540,
): Slide {
  const elements: SlideElement[] = [];
  const mx = Math.round(widthPt * 0.075);
  const cw = widthPt - mx * 2;
  const ko = lang === 'ko';

  if (layout === 'title') {
    elements.push(
      createShapeElement('rect', theme, { x: 0, y: 0, w: widthPt, h: 12, fill: theme.accent1, stroke: 'none', strokeWidth: 0, zIndex: 1, name: t('hop.brandingLeaks.nameAccentBar') }),
      createTextElement({
        x: mx, y: Math.round(heightPt * 0.30), w: cw, h: 86, zIndex: 2, name: ko ? '제목' : 'Title',
        paragraphs: [{ align: 'center', bullet: 'none', runs: [{ text: ko ? '프레젠테이션 제목을 입력하세요' : 'Presentation Title', fontSize: 40, fontFamily: theme.headingFont, bold: true, color: theme.titleColor }] }],
      }),
      createTextElement({
        x: mx, y: Math.round(heightPt * 0.52), w: cw, h: 54, zIndex: 3, name: ko ? '부제목' : 'Subtitle',
        paragraphs: [{ align: 'center', bullet: 'none', runs: [{ text: ko ? '부제목 · 발표자 · 날짜' : 'Subtitle · Presenter · Date', fontSize: 20, fontFamily: theme.bodyFont, color: theme.mutedColor }] }],
      }),
    );
  } else if (layout === 'section') {
    elements.push(
      createShapeElement('rect', theme, { x: mx, y: Math.round(heightPt * 0.36), w: 90, h: 8, fill: theme.accent1, stroke: 'none', strokeWidth: 0, zIndex: 1 }),
      createTextElement({
        x: mx, y: Math.round(heightPt * 0.41), w: cw, h: 82, zIndex: 2, name: ko ? '섹션 제목' : 'Section Title',
        paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '섹션 구분 제목' : 'Section Header', fontSize: 36, fontFamily: theme.headingFont, bold: true, color: theme.titleColor }] }],
      }),
      createTextElement({
        x: mx, y: Math.round(heightPt * 0.58), w: cw, h: 48, zIndex: 3, name: ko ? '요약' : 'Summary',
        paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '핵심 주제를 한 줄로 요약하세요.' : 'Summarize the key focus area.', fontSize: 18, fontFamily: theme.bodyFont, color: theme.mutedColor }] }],
      }),
    );
  } else if (layout === 'two-column') {
    const colW = Math.round((cw - 28) / 2);
    elements.push(
      createTextElement({
        x: mx, y: 36, w: cw, h: 56, zIndex: 1, name: ko ? '제목' : 'Title',
        paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '비교 및 2단 구성' : 'Two-Column Comparison', fontSize: 28, fontFamily: theme.headingFont, bold: true, color: theme.titleColor }] }],
      }),
      createTextElement({
        x: mx, y: 112, w: colW, h: heightPt - 156, zIndex: 2, fill: theme.surface, stroke: '#CBD5E1', strokeWidth: 1, name: ko ? '왼쪽 열' : 'Left Column',
        paragraphs: [
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '첫 번째 핵심 요점' : 'First key point', fontSize: 18, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '세부 설명 추가' : 'Supporting detail', fontSize: 18, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
        ],
      }),
      createTextElement({
        x: mx + colW + 28, y: 112, w: colW, h: heightPt - 156, zIndex: 3, fill: theme.surface, stroke: '#CBD5E1', strokeWidth: 1, name: ko ? '오른쪽 열' : 'Right Column',
        paragraphs: [
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '두 번째 비교 항목' : 'Second comparison item', fontSize: 18, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '성과 및 기대 효과' : 'Expected outcome', fontSize: 18, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
        ],
      }),
    );
  } else if (layout === 'title-content') {
    elements.push(
      createTextElement({
        x: mx, y: 36, w: cw, h: 56, zIndex: 1, name: ko ? '제목' : 'Title',
        paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '슬라이드 제목' : 'Slide Title', fontSize: 28, fontFamily: theme.headingFont, bold: true, color: theme.titleColor }] }],
      }),
      createShapeElement('rect', theme, { x: mx, y: 96, w: 72, h: 4, fill: theme.accent1, stroke: 'none', strokeWidth: 0, zIndex: 2 }),
      createTextElement({
        x: mx, y: 120, w: cw, h: heightPt - 168, zIndex: 3, name: ko ? '본문' : 'Body',
        paragraphs: [
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '첫 번째 항목을 클릭하여 편집하세요.' : 'Click to edit the first bullet point.', fontSize: 20, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '도형·표·차트·이미지를 자유롭게 배치할 수 있습니다.' : 'Add shapes, tables, charts, or images.', fontSize: 20, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
          { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '완성된 슬라이드는 PPTX로 저장해 다른 프레젠테이션 앱에서도 열 수 있습니다.' : 'Save as standard PPTX to open it in other presentation apps.', fontSize: 20, fontFamily: theme.bodyFont, color: theme.bodyColor }] },
        ],
      }),
    );
  }

  return {
    id: createId('sld'),
    title: ko ? '새 슬라이드' : 'New Slide',
    layout,
    transition: 'fade',
    transitionMs: 350,
    notes: '',
    elements,
  };
}

export function createBlankDeck(lang: 'ko' | 'en', title?: string): PresentationDeck {
  const theme = getSlideTheme('clean');
  const dims = aspectDimensionsPt('16:9');
  return {
    title: title ?? (lang === 'ko' ? '새 프레젠테이션.pptx' : 'Presentation.pptx'),
    aspectRatio: '16:9',
    slideWidthPt: dims.widthPt,
    slideHeightPt: dims.heightPt,
    themeId: theme.id,
    slides: [createSlideFromLayout('title', theme, lang, dims.widthPt, dims.heightPt)],
    activeSlideIndex: 0,
  };
}

export function duplicateSlide(deck: PresentationDeck, idx: number): void {
  const source = deck.slides[idx];
  if (!source) return;
  const copy = JSON.parse(JSON.stringify(source)) as Slide;
  copy.id = createId('sld');
  for (const el of copy.elements) el.id = createId(el.kind);
  deck.slides.splice(idx + 1, 0, copy);
  deck.activeSlideIndex = idx + 1;
}

export function moveSlide(deck: PresentationDeck, fromIdx: number, toIdx: number): void {
  if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= deck.slides.length || toIdx >= deck.slides.length) return;
  const [removed] = deck.slides.splice(fromIdx, 1);
  deck.slides.splice(toIdx, 0, removed);
  deck.activeSlideIndex = toIdx;
}

export function deleteSlide(deck: PresentationDeck, idx: number): void {
  if (deck.slides.length <= 1 || idx < 0 || idx >= deck.slides.length) return;
  deck.slides.splice(idx, 1);
  deck.activeSlideIndex = Math.max(0, Math.min(deck.activeSlideIndex, deck.slides.length - 1));
}

export function setDeckAspect(deck: PresentationDeck, aspect: SlideAspectRatio): void {
  const prevW = deck.slideWidthPt || 960;
  const prevH = deck.slideHeightPt || 540;
  const next = aspectDimensionsPt(aspect);
  const sx = next.widthPt / prevW;
  const sy = next.heightPt / prevH;
  for (const slide of deck.slides) {
    for (const el of slide.elements) {
      el.x = Math.round(el.x * sx);
      el.y = Math.round(el.y * sy);
      el.w = Math.max(16, Math.round(el.w * sx));
      el.h = Math.max(12, Math.round(el.h * sy));
    }
  }
  deck.aspectRatio = aspect;
  deck.slideWidthPt = next.widthPt;
  deck.slideHeightPt = next.heightPt;
}

export function applyThemeToDeck(deck: PresentationDeck, themeId: SlideThemeId): void {
  const prevTheme = getSlideTheme(deck.themeId);
  const nextTheme = getSlideTheme(themeId);
  deck.themeId = nextTheme.id;
  for (const slide of deck.slides) {
    if (!slide.bg || slide.bg.toUpperCase() === prevTheme.bg.toUpperCase()) {
      delete slide.bg;
      delete slide.bgGradient;
    }
    for (const el of slide.elements) {
      if (el.kind === 'text') {
        if (el.fill && el.fill.toUpperCase() === prevTheme.surface.toUpperCase()) el.fill = nextTheme.surface;
        for (const p of el.paragraphs) {
          for (const r of p.runs) {
            if (!r.color || r.color.toUpperCase() === prevTheme.titleColor.toUpperCase()) r.color = nextTheme.titleColor;
            else if (r.color.toUpperCase() === prevTheme.bodyColor.toUpperCase()) r.color = nextTheme.bodyColor;
            else if (r.color.toUpperCase() === prevTheme.mutedColor.toUpperCase()) r.color = nextTheme.mutedColor;
          }
        }
      } else if (el.kind === 'shape' && el.fill.toUpperCase() === prevTheme.accent1.toUpperCase()) {
        el.fill = nextTheme.accent1;
      } else if (el.kind === 'chart') {
        if (el.series[0]) el.series[0].color = nextTheme.accent1;
        if (el.series[1]) el.series[1].color = nextTheme.accent2;
        if (el.series[2]) el.series[2].color = nextTheme.accent3;
      } else if (el.kind === 'table' && el.rows[0]) {
        for (const c of el.rows[0].cells) {
          c.fill = nextTheme.tableHeaderBg;
          c.color = nextTheme.tableHeaderText;
        }
      }
    }
  }
}

export function duplicateElement(slide: Slide, elId: string): SlideElement | null {
  const src = slide.elements.find((el) => el.id === elId);
  if (!src) return null;
  const copy = JSON.parse(JSON.stringify(src)) as SlideElement;
  copy.id = createId(copy.kind);
  copy.x = Math.round(copy.x + 20);
  copy.y = Math.round(copy.y + 20);
  copy.zIndex = nextZIndex(slide);
  slide.elements.push(copy);
  return copy;
}

export function reorderElementZ(slide: Slide, elId: string, action: 'front' | 'back' | 'forward' | 'backward'): void {
  const sorted = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
  const idx = sorted.findIndex((el) => el.id === elId);
  if (idx === -1) return;
  const [item] = sorted.splice(idx, 1);
  if (action === 'front') sorted.push(item);
  else if (action === 'back') sorted.unshift(item);
  else if (action === 'forward') sorted.splice(Math.min(sorted.length, idx + 1), 0, item);
  else sorted.splice(Math.max(0, idx - 1), 0, item);
  sorted.forEach((el, i) => { el.zIndex = i + 1; });
}

export function alignElementToSlide(
  deck: PresentationDeck,
  slide: Slide,
  elId: string,
  align: 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom',
): void {
  const el = slide.elements.find((item) => item.id === elId);
  if (!el) return;
  if (align === 'left') el.x = 32;
  else if (align === 'center') el.x = Math.round((deck.slideWidthPt - el.w) / 2);
  else if (align === 'right') el.x = Math.round(deck.slideWidthPt - el.w - 32);
  else if (align === 'top') el.y = 32;
  else if (align === 'middle') el.y = Math.round((deck.slideHeightPt - el.h) / 2);
  else el.y = Math.round(deck.slideHeightPt - el.h - 32);
}
