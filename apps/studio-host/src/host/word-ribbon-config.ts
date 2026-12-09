import { HOP_APP_ACCENT } from '../core/hop-brand-colors';
import { t } from '../hop-i18n';

export type WordRibbonTabId = 'home' | 'insert' | 'layout' | 'review' | 'view';

export interface WordQuickStylePreset {
  id: 'normal' | 'h1' | 'h2' | 'h3';
  labelKey: 'hop.wordRibbon.styleNormal' | 'hop.wordRibbon.styleH1' | 'hop.wordRibbon.styleH2' | 'hop.wordRibbon.styleH3';
  fontFamily: string;
  fontSizeHu: number;
  bold: boolean;
  textColor: string;
}

export interface WordMarginPreset {
  id: 'normal' | 'narrow' | 'wide';
  labelKey: 'hop.wordRibbon.marginNormal' | 'hop.wordRibbon.marginNarrow' | 'hop.wordRibbon.marginWide';
  topBottomHu: number;
  leftRightHu: number;
}

export interface WordRibbonCommandDef {
  cmd: string;
  labelKey: Parameters<typeof t>[0];
  iconText?: string;
  badgeText?: string;
  className?: string;
  activeWhen?: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'left' | 'center' | 'right' | 'justify';
}

export const WORD_DEFAULT_FONTS = [
  '맑은 고딕',
  'Calibri',
  'Arial',
  'Times New Roman',
  '나눔고딕',
  '바탕',
  '돋움',
] as const;

export const WORD_FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72] as const;

export const WORD_LINE_SPACINGS = [
  { value: '100', label: '1.0' },
  { value: '115', label: '1.15' },
  { value: '150', label: '1.5' },
  { value: '200', label: '2.0' },
] as const;

export const WORD_QUICK_STYLES: readonly WordQuickStylePreset[] = [
  { id: 'normal', labelKey: 'hop.wordRibbon.styleNormal', fontFamily: '맑은 고딕', fontSizeHu: 1100, bold: false, textColor: '#111827' },
  { id: 'h1', labelKey: 'hop.wordRibbon.styleH1', fontFamily: '맑은 고딕', fontSizeHu: 2000, bold: true, textColor: '#1B365D' },
  { id: 'h2', labelKey: 'hop.wordRibbon.styleH2', fontFamily: '맑은 고딕', fontSizeHu: 1600, bold: true, textColor: HOP_APP_ACCENT.document },
  { id: 'h3', labelKey: 'hop.wordRibbon.styleH3', fontFamily: '맑은 고딕', fontSizeHu: 1300, bold: true, textColor: '#1F4E79' },
];

export const WORD_MARGIN_PRESETS: readonly WordMarginPreset[] = [
  { id: 'normal', labelKey: 'hop.wordRibbon.marginNormal', topBottomHu: 7200, leftRightHu: 7200 },
  { id: 'narrow', labelKey: 'hop.wordRibbon.marginNarrow', topBottomHu: 3600, leftRightHu: 3600 },
  { id: 'wide', labelKey: 'hop.wordRibbon.marginWide', topBottomHu: 7200, leftRightHu: 10800 },
];

export const WORD_TAB_DEFS: readonly { id: WordRibbonTabId; labelKey: Parameters<typeof t>[0] }[] = [
  { id: 'home', labelKey: 'hop.wordRibbon.tabHome' },
  { id: 'insert', labelKey: 'hop.wordRibbon.tabInsert' },
  { id: 'layout', labelKey: 'hop.wordRibbon.tabLayout' },
  { id: 'review', labelKey: 'hop.wordRibbon.tabReview' },
  { id: 'view', labelKey: 'hop.wordRibbon.tabView' },
];

export const WORD_CLIPBOARD_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'edit:undo', labelKey: 'command.edit.undo.label', iconText: '↶' },
  { cmd: 'edit:redo', labelKey: 'command.edit.redo.label', iconText: '↷' },
  { cmd: 'edit:cut', labelKey: 'command.edit.cut.label', iconText: '✂' },
  { cmd: 'edit:copy', labelKey: 'command.edit.copy.label', iconText: '⧉' },
  { cmd: 'edit:paste', labelKey: 'command.edit.paste.label', iconText: '📋' },
  { cmd: 'edit:format-copy', labelKey: 'command.edit.formatCopy.label', iconText: '🖌' },
];

export const WORD_CHAR_STYLE_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'format:grow-font', labelKey: 'hop.format.growFont', iconText: 'A↑' },
  { cmd: 'format:shrink-font', labelKey: 'hop.format.shrinkFont', iconText: 'A↓' },
  { cmd: 'format:bold', labelKey: 'command.format.bold.label', iconText: 'B', className: 'is-bold', activeWhen: 'bold' },
  { cmd: 'format:italic', labelKey: 'command.format.italic.label', iconText: 'I', className: 'is-italic', activeWhen: 'italic' },
  { cmd: 'format:underline', labelKey: 'command.format.underline.label', iconText: 'U', className: 'is-underline', activeWhen: 'underline' },
  { cmd: 'format:strikethrough', labelKey: 'command.format.strikethrough.registryLabel', iconText: 'S', className: 'is-strike', activeWhen: 'strikethrough' },
  { cmd: 'format:subscript', labelKey: 'hop.format.subscript', iconText: 'X₂' },
  { cmd: 'format:superscript', labelKey: 'hop.format.superscript', iconText: 'X²' },
  { cmd: 'format:change-case', labelKey: 'hop.format.changeCase', iconText: 'Aa' },
  { cmd: 'format:clear-formatting', labelKey: 'hop.format.clearFormatting', iconText: '⌫' },
];

export const WORD_ALIGN_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'format:align-left', labelKey: 'command.format.alignLeft.label', iconText: '⫷', activeWhen: 'left' },
  { cmd: 'format:align-center', labelKey: 'command.format.alignCenter.label', iconText: '☰', activeWhen: 'center' },
  { cmd: 'format:align-right', labelKey: 'command.format.alignRight.label', iconText: '⫸', activeWhen: 'right' },
  { cmd: 'format:align-justify', labelKey: 'command.format.alignJustify.label', iconText: '≣', activeWhen: 'justify' },
];

export const WORD_PARA_LIST_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'format:toggle-bullet', labelKey: 'command.format.toggleBullet.registryLabel', iconText: '•≡' },
  { cmd: 'format:toggle-numbering', labelKey: 'command.format.toggleNumbering.tooltip', iconText: '1.' },
  { cmd: 'format:level-decrease', labelKey: 'command.format.levelDecrease.label', iconText: '⇤' },
  { cmd: 'format:level-increase', labelKey: 'command.format.levelIncrease.label', iconText: '⇥' },
];

export const WORD_EDITING_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'edit:find', labelKey: 'command.edit.find.label', iconText: '🔍' },
  { cmd: 'edit:find-replace', labelKey: 'command.edit.findReplace.label', iconText: '⇄' },
];

export const WORD_INSERT_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'page:add-after', labelKey: 'hop.wordRibbon.addPage', iconText: '📄+' },
  { cmd: 'table:create', labelKey: 'command.table.create.toolbarLabel', iconText: '⊞' },
  { cmd: 'insert:image', labelKey: 'command.insert.image.toolbarLabel', iconText: '🖼' },
  { cmd: 'insert:shape', labelKey: 'command.insert.shape.toolbarLabel', iconText: '◇' },
  { cmd: 'insert:textbox', labelKey: 'command.insert.textbox.label', iconText: 'T' },
  { cmd: 'insert:diagram', labelKey: 'hop.docCanvas.cmd.diagram', iconText: '◫' },
  { cmd: 'insert:chart', labelKey: 'hop.docCanvas.cmd.chart', iconText: '📊' },
  { cmd: 'insert:graphic-edit', labelKey: 'hop.docCanvas.cmd.edit', iconText: '✎' },
  { cmd: 'page:header-create', labelKey: 'command.page.headerCreate.toolbarLabel', iconText: '⊤' },
  { cmd: 'page:footer-create', labelKey: 'command.page.footerCreate.toolbarLabel', iconText: '⊥' },
  { cmd: 'insert:footnote', labelKey: 'command.insert.footnote.label', iconText: '¹' },
  { cmd: 'insert:symbols', labelKey: 'command.insert.symbols.toolbarLabel', iconText: 'Ω' },
];

export const WORD_ARRANGE_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'insert:arrange-front', labelKey: 'command.insert.arrangeFront.registryLabel', iconText: '⤒' },
  { cmd: 'insert:arrange-forward', labelKey: 'command.insert.arrangeForward.registryLabel', iconText: '↑' },
  { cmd: 'insert:arrange-backward', labelKey: 'command.insert.arrangeBackward.registryLabel', iconText: '↓' },
  { cmd: 'insert:arrange-back', labelKey: 'command.insert.arrangeBack.registryLabel', iconText: '⤓' },
];

export const WORD_REVIEW_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'tools:word-count', labelKey: 'hop.wordCount.title', iconText: '123' },
  { cmd: 'tools:read-aloud', labelKey: 'hop.readAloud.title', iconText: '🔊' },
  { cmd: 'edit:find', labelKey: 'command.edit.find.label', iconText: '🔍' },
  { cmd: 'edit:find-replace', labelKey: 'command.edit.findReplace.label', iconText: '⇄' },
  { cmd: 'file:export-markdown', labelKey: 'hop.menu.exportMarkdown', iconText: 'MD' },
  { cmd: 'tools:doc-to-deck', labelKey: 'hop.docToDeck.shortLabel', iconText: '📽' },
];

export const WORD_VIEW_COMMANDS: readonly WordRibbonCommandDef[] = [
  { cmd: 'view:page-panel', labelKey: 'hop.wordRibbon.pagePanel', iconText: '◫' },
  { cmd: 'view:headings-panel', labelKey: 'hop.headings.title', iconText: '📑' },
  { cmd: 'view:selection-pane', labelKey: 'hop.deck.selectionPane', iconText: '◧' },
  { cmd: 'view:slide-sorter', labelKey: 'hop.deck.slideSorter', iconText: '▦' },
  { cmd: 'view:slideshow', labelKey: 'hop.deck.slideshow', iconText: '▶' },
  { cmd: 'design:themes', labelKey: 'hop.deck.themesTitle', iconText: '🎨' },
  { cmd: 'view:grid-guides', labelKey: 'hop.deck.gridGuides', iconText: '#' },
  { cmd: 'view:para-mark', labelKey: 'command.view.paraMark.label', iconText: '¶' },
  { cmd: 'view:ctrl-mark', labelKey: 'command.view.ctrlMark.label', iconText: '[ ]' },
  { cmd: 'view:dark-pages', labelKey: 'hop.view.darkPages', iconText: '🌙' },
  { cmd: 'view:focus-mode', labelKey: 'hop.view.focusMode', iconText: '⛶' },
  { cmd: 'view:zoom-fit-width', labelKey: 'command.view.zoomFitWidth.label', iconText: '↔' },
  { cmd: 'view:zoom-fit-page', labelKey: 'command.view.zoomFitPage.label', iconText: '⊡' },
  { cmd: 'view:zoom-in', labelKey: 'command.view.zoomIn.label', iconText: '+' },
  { cmd: 'view:zoom-out', labelKey: 'command.view.zoomOut.label', iconText: '−' },
  { cmd: 'file:export-pdf', labelKey: 'hop.menu.exportPdf', iconText: 'PDF' },
  { cmd: 'file:export-images', labelKey: 'hop.menu.exportImages', iconText: 'PNG' },
  { cmd: 'file:print', labelKey: 'command.file.print.label', iconText: '⎙' },
  { cmd: 'view:spreadsheet', labelKey: 'hop.appSwitcher.sheet', iconText: '📊' },
  { cmd: 'view:presentation', labelKey: 'hop.appSwitcher.slides', iconText: '📽' },
];
