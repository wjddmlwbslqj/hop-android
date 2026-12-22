/**
 * Vocabulary of the slide-mode commands: every id Tell Me (or any other command surface) may offer while the slide
 * workspace is active, the host command it runs and the i18n key of its label. Pure constants: safe for node tests
 * and for the command registry (which must not import the slide host).
 *
 * Commands travel on the event bus (`SLIDE_COMMAND_EVENT`); `main.ts` forwards the event to `runSlideCommand`, which
 * resolves the id to `PresentationHostController.runCommand(hostId)`.
 * Adding a command: append one line to `SLIDE_COMMANDS` (+ its label in `hop-i18n/locales/features/slide-command-labels.ts`
 * or the feature catalog that owns it) and make sure the host command exists in `slide-host-commands.ts`.
 */
import type { SlideHostCommandId } from './ui/slide-host-types';

export const SLIDE_COMMAND_EVENT = 'hop-slide-command';

export interface SlideCommandSpec {
  readonly id: `slide:${string}`;
  /** `PresentationHostController.runCommand` id */
  readonly host: SlideHostCommandId;
  /** i18n key of the label */
  readonly labelKey: string;
}

export const SLIDE_COMMANDS = [
  { id: 'slide:find', host: 'edit.find', labelKey: 'hop.slideFind.cmdFind' },
  { id: 'slide:replace', host: 'edit.replace', labelKey: 'hop.slideFind.cmdReplace' },
  { id: 'slide:outline', host: 'view.outline', labelKey: 'hop.slideOutline.cmdToggle' },
  { id: 'slide:undo', host: 'undo', labelKey: 'hop.slideCommandLabels.undo' },
  { id: 'slide:redo', host: 'redo', labelKey: 'hop.slideCommandLabels.redo' },
  { id: 'slide:new', host: 'slide.new', labelKey: 'hop.slideCommandLabels.slideNew' },
  { id: 'slide:duplicate', host: 'slide.duplicate', labelKey: 'hop.slideCommandLabels.slideDuplicate' },
  { id: 'slide:delete', host: 'slide.delete', labelKey: 'hop.slideCommandLabels.slideDelete' },
  { id: 'slide:next', host: 'slide.next', labelKey: 'hop.slideCommandLabels.slideNext' },
  { id: 'slide:previous', host: 'slide.previous', labelKey: 'hop.slideCommandLabels.slidePrevious' },
  { id: 'slide:edit-object', host: 'element.edit', labelKey: 'hop.slideCommandLabels.elementEdit' },
  { id: 'slide:delete-object', host: 'element.delete', labelKey: 'hop.slideCommandLabels.elementDelete' },
  { id: 'slide:duplicate-object', host: 'element.duplicate', labelKey: 'hop.slideCommandLabels.elementDuplicate' },
  { id: 'slide:copy-object', host: 'element.copy', labelKey: 'hop.slideCommandLabels.elementCopy' },
  { id: 'slide:paste-object', host: 'element.paste', labelKey: 'hop.slideCommandLabels.elementPaste' },
  { id: 'slide:bring-to-front', host: 'element.bringToFront', labelKey: 'hop.slideCommandLabels.elementBringToFront' },
  { id: 'slide:send-to-back', host: 'element.sendToBack', labelKey: 'hop.slideCommandLabels.elementSendToBack' },
  { id: 'slide:insert-text-box', host: 'insert.textBox', labelKey: 'hop.slideCommandLabels.insertTextBox' },
  { id: 'slide:insert-table', host: 'insert.table', labelKey: 'hop.slideCommandLabels.insertTable' },
  { id: 'slide:insert-chart', host: 'insert.chart', labelKey: 'hop.slideCommandLabels.insertChart' },
  { id: 'slide:bold', host: 'format.bold', labelKey: 'hop.slideCommandLabels.formatBold' },
  { id: 'slide:italic', host: 'format.italic', labelKey: 'hop.slideCommandLabels.formatItalic' },
  { id: 'slide:underline', host: 'format.underline', labelKey: 'hop.slideCommandLabels.formatUnderline' },
  { id: 'slide:strikethrough', host: 'format.strikethrough', labelKey: 'hop.slideCommandLabels.formatStrikethrough' },
  { id: 'slide:font-up', host: 'format.fontUp', labelKey: 'hop.slideCommandLabels.formatFontUp' },
  { id: 'slide:font-down', host: 'format.fontDown', labelKey: 'hop.slideCommandLabels.formatFontDown' },
  { id: 'slide:font-family', host: 'format.fontFamily', labelKey: 'hop.slidePolish.cmdFontFamily' },
  { id: 'slide:font-size', host: 'format.fontSize', labelKey: 'hop.slidePolish.cmdFontSize' },
  { id: 'slide:format-painter', host: 'format.formatPainter', labelKey: 'hop.slidePolish.cmdFormatPainter' },
  { id: 'slide:bullet', host: 'format.bullet', labelKey: 'hop.slidePolish.cmdBullet' },
  { id: 'slide:sorter', host: 'view.sorter', labelKey: 'hop.slideCommandLabels.viewSorter' },
  { id: 'slide:grid', host: 'view.grid', labelKey: 'hop.slideCommandLabels.viewGrid' },
  { id: 'slide:inspector', host: 'view.inspector', labelKey: 'hop.slideCommandLabels.viewInspector' },
  { id: 'slide:start-show', host: 'present.start', labelKey: 'hop.slideCommandLabels.presentStart' },
  { id: 'slide:start-current', host: 'present.current', labelKey: 'hop.slideCommandLabels.presentCurrent' },
  { id: 'slide:export-pptx', host: 'export.pptx', labelKey: 'hop.slideCommandLabels.exportPptx' },
  { id: 'slide:convert-format', host: 'export.convertFormat', labelKey: 'hop.pptLegacy.cmdConvert' },
  { id: 'slide:export-png', host: 'export.png', labelKey: 'hop.slideCommandLabels.exportPng' },
  { id: 'slide:stats', host: 'view.stats', labelKey: 'hop.slideStats.cmdOpen' },
  { id: 'slide:read-aloud', host: 'speech.read', labelKey: 'hop.slideSpeech.cmdRead' },
  { id: 'slide:stop-read-aloud', host: 'speech.stop', labelKey: 'hop.slideSpeech.cmdStop' },
  { id: 'slide:export-markdown', host: 'export.markdown', labelKey: 'hop.slideExport.cmdMarkdown' },
  { id: 'slide:export-handout', host: 'export.handout', labelKey: 'hop.slideExport.cmdHandout' },
  { id: 'slide:export-png-zip', host: 'export.pngZip', labelKey: 'hop.slideExport.cmdPngZip' },
  { id: 'slide:print', host: 'export.print', labelKey: 'hop.slidePrint.cmdPrint' },
  { id: 'slide:dark-mode', host: 'view.dark', labelKey: 'hop.slideView.cmdDarkMode' },
  { id: 'slide:focus-mode', host: 'view.focus', labelKey: 'hop.slideView.cmdFocusMode' },
] as const satisfies readonly SlideCommandSpec[];

export type SlideCommandId = (typeof SLIDE_COMMANDS)[number]['id'];

export const SLIDE_COMMAND_IDS: readonly SlideCommandId[] = SLIDE_COMMANDS.map((c) => c.id);

const BY_ID: ReadonlyMap<string, SlideCommandSpec> = new Map(SLIDE_COMMANDS.map((c): [string, SlideCommandSpec] => [c.id, c]));

export function isSlideCommandId(id: unknown): id is SlideCommandId {
  return typeof id === 'string' && BY_ID.has(id);
}

export function slideCommandSpec(id: SlideCommandId): SlideCommandSpec {
  return BY_ID.get(id) as SlideCommandSpec;
}

export interface SlideCommandEventDetail {
  id: SlideCommandId;
}

/**
 * Runs a `slide:*` command on the host; false for unknown ids, a missing host, or a command that does not apply right now.
 * `arg` is handed to the commands that take a value (font family / size, format painter mode).
 */
export function runSlideCommand(
  host: { runCommand(id: SlideHostCommandId, arg?: string | number): boolean } | null | undefined,
  id: unknown,
  arg?: string | number,
): boolean {
  if (!host || !isSlideCommandId(id)) return false;
  return arg === undefined ? host.runCommand(slideCommandSpec(id).host) : host.runCommand(slideCommandSpec(id).host, arg);
}
