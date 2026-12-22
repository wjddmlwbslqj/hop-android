import type { WebviewPrinter } from '../../host/bridges/sheet-print-bridge';
import type { WorkspaceTransferHub } from '../../host/workspace-transfer';
import type { SampleDeckId } from '../model/sample-decks';
import type { SlideElementPatch, SlideSelection } from '../model/slide-edit-ops';
import type { SlideFormatState } from '../model/slide-format-state';
import type { PresentationDeck, SlideElement } from '../model/slide-model';
import type { SlideHostChangeListener } from './slide-host-state';
import type { SlideInsightsController } from './slide-insights-types';
import type { SlideViewModeListener } from './slide-view-modes';

export type { SlideElementPatch, SlideSelection };

export type DiscardConfirm = () => boolean | Promise<boolean>;

/** A rendered slide handed to the document workspace. */
export interface SlideDocumentPayload {
  /** heading text for a document created from the slide (deck name + slide number) */
  title: string;
  /** alt text of the inserted picture: the slide's own title; empty when the slide has none (never the file name) */
  altText?: string;
  dataUrl: string;
  bytes: Uint8Array;
  widthPt: number;
  heightPt: number;
}

export interface PresentationHostOptions {
  studioRoot?: HTMLElement | null;
  getActiveSheetTable?: () => { headers: string[]; rows: string[][] } | null;
  onInsertSlideIntoDocument: (opts: SlideDocumentPayload) => Promise<void> | void;
  onExitToDocuments: () => void;
  onOpenFilePicker: () => void;
  onStatusMessage?: (message: string) => void;
  /** default for `openDeck`: asked when the current deck has unsaved edits; resolve `false` to keep it */
  confirmDiscard?: DiscardConfirm;
  /** transfer hub of the ribbon "From sheet" imports (default: the process-wide hub) */
  hub?: Pick<WorkspaceTransferHub, 'hasQuery' | 'query'>;
  /** the user has been in the sheet workspace (it boots with a sample workbook they never opened); default true */
  isSheetOpen?: () => boolean;
  /** platform print call for "Print / Save as PDF" (desktop webview print, Android print service); default `window.print` */
  print?: WebviewPrinter;
  /** Saves `.pptx` bytes to a mounted remote drive when bound; returns true if handled. */
  onSaveBytes?: (bytes: Uint8Array, fileName: string) => Promise<boolean>;
  /** Notifies the shell when a new/local deck replaces the active one (to clear drive binding). */
  onDeckReset?: () => void;
}

export interface OpenDeckOptions {
  /** shown as the deck title (status bar / file name when saving) */
  name?: string;
  /** overrides `PresentationHostOptions.confirmDiscard` for this call */
  confirmDiscard?: DiscardConfirm;
  /** keep the new deck dirty (it was generated and never saved) */
  markDirty?: boolean;
}

/** Stable ids for `runCommand`; also what a future Tell Me / action bar dispatches. */
export type SlideHostCommandId =
  | 'undo' | 'redo'
  | 'slide.new' | 'slide.duplicate' | 'slide.delete' | 'slide.next' | 'slide.previous'
  | 'element.edit' | 'element.delete' | 'element.duplicate' | 'element.copy' | 'element.paste'
  | 'element.bringToFront' | 'element.sendToBack'
  | 'insert.textBox' | 'insert.table' | 'insert.chart'
  | 'format.bold' | 'format.italic' | 'format.underline' | 'format.strikethrough' | 'format.fontUp' | 'format.fontDown'
  | 'view.sorter' | 'view.grid' | 'view.inspector'
  | 'present.start' | 'present.current'
  | 'export.pptx' | 'export.convertFormat' | 'export.png' | 'export.print'
  | 'view.outline' | 'edit.find' | 'edit.replace'
  | 'view.stats' | 'speech.read' | 'speech.stop' | 'export.markdown' | 'export.handout' | 'export.pngZip'
  | 'view.dark' | 'view.focus'
  | 'format.fontFamily' | 'format.fontSize' | 'format.formatPainter' | 'format.bullet';

export interface PresentationHostController extends SlideInsightsController {
  element: HTMLElement;
  isVisible(): boolean;
  show(): void;
  hide(): void;
  openBlank(): void;
  openSample(id: SampleDeckId): void;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
  /** live deck; REPLACED on undo/redo/open - re-read it, never cache it or its slides/elements */
  getDeck(): PresentationDeck;
  exportPptxBytes(): Promise<Uint8Array>;
  destroy(): void;

  /** active slide + selected element ids (empty when nothing is selected) */
  getSelection(): SlideSelection;
  /** unsaved edits since open / last save (undo back to the saved state is clean again) */
  isDirty(): boolean;
  /** call after the deck was persisted by other means (e.g. a file save flow) */
  markClean(): void;
  /**
   * Replace the deck and show the workspace. When the current deck is dirty the confirm callback decides;
   * resolves `false` (deck untouched) when the user keeps the current deck.
   */
  openDeck(deck: PresentationDeck, opts?: OpenDeckOptions): Promise<boolean>;
  /**
   * run a host command; `false` when the id is unknown or not applicable (e.g. nothing selected). `arg` feeds the
   * commands that take a value: `format.fontFamily` (family name / `theme:heading` / `theme:body`), `format.fontSize`
   * (points), `format.formatPainter` (`'sticky'` | `'cancel'`); without it font commands open their control.
   */
  runCommand(id: SlideHostCommandId, arg?: string | number): boolean;
  /** selection-dependent toggles and enablement of the format surfaces (mobile action bar, Tell Me) */
  getFormatState(): SlideFormatState;
  /** content / selection / slide / deck / dirty changes; returns the unsubscribe function */
  onChange(listener: SlideHostChangeListener): () => void;
  goToSlide(slideId: string): boolean;
  /** append to a slide on top of everything, through history; selects it when the slide is the active one */
  addElement(slideId: string, element: SlideElement): boolean;
  /** merge `patch` into an element in place, through history; `id`/`kind` cannot change */
  replaceElement(slideId: string, elementId: string, patch: SlideElementPatch): boolean;

  /**
   * Side sheet (spreadsheet instance next to the slide): `elementId` edits that table / chart in place, absent inserts
   * a new one on the current slide. Both are ONE undo step on Apply. False when it cannot open (unknown id, wrong
   * kind, or another sheet session with unapplied edits is open).
   */
  openTableEditor(elementId?: string): boolean;
  openChartEditor(elementId?: string): boolean;
  closeSideSheet(): void;
  isSideSheetOpen(): boolean;
  /** "Sheet table" / "Sheet chart" of the Insert tab: the sheet workspace's selection onto the current slide */
  importSheetTable(): boolean;
  importSheetChart(): boolean;
  /**
   * Swap the boot placeholder deck for a blank one when the user never worked with the slides; false when the deck is
   * already the user's. Receivers call it before adding data that arrives while the workspace is hidden.
   */
  ensureUserDeck(): boolean;
  /** a blank slide after the current one becomes current (one undo step); receivers use it when the slide is full */
  insertBlankSlide(): boolean;
  /** outline / script side panel (docks left of the canvas next to the filmstrip; a bottom sheet on a phone) */
  toggleOutline(open?: boolean): void;
  isOutlineOpen(): boolean;
  /** open the find bar over the canvas (focus in the find field); `replace` also shows the replace row */
  openFind(opts?: { replace?: boolean }): void;
  closeFind(): void;
  isFindOpen(): boolean;
  /** dark workspace chrome; slide pages and thumbnails keep the deck theme colours */
  setDarkMode(enabled: boolean): void;
  isDarkMode(): boolean;
  /** hides ribbon, slide list, inspector, outline and status bar; ignored while the workspace is hidden */
  setFocusMode(enabled: boolean): void;
  isFocusMode(): boolean;
  onViewModeChange(listener: SlideViewModeListener): () => void;
}
