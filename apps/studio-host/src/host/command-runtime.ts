import type { CanvasView } from '@/upstream/view';
import type { InputHandler } from '@/upstream/editor';
import {
  CommandDispatcher,
  CommandRegistry,
  formatCommands,
  pageCommands,
  toolCommands,
  viewCommands,
} from '@/upstream/commands';
import type { CommandDef, CommandServices, EditorContext, EditorEditMode } from '@/upstream/commands';
import type { DocumentDirtyState, EventBus, WasmBridge } from '@/upstream/core';
import { editCommands } from '@/command/commands/edit';
import { fileCommands } from '@/command/commands/file';
import { insertCommands } from '../command/commands/insert';
import { tableCommands } from '../command/commands/table';
import { assertUniqueCommandIds } from '../command/replace-upstream-commands';
import { toolbarLabelsCommand } from './toolbar-labels';
import { languageCommands } from './language';
import { docCanvasCommands } from './doc-canvas-commands';
import { pagePanelCommands, pagePanelToggleCommand } from './page-panel/page-commands';
import { tellMeCommand } from './wordcraft/tell-me';
import { wordCountCommand } from './wordcraft/word-count';
import { headingsPanelCommand } from './wordcraft/headings-panel';
import { readAloudCommand } from './wordcraft/read-aloud';
import { docToDeckCommand } from './doc-to-deck/doc-to-deck-command';
import { readingModeCommands } from './wordcraft/reading-modes';
import { formatPowerupCommands } from './wordcraft/format-powerups';
import { designThemesCommand } from './deckcraft/deckcraft-themes';
import { gridGuidesCommand } from './deckcraft/grid-guides';
import { selectionPaneCommand } from './deckcraft/selection-pane';
import { slideSorterCommand } from './deckcraft/slide-sorter';
import { slideshowCommand } from './deckcraft/slideshow';
import { viewSpreadsheetCommand } from '../spreadsheet/spreadsheet-commands';
import { sheetWorkspaceCommands } from '../spreadsheet/sheet-send-commands';
import { viewPresentationCommand } from '../presentation/presentation-commands';
import { slideWorkspaceCommands } from '../presentation/slide-tool-commands';
import { slideInsightCommands } from '../presentation/slide-insight-commands';
import { t } from '../hop-i18n';

interface CommandRuntimeDependencies {
  wasm: WasmBridge;
  eventBus: EventBus;
  documentState: DocumentDirtyState;
  getInputHandler: () => InputHandler | null;
  getCanvasView: () => CanvasView | null;
  setStatusMessage: (message: string) => void;
}

export interface CommandRuntime {
  registry: CommandRegistry;
  dispatcher: CommandDispatcher;
  services: CommandServices;
  getEditMode: () => EditorEditMode;
}

/**
 * HOP command contributions replace selected upstream groups while the editor
 * host remains unaware of individual command modules.
 */
export const commandContributions: readonly CommandDef[][] = [
  fileCommands,
  editCommands,
  [
    ...viewCommands,
    toolbarLabelsCommand,
    ...languageCommands,
    pagePanelToggleCommand,
    headingsPanelCommand,
    ...readingModeCommands,
    designThemesCommand,
    slideshowCommand,
    slideSorterCommand,
    selectionPaneCommand,
    gridGuidesCommand,
    viewSpreadsheetCommand,
    viewPresentationCommand,
    ...sheetWorkspaceCommands,
    ...slideWorkspaceCommands,
    ...slideInsightCommands,
  ],
  [...formatCommands, ...formatPowerupCommands],
  [...insertCommands, ...docCanvasCommands],
  tableCommands,
  [...pageCommands, ...pagePanelCommands],
  [...toolCommands, tellMeCommand, wordCountCommand, readAloudCommand, docToDeckCommand],
];

assertUniqueCommandIds(commandContributions);

export function createCommandRuntime(dependencies: CommandRuntimeDependencies): CommandRuntime {
  const { wasm, eventBus, documentState, getInputHandler, getCanvasView, setStatusMessage } = dependencies;
  const registry = new CommandRegistry();
  let editMode: EditorEditMode = 'normal';

  const getContext = (): EditorContext => {
    const inputHandler = getInputHandler();
    const hasDocument = wasm.pageCount > 0;
    const canEditFormField = inputHandler?.canEditCurrentFormField() ?? false;
    const isFormMode = editMode === 'form';
    return {
      hasDocument,
      hasSelection: inputHandler?.hasSelection() ?? false,
      hasCopiedFormat: inputHandler?.hasCopiedFormat() ?? false,
      inTable: inputHandler?.isInTable() ?? false,
      inCellSelectionMode: inputHandler?.isInCellSelectionMode() ?? false,
      hasMultiCellSelection: inputHandler?.hasMultiCellSelection() ?? false,
      hasTableTransposeClipboard: wasm.hasTableTransposeClipboard(),
      inTableObjectSelection: inputHandler?.isInTableObjectSelection() ?? false,
      inPictureObjectSelection: inputHandler?.isInPictureObjectSelection() ?? false,
      inField: inputHandler?.isInField() ?? false,
      isEditable: !isFormMode || canEditFormField,
      editMode,
      isFormMode,
      canEditFormField,
      canUndo: inputHandler?.canUndo() ?? false,
      canRedo: inputHandler?.canRedo() ?? false,
      zoom: getCanvasView()?.getViewportManager().getZoom() ?? 1.0,
      showControlCodes: wasm.getShowControlCodes(),
      showParagraphMarks: wasm.getShowParagraphMarks(),
      isDirty: documentState.isDirty(),
      sourceFormat: hasDocument ? (wasm.getSourceFormat() as 'hwp' | 'hwpx' | 'hml') : undefined,
    };
  };

  const setEditMode = (mode: EditorEditMode): void => {
    editMode = mode;
    getInputHandler()?.setEditMode(mode);
    document.documentElement.dataset.editMode = mode;
    document.querySelectorAll('[data-cmd="view:form-mode"]').forEach((element) => {
      element.classList.toggle('active', mode === 'form');
    });
    setStatusMessage(mode === 'form' ? t('ui.sbMessage.formMode') : t('ui.sbMessage.editMode'));
    eventBus.emit('edit-mode-changed', mode);
    eventBus.emit('command-state-changed');
  };

  const services: CommandServices = {
    eventBus,
    wasm,
    documentState,
    getContext,
    getInputHandler,
    getViewportManager: () => getCanvasView()?.getViewportManager() ?? null,
    gotoPage: (globalPage) => getCanvasView()?.gotoPage(globalPage) ?? false,
    refreshDocumentStatus: () => {
      setStatusMessage(t('ui.sbMessage.filePages', { p1: wasm.fileName, p2: wasm.pageCount }));
    },
    setEditMode,
  };
  const dispatcher = new CommandDispatcher(registry, services, eventBus);
  for (const commands of commandContributions) registry.registerAll(commands);

  return { registry, dispatcher, services, getEditMode: () => editMode };
}
