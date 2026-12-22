import { getLocale, t } from './hop-i18n';
import { createBridge, isTauriRuntime } from '@/core/bridge-factory';
import {
  applyDesktopChromePlatformState,
  installNonEditorContextMenuGuards,
} from '@/core/desktop-chrome';
import { DocumentDirtyState, EventBus, initThemeSync } from '@/upstream/core';
import type { DocumentInfo } from '@/upstream/core';
import {
  createDesktopDocument,
  createDesktopDocxDocument,
  setupDesktopEvents,
} from '@/core/desktop-events';
import { detectDesktopPlatform, hydrateDesktopPlatform } from '@/core/platform';
import { CanvasView, Ruler } from '@/upstream/view';
import {
  CellSelectionRenderer,
  InputHandler,
  TableObjectRenderer,
  TableResizeRenderer,
} from '@/upstream/editor';
import { Toolbar } from '@/ui/toolbar';
import { CommandPalette, ContextMenu, MenuBar, MODAL_DIALOG_CLOSED_EVENT, showConfirm, showToast, initIconToolbarScroller, initStyleToolbarOverflow } from '@/upstream/ui';
import { hasPendingWebFonts, loadWebFonts } from '@/core/font-loader';
import { loadStoredLocalFonts } from '@/core/local-fonts';
import {
  detectDocumentFormatFromName,
  isSupportedDocumentPath,
  SUPPORTED_FILE_ACCEPT,
  type DocumentFormat,
} from './core/document-files';
import { createBlankDocxDocument, hydrateDocxDocumentIntoWasm, isDocxBytes, type DocxDocument } from './core/docx';
import { DEFAULT_DOCX_PAGE_SETUP } from './core/docx/docx-model';
import { isMarkdownOrTextFileName } from './core/formats/markdown';
import { loadDocumentForOpen } from './core/document-open';
import { showConversionNotices } from './ui/conversion-notices';
import { initToolbarLabels } from './host/toolbar-labels';
import { initLanguageMenu } from './host/language';
import { confirmSaveBeforeReplacingDocument } from '@/upstream/commands';
import { createStatusMessageScope } from './core/status-message-scope';
import { confirmWorkspaceDiscard, createWorkspaceFileActions } from './host/workspace-file-actions';
import { enhanceCustomSelects } from '@/ui/custom-select';
import { UpdateNotice, type UpdateNoticeActions } from '@/ui/update-notice';
import { HomeScreen } from '@/ui/home-screen';
import type { DesktopBridgeApi, DesktopLoadPayload } from '@/core/tauri-bridge';
import { matchGlobalShortcut } from '@/command/shortcut-map';
import {
  classifyShortcutTarget,
  decideGlobalShortcut,
  decideWorkspaceFileShortcut,
  isShortcutOverlayOpen,
  matchWorkspaceOnlyShortcut,
} from './command/global-shortcut-policy';
import { getAppMode } from './host/bridges/app-mode';
import { getAppBridges, mountAppBridges } from './host/bridges/mount-bridges';
import { mountToolsRouter } from './host/bridges/tools-menu-sync';
import { installGraphicEditAvailability } from './host/doc-canvas-availability';
import { workspaceTransferHub, type DocxOpenTransfer } from './host/workspace-transfer';
import { createCommandRuntime } from './host/command-runtime';
import { mountPagePanel } from './host/page-panel/page-panel';
import { installAndroidExternalLinkInterceptor } from './core/android-bridge';
import { installAndroidBackHandler } from './host/android-back';
import { mountShellDarkSync } from './host/shell-dark-sync';
import { DocumentTabManager, type DocumentTabEntry } from './core/document-tabs';
import { createRendererSession } from './host/renderer-session';
import { mountClipboardSync } from './host/clipboard-sync';
import { mountObjectInteractionController } from './host/object-interaction-controller';
import { mountAndroidImeSurface, type AndroidImeController } from './host/android-ime-surface';
import { mountAndroidTextActions } from './host/android-text-actions';
import { beginLoadingOverlay, yieldToNextPaint } from './ui/loading-overlay';
import { createToolbarPopup, observeStyleOverflowPortal } from './ui/toolbar-popup';
import { mountDocumentFormatMode, type DocumentFormatModeController } from './host/document-format-mode';
import { createDocumentFromTemplate, type DocumentTemplateId } from './host/wordcraft/document-templates';
import { mountTellMe } from './host/wordcraft/tell-me';
import { createModeProviders } from './host/wordcraft/tell-me-providers';
import { mountWordCount } from './host/wordcraft/word-count';
import { mountHeadingsPanel } from './host/wordcraft/headings-panel';
import { mountReadAloud } from './host/wordcraft/read-aloud';
import { mountDocToDeck, type DocToDeckWasm } from './host/doc-to-deck/doc-to-deck-command';
import { mountReadingModes } from './host/wordcraft/reading-modes';
import { mountMobilePill } from './host/wordcraft/mobile-pill';
import { mountDesignThemes } from './host/deckcraft/deckcraft-themes';
import { mountSlideshow } from './host/deckcraft/slideshow';
import { mountSlideSorter } from './host/deckcraft/slide-sorter';
import { mountSelectionPane } from './host/deckcraft/selection-pane';
import { mountGridGuides } from './host/deckcraft/grid-guides';
import {
  mountSheetHost,
  type SheetHostController,
  type SheetTableTransferPayload,
} from './spreadsheet/ui/sheet-host';
import { OPEN_SPREADSHEET_EVENT } from './spreadsheet/spreadsheet-commands';
import { SHEET_COMMAND_EVENT, type SheetCommandEventDetail } from './spreadsheet/sheet-command-ids';
import { mountSheetBridge } from './host/bridges/sheet-bridge';
import { createDefaultWebviewPrinter } from './host/bridges/sheet-print-bridge';
import { isSpreadsheetFileName } from './spreadsheet/io/spreadsheet-files';
import { mountTableSheetPane, type TableSheetPaneController } from './spreadsheet/ui/table-sheet-pane';
import {
  insertSheetTableIntoDocument,
  type SheetTableSnapshot,
  type TableInputHandlerLike,
} from './spreadsheet/table-insert';
import {
  mountPresentationHost,
  type PresentationHostController,
} from './presentation/ui/slide-host';
import { OPEN_PRESENTATION_EVENT } from './presentation/presentation-commands';
import { SLIDE_COMMAND_EVENT, runSlideCommand } from './presentation/slide-command-ids';
import { isPresentationFileName } from './presentation/io/presentation-files';
import { syncConvertFormatLabels } from './command/commands/format-convert';
import { DriveController } from './drive/drive-controller';
import { createTauriDriveClient } from './drive/drive-client';
import { DRIVE_OPEN_EVENT, DRIVE_SAVE_EVENT } from './drive/drive-commands';
import { registerRemoteDocumentSaveHandler } from './command/commands/file';
import { exportSheetToDelimited } from './spreadsheet/io/csv-codec';
import { encodeCsvText } from './spreadsheet/ui/csv-decode';

const wasm = createBridge();
const sheetPrinter = createDefaultWebviewPrinter(() => wasm);
const eventBus = new EventBus();
const documentState = new DocumentDirtyState(eventBus);
const rendererSession = createRendererSession();
initToolbarLabels();
initLanguageMenu();
documentState.installBeforeUnload(window);
initThemeSync((effective, mode) => {
  eventBus.emit('theme-changed', { mode, effective });
  eventBus.emit('command-state-changed');
});
let desktopPlatform = detectDesktopPlatform();

type DirtyAwareBridge = {
  markDocumentDirty?(): void;
  hasUnsavedChanges?(): boolean;
};

// E2E 테스트용 전역 노출 (개발 모드 전용)
if (import.meta.env.DEV) {
  (window as any).__wasm = wasm;
  (window as any).__eventBus = eventBus;
  (window as any).__documentState = documentState;
}
let canvasView: CanvasView | null = null;
let inputHandler: InputHandler | null = null;
let toolbar: Toolbar | null = null;
let ruler: Ruler | null = null;
let homeScreen: HomeScreen | null = null;
let tabManager: DocumentTabManager | null = null;
let androidIme: AndroidImeController | null = null;
let formatMode: DocumentFormatModeController | null = null;
let sheetHost: SheetHostController | null = null;
let presentationHost: PresentationHostController | null = null;
let tableSheetPane: TableSheetPaneController | null = null;
let driveController: DriveController | null = null;
let activeDocumentGeneration = 0;

// 상태 바 요소
const sbMessage = () => document.getElementById('sb-message')!;
const statusScope = createStatusMessageScope(() => document.getElementById('sb-message'));
const sbPage = () => document.getElementById('sb-page')!;
const sbSection = () => document.getElementById('sb-section')!;
const sbZoomVal = () => document.getElementById('sb-zoom-val')!;
const ZOOM_STEP = 0.1;

const commandRuntime = createCommandRuntime({
  wasm,
  eventBus,
  documentState,
  getInputHandler: () => inputHandler,
  getCanvasView: () => canvasView,
  setStatusMessage: (message) => { sbMessage().textContent = message; },
});
const { dispatcher, registry, services: commandServices } = commandRuntime;

document.addEventListener(MODAL_DIALOG_CLOSED_EVENT, () => {
  if (inputHandler?.isActive()) inputHandler.focus();
});

function createDriveController(): DriveController {
  return new DriveController(createTauriDriveClient(), {
    getAppMode: () => getAppMode(),
    hasOpenDocument: () => wasm.pageCount > 0,
    getDefaultFileName: (mode) => {
      if (mode === 'spreadsheet') return sheetHost?.getWorkbook().title || 'sheet.xlsx';
      if (mode === 'presentation') return presentationHost?.getDeck().title || 'presentation.pptx';
      return (wasm as Partial<DesktopBridgeApi>).getActiveDocumentMeta?.().fileName
        || wasm.fileName
        || t('hop.window.untitled');
    },
    getDefaultFormat: (mode) => {
      if (mode === 'spreadsheet') return 'xlsx';
      if (mode === 'presentation') return 'pptx';
      return resolveActiveFormat();
    },
    openDocumentBytes: async (bytes, fileName) => {
      const desktop = wasm as Partial<DesktopBridgeApi>;
      if (desktop.openDocumentFromBytes) {
        const payload = await desktop.openDocumentFromBytes(bytes, fileName);
        if (!payload) return false;
        await initializeDocument(payload.docInfo, payload.message, payload.sourceBytes);
        return true;
      }
      await loadFile(new File([new Uint8Array(bytes)], fileName));
      return wasm.pageCount > 0;
    },
    openSheetBytes: async (bytes, fileName) => {
      await workspaceFiles.openBytes('spreadsheet', bytes, fileName);
      return true;
    },
    openSlideBytes: async (bytes, fileName) => {
      await workspaceFiles.openBytes('presentation', bytes, fileName);
      return true;
    },
    confirmDiscardSheet: async () => (!sheetHost?.isDirty() ? true : confirmWorkspaceDiscard('spreadsheet')),
    confirmDiscardPresentation: async () => (!presentationHost?.isDirty() ? true : confirmWorkspaceDiscard('presentation')),
    onMountsChanged: () => {
      void homeScreen?.refresh(wasm.pageCount > 0);
    },
    serializer: {
      serializeDocument: async (format) => {
        const desktop = wasm as Partial<DesktopBridgeApi>;
        if (!desktop.serializeCurrentDocument) {
          throw new Error(t('hop.drive.desktopRequired'));
        }
        return desktop.serializeCurrentDocument(format);
      },
      markDocumentSaved: (fileName, format) => {
        const desktop = wasm as Partial<DesktopBridgeApi>;
        const result = desktop.markDocumentSavedExternally?.(fileName, format);
        if (result) eventBus.emit('desktop-document-saved', result);
      },
      serializeSheet: async (format) => {
        if (!sheetHost) throw new Error('Sheet host unavailable');
        if (format === 'csv') {
          const wb = sheetHost.getWorkbook();
          const active = wb.sheets[wb.activeSheetIndex] ?? wb.sheets[0];
          return encodeCsvText(exportSheetToDelimited(active, ','), false);
        }
        return sheetHost.exportXlsxBytes();
      },
      markSheetSaved: () => sheetHost?.markSaved(),
      serializePresentation: async () => {
        if (!presentationHost) throw new Error('Presentation host unavailable');
        return presentationHost.exportPptxBytes();
      },
      markPresentationSaved: () => presentationHost?.markClean(),
      notifyToast: (message) => showToast({ message }),
      setStatus: (message) => statusScope.set(getAppMode(), message),
    },
  });
}

async function initialize(): Promise<void> {
  const msg = sbMessage();
  try {
    const tauriRuntime = isTauriRuntime();
    desktopPlatform = await hydrateDesktopPlatform();
    applyDesktopChromePlatformState(document, desktopPlatform);
    if (desktopPlatform === 'android') installAndroidBackHandler();
    mountShellDarkSync();
    msg.textContent = t('hop.status.loadingEngine');
    await Promise.all([
      loadStoredLocalFonts()
        .catch(() => null)
        .then(() => loadWebFonts([])),
      wasm.initialize(),
    ]);
    msg.textContent = t('hop.status.chooseFile');

    const container = document.getElementById('scroll-container')!;
    canvasView = new CanvasView(container, wasm, eventBus, rendererSession);
    driveController = createDriveController();
    registerRemoteDocumentSaveHandler(async () => {
      if (!driveController?.bindings.get('document')) return false;
      return Boolean(await driveController.trySaveBound('document'));
    });
    homeScreen = new HomeScreen(container, wasm, {
      openFile: () => {
        dispatcher.dispatch('file:open');
      },
      createNewDocument: () => {
        dispatcher.dispatch('file:new-doc');
      },
      createNewDocxDocument: () => {
        dispatcher.dispatch('file:new-docx');
      },
      createFromTemplate: (templateId, format) => {
        void createDocumentFromTemplateFlow(templateId, format);
      },
      openSpreadsheet: (sampleId) => {
        if (!sheetHost) return;
        if (sampleId && sampleId !== 'blank') sheetHost.openSample(sampleId);
        else sheetHost.openBlank();
        syncAppSwitcherUi('spreadsheet');
      },
      openPresentation: (sampleId) => {
        if (!presentationHost) return;
        if (sampleId && sampleId !== 'blank') presentationHost.openSample(sampleId);
        else presentationHost.openBlank();
        syncAppSwitcherUi('presentation');
      },
      listMountedDrives: () => driveController?.listMounts() ?? Promise.resolve([]),
      openDriveExplorer: (mountId) => {
        void driveController?.openExplorer(mountId);
      },
      connectNewDrive: () => {
        void driveController?.openConnectDialog();
      },
      onBeforeDocumentReplace: () => {
        tabManager?.snapshotActiveTab();
      },
      onDocumentLoaded: (payload) => {
        eventBus.emit('desktop-document-loaded', payload);
      },
      setMessage: (message) => {
        sbMessage().textContent = message;
      },
    });

    // 눈금자 초기화
    ruler = new Ruler(
      document.getElementById('h-ruler') as HTMLCanvasElement,
      document.getElementById('v-ruler') as HTMLCanvasElement,
      container,
      eventBus,
      wasm,
      canvasView.getVirtualScroll(),
      canvasView.getViewportManager(),
    );

    inputHandler = new InputHandler(
      container, wasm, eventBus,
      canvasView.getVirtualScroll(),
      canvasView.getViewportManager(),
    );
    inputHandler.setEditMode(commandRuntime.getEditMode());

    toolbar = new Toolbar(document.getElementById('style-bar')!, wasm, eventBus, dispatcher);
    initIconToolbarScroller(document.getElementById('icon-toolbar'));
    initStyleToolbarOverflow(document.getElementById('style-bar'));
    observeStyleOverflowPortal(document);
    toolbar.setEnabled(false);

    // InputHandler에 커맨드 디스패처 및 컨텍스트 메뉴 주입
    inputHandler.setDispatcher(dispatcher);
    inputHandler.setContextMenu(new ContextMenu(dispatcher, registry));
    inputHandler.setCommandPalette(new CommandPalette(registry, dispatcher));
    inputHandler.setCellSelectionRenderer(
      new CellSelectionRenderer(container, canvasView.getVirtualScroll()),
    );
    inputHandler.setTableObjectRenderer(
      new TableObjectRenderer(container, canvasView.getVirtualScroll()),
    );
    inputHandler.setTableResizeRenderer(
      new TableResizeRenderer(container, canvasView.getVirtualScroll()),
    );
    inputHandler.setPictureObjectRenderer(
      new TableObjectRenderer(container, canvasView.getVirtualScroll(), true),
    );
    mountClipboardSync(container, inputHandler as never, dispatcher);
    mountObjectInteractionController(container, inputHandler as never, eventBus);
    androidIme = mountAndroidImeSurface(container, inputHandler as never, eventBus);
    mountAndroidTextActions(container, inputHandler as never, eventBus, dispatcher, {
      typingTarget: androidIme?.surface,
    });

    enhanceCustomSelects(document);
    formatMode = mountDocumentFormatMode({
      wasm: wasm as unknown as Parameters<typeof mountDocumentFormatMode>[0]['wasm'],
      eventBus,
      dispatcher,
      getInputHandler: () => inputHandler as never,
      getCanvasView: () => canvasView,
    });

    new MenuBar(document.getElementById('menu-bar')!, eventBus, dispatcher, registry);
    installNonEditorContextMenuGuards(document);
    mountPagePanel({ wasm, eventBus, dispatcher, services: commandServices });
    mountTellMe({
      registry,
      dispatcher,
      eventBus,
      getContext: commandServices.getContext,
      getAppMode,
      // the hosts are created after this mount: providers read them lazily
      providers: createModeProviders({
        getSheetHost: () => sheetHost,
        getSlideHost: () => presentationHost,
        emit: (event, payload) => eventBus.emit(event, payload),
      }),
    });
    mountWordCount({
      wasm: wasm as unknown as Parameters<typeof mountWordCount>[0]['wasm'],
      eventBus,
      dispatcher,
    });
    mountHeadingsPanel({
      wasm: wasm as unknown as Parameters<typeof mountHeadingsPanel>[0]['wasm'],
      eventBus,
      getInputHandler: () => inputHandler as never,
      getCanvasView: () => canvasView,
    });
    mountReadAloud({
      wasm: wasm as unknown as Parameters<typeof mountReadAloud>[0]['wasm'],
      eventBus,
      getInputHandler: () => inputHandler as never,
      getCanvasView: () => canvasView,
    });
    mountDocToDeck({ eventBus, getWasm: () => wasm as unknown as DocToDeckWasm });
    mountReadingModes({ eventBus });
    mountMobilePill({
      eventBus,
      dispatcher,
      getAndroidIme: () => androidIme,
      getSlideHost: () => presentationHost,
    });

    mountDesignThemes({
      eventBus,
      wasm: wasm as unknown as Parameters<typeof mountDesignThemes>[0]['wasm'],
    });
    mountSlideshow({
      wasm: wasm as unknown as Parameters<typeof mountSlideshow>[0]['wasm'],
      eventBus,
    });
    mountSlideSorter({
      wasm: wasm as unknown as Parameters<typeof mountSlideSorter>[0]['wasm'],
      eventBus,
      dispatcher,
      getCanvasView: () => canvasView as never,
    });
    mountSelectionPane({
      wasm: wasm as unknown as Parameters<typeof mountSelectionPane>[0]['wasm'],
      eventBus,
      getInputHandler: () => inputHandler as never,
      getCanvasView: () => canvasView,
    });
    mountGridGuides({ eventBus });

    sheetHost = mountSheetHost({
      onInsertTableIntoDocument: async (payload) => {
        await insertSheetTableFromWorkspace(payload);
      },
      onExitToDocuments: () => {
        sheetHost?.hide();
        syncAppSwitcherUi('document');
      },
      onOpenFilePicker: () => openWorkspaceFilePicker('spreadsheet'),
      onStatusMessage: (message) => statusScope.set('spreadsheet', message),
      onSaveBytes: (bytes, fileName, format) =>
        driveController?.saveBoundBytes('spreadsheet', bytes, fileName, format) ??
        Promise.resolve(false),
      onWorkbookReset: () => driveController?.clearBinding('spreadsheet'),
      print: sheetPrinter,
    });
    if (import.meta.env.DEV) (window as any).__sheetHost = sheetHost; // E2E only, like __wasm above
    const sheetBridge = mountSheetBridge({ getSheetHost: () => sheetHost });
    presentationHost = mountPresentationHost({
      getActiveSheetTable: () => sheetBridge.getActiveSheetTable(),
      isSheetOpen: () => getAppBridges()?.visits.has('spreadsheet') ?? true,
      print: sheetPrinter,
      confirmDiscard: () => confirmWorkspaceDiscard('presentation'),
      onInsertSlideIntoDocument: async (payload) => {
        await insertSlideImageIntoDocument(payload);
      },
      onExitToDocuments: () => {
        presentationHost?.hide();
        syncAppSwitcherUi('document');
      },
      onOpenFilePicker: () => openWorkspaceFilePicker('presentation'),
      onStatusMessage: (message) => statusScope.set('presentation', message),
      onSaveBytes: (bytes, fileName) =>
        driveController?.saveBoundBytes('presentation', bytes, fileName, 'pptx') ??
        Promise.resolve(false),
      onDeckReset: () => driveController?.clearBinding('presentation'),
    });
    tableSheetPane = mountTableSheetPane({
      eventBus,
      onInsertTable: (snapshot) => insertTableSnapshotIntoActiveDocument(snapshot),
    });
    setupAppSwitcher();
    document.getElementById('hop-drive-quick-btn')?.addEventListener('click', () => {
      void driveController?.openExplorer();
    });
    mountAppBridges({
      getWasm: () => wasm,
      getInputHandler: () => inputHandler,
      getDocumentIdentity: () => tabManager?.getActiveTab()?.id ?? null,
      getSlideHost: () => presentationHost,
      showSlides: () => { presentationHost?.show(); syncAppSwitcherUi('presentation'); },
    });
    mountToolsRouter({ eventBus, getSheetHost: () => sheetHost, getSlideHost: () => presentationHost });
    installGraphicEditAvailability({ eventBus, isEnabled: (id) => dispatcher.isEnabled(id) });

    // 툴바 내 data-cmd 버튼 클릭/터치 → 커맨드 디스패치 (안드로이드 터치 호환)
    document.querySelectorAll('.tb-btn[data-cmd]').forEach(btn => {
      let handledByMouse = false;
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        handledByMouse = true;
        const cmd = (btn as HTMLElement).dataset.cmd;
        if (cmd) dispatcher.dispatch(cmd, { anchorEl: btn as HTMLElement });
        window.setTimeout(() => { handledByMouse = false; }, 250);
      });
      btn.addEventListener('click', (e) => {
        if (handledByMouse) {
          handledByMouse = false;
          return;
        }
        e.preventDefault();
        const cmd = (btn as HTMLElement).dataset.cmd;
        if (cmd) dispatcher.dispatch(cmd, { anchorEl: btn as HTMLElement });
      });
    });

    document.querySelectorAll('.tb-split').forEach((split) => {
      const splitEl = split as HTMLElement;
      const arrow = splitEl.querySelector('.tb-split-arrow') as HTMLButtonElement | null;
      const menu = splitEl.querySelector('.tb-split-menu') as HTMLElement | null;
      const popup = arrow && menu ? createToolbarPopup(splitEl, arrow, menu) : null;
      if (arrow) {
        let handledArrowMouse = false;
        const toggleArrow = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();
          if (popup) {
            popup.toggle();
          } else {
            document.querySelectorAll('.tb-split.open').forEach((s) => {
              if (s !== splitEl) s.classList.remove('open');
            });
            splitEl.classList.toggle('open');
          }
        };
        arrow.addEventListener('mousedown', (e) => {
          handledArrowMouse = true;
          toggleArrow(e);
          window.setTimeout(() => { handledArrowMouse = false; }, 250);
        });
        arrow.addEventListener('click', (e) => {
          if (handledArrowMouse) {
            handledArrowMouse = false;
            return;
          }
          toggleArrow(e);
        });
      }
      splitEl.querySelectorAll('.tb-split-item[data-cmd]').forEach((item) => {
        let handledItemMouse = false;
        const runItem = (e: Event) => {
          e.preventDefault();
          if (popup) {
            popup.close();
          } else {
            splitEl.classList.remove('open');
          }
          const cmd = (item as HTMLElement).dataset.cmd;
          if (cmd) dispatcher.dispatch(cmd, { anchorEl: item as HTMLElement });
        };
        item.addEventListener('mousedown', (e) => {
          handledItemMouse = true;
          runItem(e);
          window.setTimeout(() => { handledItemMouse = false; }, 250);
        });
        item.addEventListener('click', (e) => {
          if (handledItemMouse) {
            handledItemMouse = false;
            return;
          }
          runItem(e);
        });
      });
    });
    document.addEventListener('mousedown', (event) => {
      const target = event.target as HTMLElement | null;
      if (!target?.closest('.tb-split') && !target?.closest('.tb-split-menu')) {
        document.querySelectorAll('.tb-split.open').forEach((s) => s.classList.remove('open'));
      }
      if (!target?.closest('#menu-bar .md-sub')) {
        document.querySelectorAll('#menu-bar .md-sub.open').forEach((s) => s.classList.remove('open'));
      }
    });
    setupTouchMenuSubmenus();

    setupFileInput();
    setupZoomControls();
    setupEventListeners();
    setupGlobalShortcuts();
    setupTabManager();
    setupAndroidHandlers(container);
    const updateNotice = tauriRuntime
      ? new UpdateNotice(updateNoticeActions(wasm))
      : null;
    void setupDesktopEvents({
      bridge: wasm,
      dispatcher,
      eventBus,
      setMessage: (message) => {
        sbMessage().textContent = message;
      },
      onUpdateState: (state) => {
        updateNotice?.setState(state);
      },
    }).catch((error) => {
      console.error('[main] desktop event setup failed:', error);
    }).finally(() => {
      void homeScreen?.refresh(wasm.pageCount > 0);
    });

    // E2E 테스트용 전역 노출 (개발 모드 전용)
    if (import.meta.env.DEV) {
      (window as any).__inputHandler = inputHandler;
      (window as any).__canvasView = canvasView;
      (window as any).__androidIme = androidIme;
      (window as any).__formatMode = formatMode;
    }
  } catch (error) {
    msg.textContent = t('hop.status.engineInitFailed', { error: String(error) });
    console.error('[main] 문서 엔진 초기화 실패:', error);
  }
}

function setupTouchMenuSubmenus(): void {
  const menuBar = document.getElementById('menu-bar');
  if (!menuBar) return;
  menuBar.querySelectorAll('.md-sub').forEach((sub) => {
    sub.addEventListener('click', (event) => {
      const target = event.target as HTMLElement | null;
      if (target?.closest('.md-sub-panel')) return;
      if (sub.classList.contains('disabled')) return;
      event.preventDefault();
      event.stopPropagation();
      const shouldOpen = !sub.classList.contains('open');
      menuBar.querySelectorAll('.md-sub.open').forEach((openSub) => {
        if (openSub !== sub) openSub.classList.remove('open');
      });
      sub.classList.toggle('open', shouldOpen);
    });
  });
}

function safeExportHwpBytes(): Uint8Array {
  try {
    return wasm.exportHwp();
  } catch {
    return new Uint8Array();
  }
}

function setupTabManager(): void {
  const desktopBridge = wasm as Partial<DesktopBridgeApi>;
  tabManager = new DocumentTabManager(eventBus, {
    exportHwpBytes: () => safeExportHwpBytes(),
    restoreTabDocument: async (tab: DocumentTabEntry) => {
      if (!tab.bytes || tab.bytes.byteLength === 0) return;
      const docInfo = await loadDocumentForOpen(wasm, tab.bytes, tab.title);
      if (!docInfo) return;
      desktopBridge.syncActiveTabDocument?.({
        docId: tab.docId,
        sourcePath: tab.sourcePath,
        format: tab.format,
        fileName: tab.title,
        dirty: tab.dirty,
      });
      await initializeDocument(
        docInfo,
        t('ui.sbMessage.filePages', { p1: tab.title, p2: docInfo.pageCount }),
        tab.bytes,
        tab.format,
      );
      if (tab.dirty) {
        documentState.markDirty('tab-restored');
      }
    },
    createBlankTabDocument: async (format?: DocumentFormat) => {
      if (format === 'docx') {
        const hasUnsaved = (wasm as DirtyAwareBridge).hasUnsavedChanges?.() ?? false;
        if (!hasUnsaved || desktopPlatform !== 'android') {
          const payload = await createDesktopDocxDocument(wasm);
          if (payload) {
            await initializeDocument(payload.docInfo, payload.message, undefined, 'docx');
            const activeMeta = desktopBridge.getActiveDocumentMeta?.();
            return {
              title: activeMeta?.fileName || wasm.fileName || t('hop.window.untitledDocx'),
              docId: activeMeta?.docId ?? null,
              format: 'docx',
              bytes: null,
              docInfo: payload.docInfo,
            };
          }
          if (isTauriRuntime() && desktopPlatform !== 'android') {
            return null;
          }
        }
        const title = t('hop.window.untitledDocx');
        const docInfo = createBlankDocxDocument(
          wasm as unknown as Parameters<typeof createBlankDocxDocument>[0],
          title,
        );
        const docId = desktopPlatform === 'android' ? `android-new-${Date.now()}` : null;
        if (desktopPlatform === 'android') {
          desktopBridge.syncActiveTabDocument?.({
            docId,
            sourcePath: null,
            format: 'docx',
            fileName: title,
            dirty: false,
          });
        }
        await initializeDocument(
          docInfo,
          t('ui.sbMessage.filePages', { p1: title, p2: docInfo.pageCount }),
          undefined,
          'docx',
        );
        return { title, docId, format: 'docx', bytes: null, docInfo };
      }

      const hasUnsaved = (wasm as DirtyAwareBridge).hasUnsavedChanges?.() ?? false;
      if (!hasUnsaved || desktopPlatform !== 'android') {
        const payload = await createDesktopDocument(wasm);
        if (payload) {
          await initializeDocument(payload.docInfo, payload.message, undefined, 'hwp');
          const activeMeta = desktopBridge.getActiveDocumentMeta?.();
          return {
            title: activeMeta?.fileName || wasm.fileName || t('hop.window.untitled'),
            docId: activeMeta?.docId ?? null,
            format: 'hwp',
            bytes: null,
            docInfo: payload.docInfo,
          };
        }
        if (isTauriRuntime() && desktopPlatform !== 'android') {
          return null;
        }
      }
      const docInfo = wasm.createNewDocument();
      const title = wasm.fileName || t('hop.window.untitled');
      const docId = desktopPlatform === 'android' ? `android-new-${Date.now()}` : null;
      if (desktopPlatform === 'android') {
        desktopBridge.syncActiveTabDocument?.({
          docId,
          sourcePath: null,
          format: 'hwp',
          fileName: title,
          dirty: false,
        });
      }
      await initializeDocument(
        docInfo,
        t('ui.sbMessage.newDocPages', { p1: docInfo.pageCount }),
        undefined,
        'hwp',
      );
      return { title, docId, format: 'hwp', bytes: null, docInfo };
    },
    openFileInNewTab: async () => {
      dispatcher.dispatch('file:open');
    },
    confirmCloseDirtyTab: () => confirmSaveBeforeReplacingDocument(commandServices),
    onAllTabsClosed: async () => {
      inputHandler?.deactivate();
      toolbar?.setEnabled(false);
      formatMode?.setEnabled(false);
      formatMode?.setFormat('hwp');
      documentState.markClean('tabs-closed');
      desktopBridge.clearActiveTabDocument?.();
      driveController?.clearBinding('document');
      void homeScreen?.refresh(false);
    },
  });

  const studioRoot = document.getElementById('studio-root');
  const iconToolbarEl = document.getElementById('icon-toolbar');
  if (studioRoot) {
    tabManager.mount(studioRoot, iconToolbarEl);
  }

  eventBus.on('before-document-replace', () => {
    tabManager?.snapshotActiveTab();
  });
  eventBus.on('create-new-tab', () => {
    void tabManager?.createNewTab();
  });
  eventBus.on('document-dirty-changed', () => {
    if (!tabManager?.isSwitching()) {
      tabManager?.syncActiveMetadata({ dirty: documentState.isDirty() });
    }
  });
  eventBus.on('desktop-document-saved', (payload) => {
    const saved = payload as {
      docId?: string;
      sourcePath?: string | null;
      format?: DocumentFormat;
    } | undefined;
    const activeMeta = desktopBridge.getActiveDocumentMeta?.();
    const nextFormat = saved?.format ?? activeMeta?.format;
    tabManager?.syncActiveMetadata({
      dirty: false,
      title: activeMeta?.fileName || wasm.fileName,
      ...(nextFormat ? { format: nextFormat } : {}),
      ...(saved?.docId ? { docId: saved.docId } : {}),
      ...(saved?.sourcePath !== undefined ? { sourcePath: saved.sourcePath } : {}),
    });
    if (nextFormat) {
      formatMode?.setFormat(nextFormat);
    }
  });
}

function setupAndroidHandlers(container: HTMLElement): void {
  if (desktopPlatform !== 'android') return;

  installAndroidExternalLinkInterceptor();

  const focusAndroidInput = () => {
    if (!inputHandler?.isActive()) return;
    if (androidIme) {
      androidIme.focus();
      return;
    }
    const active = document.activeElement as HTMLElement | null;
    const target =
      active && (active.tagName === 'TEXTAREA' || active.isContentEditable)
        ? active
        : container.querySelector<HTMLTextAreaElement>('textarea') ??
          document.querySelector<HTMLTextAreaElement>('textarea.ime-input, textarea[data-ime]');
    if (!target) return;
    try {
      target.focus({ preventScroll: true });
    } catch {
      target.focus();
    }
  };

  container.addEventListener(
    'touchend',
    (ev) => {
      if (ev.touches.length > 0) return;
      const target = ev.target as HTMLElement | null;
      if (
        target?.closest(
          '#menu-bar, #icon-toolbar, #style-bar, #hop-word-ribbon, #hop-mobile-pill, #hop-read-aloud-bar, #hop-headings-panel, #hop-tell-me-backdrop, #hop-word-count-backdrop, #hop-drive-explorer-backdrop, #hop-drive-connect-backdrop, #hop-drive-prompt-backdrop, #hop-drive-quick-btn, #status-bar, #hop-doc-tabs, #hop-sheet-workspace, #hop-table-sheet-pane, .hop-ts-pane, #hop-slideshow-overlay, #hop-slide-sorter, #hop-selection-pane, #hop-theme-backdrop, button, input, select',
        )
      ) {
        return;
      }
      window.setTimeout(focusAndroidInput, 25);
    },
    { passive: true },
  );
}

function updateNoticeActions(bridge: unknown): UpdateNoticeActions {
  const desktop = bridge as Partial<
    Pick<DesktopBridgeApi, 'startUpdateInstall' | 'restartToApplyUpdate'>
  >;

  return {
    startUpdateInstall: desktop.startUpdateInstall
      ? () => desktop.startUpdateInstall!()
      : undefined,
    restartToApplyUpdate: desktop.restartToApplyUpdate
      ? () => desktop.restartToApplyUpdate!()
      : undefined,
  };
}

function setupGlobalShortcuts(): void {
  document.addEventListener('keydown', (e) => {
    if (e.defaultPrevented) return;
    const commandId = matchGlobalShortcut(e, Boolean(inputHandler?.isActive())) ?? matchWorkspaceOnlyShortcut(e, getAppMode());
    if (!commandId) return;
    const shortcutInput = {
      commandId,
      appMode: getAppMode(),
      targetKind: classifyShortcutTarget(e.target),
      overlayOpen: isShortcutOverlayOpen((id) => document.getElementById(id)),
    };
    const fileAction = decideWorkspaceFileShortcut(shortcutInput);
    if (fileAction) {
      e.preventDefault();
      void workspaceFiles.run(shortcutInput.appMode as 'spreadsheet' | 'presentation', fileAction);
      return;
    }
    const decision = decideGlobalShortcut(shortcutInput);
    if (decision !== 'run') return;

    const commandDispatcher = dispatcher as { isEnabled?: (id: string) => boolean };
    if (
      typeof commandDispatcher.isEnabled === 'function' &&
      !commandDispatcher.isEnabled(commandId)
    ) {
      return;
    }

    e.preventDefault();
    dispatcher.dispatch(commandId);
  }, false);
}

/** jr-01 / jr-04 / slide-06: workspace file flows (logic in host/workspace-file-actions.ts) */
const workspaceFiles = createWorkspaceFileActions({
  getHost: (mode) => (mode === 'spreadsheet' ? sheetHost : presentationHost) ?? null,
  runCommand: (mode, id) => (mode === 'spreadsheet' ? sheetHost?.runCommand(id) : runSlideCommand(presentationHost, id)),
  openPicker: (mode) => openWorkspaceFilePicker(mode),
  showWorkspace: (mode) => syncAppSwitcherUi(mode),
  setStatus: (message) => { sbMessage().textContent = message; },
});

function openWorkspaceFilePicker(mode: 'spreadsheet' | 'presentation'): void {
  const fileInput = document.getElementById('file-input') as HTMLInputElement | null;
  if (!fileInput) {
    dispatcher.dispatch('file:open');
    return;
  }
  fileInput.dataset.skipUnsavedGuard = 'true';
  fileInput.accept = SUPPORTED_FILE_ACCEPT;
  fileInput.click();
}

function setupFileInput(): void {
  const fileInput = document.getElementById('file-input') as HTMLInputElement;

  fileInput.addEventListener('change', async (e) => {
    const input = e.target as HTMLInputElement;
    const skipUnsavedGuard = input.dataset.skipUnsavedGuard === 'true';
    delete input.dataset.skipUnsavedGuard;
    const file = input.files?.[0];
    if (!file) return;
    if (
      !isSupportedDocumentPath(file.name) &&
      !isMarkdownOrTextFileName(file.name) &&
      !isSpreadsheetFileName(file.name) &&
      !isPresentationFileName(file.name)
    ) {
      alert(t('hop.status.onlyHwpSupported'));
      fileInput.value = '';
      return;
    }
    await loadFile(file, { skipUnsavedGuard });
    fileInput.value = '';
  });

  // 문서 전체에서 브라우저 기본 드롭 동작 방지 (파일 열기/다운로드 방지)
  document.addEventListener('dragover', (e) => e.preventDefault());
  document.addEventListener('drop', (e) => e.preventDefault());

  // 드래그 앤 드롭 지원 (scroll-container 영역)
  const container = document.getElementById('scroll-container')!;
  container.addEventListener('dragover', (e) => {
    e.preventDefault();
    if (isTauriRuntime()) return;
    container.classList.add('drag-over');
  });
  container.addEventListener('dragleave', () => {
    container.classList.remove('drag-over');
  });
  container.addEventListener('drop', async (e) => {
    e.preventDefault();
    container.classList.remove('drag-over');
    if (isTauriRuntime()) return;
    const file = e.dataTransfer?.files[0];
    if (!file) return;
    if (
      !isSupportedDocumentPath(file.name) &&
      !isMarkdownOrTextFileName(file.name) &&
      !isSpreadsheetFileName(file.name) &&
      !isPresentationFileName(file.name)
    ) {
      alert(t('hop.status.onlyHwpSupported'));
      return;
    }
    await loadFile(file);
  });
}

function setupZoomControls(): void {
  if (!canvasView) return;
  const vm = canvasView.getViewportManager();
  const applyIncrementalZoom = (direction: 1 | -1) => {
    vm.setZoom(vm.getZoom() + ZOOM_STEP * direction);
  };

  if (isTauriRuntime() && desktopPlatform === 'windows') {
    document.addEventListener(
      'wheel',
      (e) => {
        if (!e.ctrlKey && !e.metaKey) return;

        // On Windows WebView2, enabling pinch zoom support can also reopen page zoom.
        // Capture and reroute modified wheel gestures to document zoom before the
        // embedded browser consumes them as native page scaling.
        e.preventDefault();
        e.stopPropagation();

        if (wasm.pageCount === 0) return;
        applyIncrementalZoom(e.deltaY < 0 ? 1 : -1);
      },
      { capture: true, passive: false },
    );
  }

  document.getElementById('sb-zoom-in')!.addEventListener('click', () => {
    applyIncrementalZoom(1);
  });
  document.getElementById('sb-zoom-out')!.addEventListener('click', () => {
    applyIncrementalZoom(-1);
  });

  // 현재 쪽 배치를 반영하는 upstream 맞춤 계산을 메뉴와 공유한다.
  document.getElementById('sb-zoom-fit-width')!.addEventListener('click', () => {
    dispatcher.dispatch('view:zoom-fit-width');
  });
  document.getElementById('sb-zoom-fit')!.addEventListener('click', () => {
    dispatcher.dispatch('view:zoom-fit-page');
  });

  // 배율과 쪽 배치는 upstream의 같은 대화상자에서 변경한다.
  sbZoomVal().addEventListener('click', () => dispatcher.dispatch('view:zoom-dialog'));

  document.addEventListener('keydown', (e) => {
    if (!e.ctrlKey && !e.metaKey) return;
    if (e.key === '=' || e.key === '+') {
      e.preventDefault();
      applyIncrementalZoom(1);
    } else if (e.key === '-') {
      e.preventDefault();
      applyIncrementalZoom(-1);
    } else if (e.key === '0') {
      e.preventDefault();
      vm.setZoom(1.0);
    }
  });
}

let totalSections = 1;

function setupEventListeners(): void {
  eventBus.on('document-changed', (reason) => {
    documentState.markDirty(typeof reason === 'string' ? reason : 'document-changed');
  });

  eventBus.on('document-mutated', (reason) => {
    documentState.markDirty(typeof reason === 'string' ? reason : 'document-mutated');
  });

  eventBus.on('document-dirty-changed', (payload) => {
    const dirty = typeof payload === 'object' && payload !== null && 'dirty' in payload
      ? Boolean((payload as { dirty: unknown }).dirty)
      : documentState.isDirty();
    if (!dirty) {
      eventBus.emit('command-state-changed');
      return;
    }
    const bridge = wasm as DirtyAwareBridge;
    const wasDirty = bridge.hasUnsavedChanges?.() ?? false;
    bridge.markDocumentDirty?.();
    if (!wasDirty && bridge.hasUnsavedChanges?.()) {
      sbMessage().textContent = t('hop.status.modified');
    }
    eventBus.emit('command-state-changed');
  });

  eventBus.on('current-page-changed', (page, _total) => {
    const pageIdx = page as number;
    sbPage().textContent = t('ui.sbPage.text', { p1: pageIdx + 1, p2: String(_total) });

    // 구역 정보: 현재 페이지의 sectionIndex로 갱신
    if (wasm.pageCount > 0) {
      try {
        const pageInfo = wasm.getPageInfo(pageIdx);
        sbSection().textContent = t('ui.sbSection.text', { p1: pageInfo.sectionIndex + 1, p2: totalSections });
      } catch { /* 무시 */ }
    }
  });

  eventBus.on('zoom-level-display', (zoom) => {
    sbZoomVal().textContent = `${Math.round((zoom as number) * 100)}%`;
  });

  // 삽입/수정 모드 토글
  eventBus.on('insert-mode-changed', (insertMode) => {
    document.getElementById('sb-mode')!.textContent = (insertMode as boolean) ? t('ui.sbMode.label') : t('ui.sbMode.label.overwrite');
  });

  // 필드 정보 표시
  const sbField = document.getElementById('sb-field');
  eventBus.on('field-info-changed', (info) => {
    if (!sbField) return;
    const fi = info as { fieldId: number; fieldType: string; guideName?: string } | null;
    if (fi) {
      const label = fi.guideName || `#${fi.fieldId}`;
      sbField.textContent = t('hop.status.field', { label });
      sbField.style.display = '';
    } else {
      sbField.textContent = '';
      sbField.style.display = 'none';
    }
  });

  // 개체 선택 시 회전/대칭 버튼 그룹 표시/숨김
  const rotateGroup = document.querySelector('.tb-rotate-group') as HTMLElement | null;
  if (rotateGroup) {
    eventBus.on('picture-object-selection-changed', (selected) => {
      rotateGroup.style.display = (selected as boolean) ? '' : 'none';
    });
  }

  // 머리말/꼬리말 편집 모드 시 도구상자 전환 + 본문 dimming
  const hfGroup = document.querySelector('.tb-headerfooter-group') as HTMLElement | null;
  const hfLabel = hfGroup?.querySelector('.tb-hf-label') as HTMLElement | null;
  const defaultTbGroups = document.querySelectorAll('#icon-toolbar .tb-scroll-track > .tb-group:not(.tb-headerfooter-group):not(.tb-rotate-group), #icon-toolbar .tb-scroll-track > .tb-sep');
  const scrollContainer = document.getElementById('scroll-container');
  const styleBar = document.getElementById('style-bar');

  eventBus.on('headerFooterModeChanged', (mode) => {
    const isActive = (mode as string) !== 'none';
    // 도구상자 전환
    if (hfGroup) {
      hfGroup.style.display = isActive ? '' : 'none';
    }
    if (hfLabel) {
      hfLabel.textContent = (mode as string) === 'header' ? t('hop.hf.header') : (mode as string) === 'footer' ? t('hop.hf.footer') : '';
    }
    defaultTbGroups.forEach((el) => {
      (el as HTMLElement).style.display = isActive ? 'none' : '';
    });
    // 서식 도구 모음은 머리말/꼬리말 편집 시에도 유지 (문단/글자 모양 설정 필요)
    // 본문 dimming
    if (scrollContainer) {
      if (isActive) {
        scrollContainer.classList.add('hf-editing');
      } else {
        scrollContainer.classList.remove('hf-editing');
      }
    }
  });
}

function resolveActiveFormat(explicitFormat?: DocumentFormat): DocumentFormat {
  if (explicitFormat) return explicitFormat;
  const activeMeta = (wasm as Partial<DesktopBridgeApi>).getActiveDocumentMeta?.();
  if (activeMeta?.docId && activeMeta.format) return activeMeta.format;
  const source = wasm.getSourceFormat();
  if (source === 'docx') return 'docx';
  if (source === 'hwpx') return 'hwpx';
  return detectDocumentFormatFromName(activeMeta?.fileName || wasm.fileName || '');
}

async function initializeDocument(
  docInfo: DocumentInfo,
  displayName: string,
  sourceBytes?: Uint8Array | null,
  explicitFormat?: DocumentFormat,
): Promise<void> {
  const activeDocId = (wasm as Partial<DesktopBridgeApi>).getActiveDocumentMeta?.().docId;
  if (!activeDocId?.startsWith('remote-')) {
    driveController?.clearBinding('document');
  }
  sheetHost?.hide();
  tableSheetPane?.close();
  syncAppSwitcherUi('document');
  const generation = ++activeDocumentGeneration;
  const msg = sbMessage();
  const releaseOverlay = beginLoadingOverlay(t('hop.status.loadingFile'));
  try {
    eventBus.emit('document-swapped');
    canvasView?.prepareDocumentLoad();
    const isMobilePlatform = desktopPlatform === 'android' || desktopPlatform === 'ios';
    const docFonts = docInfo.fontsUsed ?? [];
    const needsDocFonts = docFonts.length > 0 && hasPendingWebFonts(docFonts);
    let deferredFontLoad: Promise<void> | null = null;
    if (needsDocFonts && !isMobilePlatform) {
      await loadWebFonts(docFonts, (loaded, total) => {
        msg.textContent = t('hop.status.loadingFonts', { loaded, total });
      });
    } else if (needsDocFonts) {
      deferredFontLoad = loadWebFonts([...docFonts]);
    }
    const inferredFormat: DocumentFormat | undefined =
      explicitFormat ?? (sourceBytes && (await isDocxBytes(sourceBytes)) ? 'docx' : undefined);
    const activeFormat = resolveActiveFormat(inferredFormat);
    formatMode?.setFormat(activeFormat);
    msg.textContent = displayName;
    totalSections = docInfo.sectionCount ?? 1;
    sbSection().textContent = t('ui.sbSection.text', { p1: 1, p2: totalSections });
    void homeScreen?.refresh(true);
    inputHandler?.deactivate();
    const preserveDesktopZoom = isTauriRuntime() && !isMobilePlatform;
    const desktopZoom = preserveDesktopZoom ? canvasView?.getViewportManager().getZoom() : undefined;
    await canvasView?.loadDocument();
    if (desktopZoom !== undefined) canvasView?.getViewportManager().setZoom(desktopZoom);
    toolbar?.setEnabled(true);
    toolbar?.initFontDropdown(docInfo.fontsUsed);
    toolbar?.initStyleDropdown();
    formatMode?.setEnabled(true);
    formatMode?.syncFonts(docInfo.fontsUsed);
    inputHandler?.activateWithCaretPosition();

    documentState.markClean('document-initialized');
    if (tabManager && !tabManager.isSwitching()) {
      const activeMeta = (wasm as Partial<DesktopBridgeApi>).getActiveDocumentMeta?.();
      tabManager.upsertActiveDocument({
        docId: activeMeta?.docId ?? null,
        title: activeMeta?.fileName || wasm.fileName || displayName,
        sourcePath: activeMeta?.sourcePath ?? null,
        format: activeMeta?.format ?? activeFormat,
        dirty: false,
        bytes: sourceBytes ?? null,
        docInfo,
      });
    }
    if (deferredFontLoad) {
      void deferredFontLoad.then(async () => {
        if (generation !== activeDocumentGeneration || !canvasView) return;
        await canvasView.refreshFontResources();
      });
    }
  } catch (error) {
    console.error('[initDoc] 오류:', error);
    if (window.innerWidth < 768) alert(t('hop.status.initError', { error: String(error) }));
  } finally {
    releaseOverlay();
  }
}

async function canReplaceCurrentDocument(skipUnsavedGuard?: boolean): Promise<boolean> {
  return skipUnsavedGuard === true || await confirmSaveBeforeReplacingDocument(commandServices);
}

let documentReplacementPending = false;

async function loadFile(file: File, options: { skipUnsavedGuard?: boolean } = {}): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  const previousMessage = msg.textContent;
  let releaseOverlay: (() => void) | null = null;
  try {
    const workspace = isSpreadsheetFileName(file.name) ? 'spreadsheet'
      : isPresentationFileName(file.name) ? 'presentation' : null;
    if (workspace) {
      await workspaceFiles.openBytes(workspace, new Uint8Array(await file.arrayBuffer()), file.name);
      return;
    }
    if (!await canReplaceCurrentDocument(options.skipUnsavedGuard)) return;

    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.loadingFile');
    releaseOverlay = beginLoadingOverlay(t('hop.status.loadingFile'));
    await yieldToNextPaint();
    const startTime = performance.now();
    const data = new Uint8Array(await file.arrayBuffer());
    const docInfo = await loadDocumentForOpen(wasm, data, file.name, showConversionNotices);
    if (!docInfo) {
      msg.textContent = previousMessage;
      return;
    }
    const fileFormat: DocumentFormat =
      (await isDocxBytes(data)) || isMarkdownOrTextFileName(file.name)
        ? 'docx'
        : detectDocumentFormatFromName(file.name);
    const elapsed = performance.now() - startTime;
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePagesTimed', { p1: file.name, p2: docInfo.pageCount, p3: elapsed.toFixed(1) }),
      data,
      fileFormat,
    );
  } catch (error) {
    const errMsg = t('hop.status.fileLoadFailed', { error: String(error) });
    msg.textContent = errMsg;
    console.error('[main] 파일 로드 실패:', error);
    if (window.innerWidth < 768) alert(errMsg);
  } finally {
    releaseOverlay?.();
    documentReplacementPending = false;
  }
}

async function createDocumentFromTemplateFlow(
  templateId: DocumentTemplateId,
  format: 'docx' | 'hwp',
): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  try {
    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const desktopPayload = format === 'docx'
      ? await createDesktopDocxDocument(wasm)
      : await createDesktopDocument(wasm);
    if (isTauriRuntime() && !desktopPayload) return;
    if (!desktopPayload && !await canReplaceCurrentDocument()) return;

    const lang = getLocale() === 'en' ? 'en' : 'ko';
    const { docInfo, fileName } = createDocumentFromTemplate(
      wasm as unknown as Parameters<typeof createDocumentFromTemplate>[0],
      templateId,
      format,
      lang,
    );
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePages', { p1: fileName, p2: docInfo.pageCount }),
      undefined,
      format,
    );
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 서식 파일 생성 실패:', error);
  } finally {
    documentReplacementPending = false;
  }
}

async function createNewDocument(): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  try {
    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const payload = await createDesktopDocument(wasm);
    if (payload) {
      await initializeDocument(payload.docInfo, payload.message, undefined, 'hwp');
      return;
    }
    if (isTauriRuntime() || !await canReplaceCurrentDocument()) return;

    const docInfo = wasm.createNewDocument();
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.newDocPages', { p1: docInfo.pageCount }),
      undefined,
      'hwp',
    );
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 새 문서 생성 실패:', error);
  } finally {
    documentReplacementPending = false;
  }
}

async function createNewDocxDocument(): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  try {
    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const payload = await createDesktopDocxDocument(wasm);
    if (payload) {
      await initializeDocument(payload.docInfo, payload.message, undefined, 'docx');
      return;
    }
    if (isTauriRuntime() || !await canReplaceCurrentDocument()) return;

    const title = t('hop.window.untitledDocx');
    const docInfo = createBlankDocxDocument(
      wasm as unknown as Parameters<typeof createBlankDocxDocument>[0],
      title,
    );
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePages', { p1: title, p2: docInfo.pageCount }),
      undefined,
      'docx',
    );
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 새 DOCX 문서 생성 실패:', error);
  } finally {
    documentReplacementPending = false;
  }
}

/**
 * Opens a generated Word document (the slide handout, hub kind `doc.open-docx`) as a NEW document through the DOCX
 * hydrate path. Resolves `false` when the user keeps the current document (unsaved-changes guard); throws on failure.
 */
async function openGeneratedDocxDocument(payload: DocxOpenTransfer): Promise<boolean> {
  if (documentReplacementPending) return false;
  documentReplacementPending = true;
  const msg = sbMessage();
  const previousMessage = msg.textContent;
  try {
    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const desktopPayload = await createDesktopDocxDocument(wasm);
    if (isTauriRuntime() && !desktopPayload) return false;
    if (!desktopPayload && !await canReplaceCurrentDocument()) {
      msg.textContent = previousMessage;
      return false;
    }
    const docInfo = hydrateDocxDocumentIntoWasm(
      wasm as unknown as Parameters<typeof hydrateDocxDocumentIntoWasm>[0],
      payload.document,
      payload.fileName,
    );
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePages', { p1: payload.fileName, p2: docInfo.pageCount }),
      undefined,
      'docx',
    );
    return true;
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 생성한 DOCX 문서 열기 실패:', error);
    throw error;
  } finally {
    documentReplacementPending = false;
  }
}
workspaceTransferHub.registerReceiver('doc.open-docx', openGeneratedDocxDocument);

// 커맨드에서 새 문서 생성 호출
eventBus.on('create-new-document', () => { createNewDocument(); });
eventBus.on('create-new-docx-document', () => { void createNewDocxDocument(); });
eventBus.on('open-document-bytes', (payload) => {
  const item = payload as { bytes?: Uint8Array; fileName?: string } | undefined;
  if (!item?.bytes || !item.fileName) return;
  const file = new File([new Uint8Array(item.bytes)], item.fileName);
  void loadFile(file);
});
eventBus.on('desktop-document-loaded', (payload) => {
  const p = payload as DesktopLoadPayload;
  initializeDocument(p.docInfo, p.message, p.sourceBytes);
});

const syncConvertFormatLabelsNow = () => syncConvertFormatLabels(document, wasm.fileName || '');
for (const event of ['desktop-document-loaded', 'desktop-document-saved']) {
  eventBus.on(event, () => window.setTimeout(syncConvertFormatLabelsNow, 0));
}
document.querySelector('[data-menu="file"]')?.addEventListener('pointerenter', syncConvertFormatLabelsNow);
document.querySelector('[data-menu="file"]')?.addEventListener('pointerdown', syncConvertFormatLabelsNow, true);
eventBus.on('desktop-document-saved', () => {
  documentState.markClean('save');
  sbMessage().textContent = t('hop.status.saved');
});
eventBus.on('desktop-status', (message) => {
  sbMessage().textContent = String(message);
});

// 수식 더블클릭 → 수식 편집 대화상자
eventBus.on('equation-edit-request', () => {
  dispatcher.dispatch('insert:equation-edit');
});

function syncAppSwitcherUi(mode: 'document' | 'spreadsheet' | 'presentation'): void {
  if (mode === 'spreadsheet') presentationHost?.hide();
  else if (mode === 'presentation') sheetHost?.hide();
  else {
    sheetHost?.hide();
    presentationHost?.hide();
  }
  const studioRoot = document.getElementById('studio-root');
  if (studioRoot) {
    studioRoot.dataset.appMode = mode;
  }
  statusScope.switchTo(mode);
  document.querySelectorAll<HTMLButtonElement>('#hop-app-switcher .hop-app-switch-btn').forEach((btn) => {
    const active = btn.dataset.appTarget === mode;
    btn.classList.toggle('is-active', active);
    btn.setAttribute('aria-pressed', active ? 'true' : 'false');
  });
}

function setupAppSwitcher(): void {
  const switcher = document.getElementById('hop-app-switcher');
  if (!switcher) return;
  switcher.addEventListener('click', (event) => {
    const btn = (event.target as HTMLElement | null)?.closest<HTMLButtonElement>('.hop-app-switch-btn');
    const target = btn?.dataset.appTarget;
    if (target === 'spreadsheet') {
      sheetHost?.show();
      syncAppSwitcherUi('spreadsheet');
    } else if (target === 'presentation') {
      presentationHost?.show();
      syncAppSwitcherUi('presentation');
    } else if (target === 'document') {
      syncAppSwitcherUi('document');
    }
  });
  const activeMode = sheetHost?.isVisible()
    ? 'spreadsheet'
    : presentationHost?.isVisible()
      ? 'presentation'
      : 'document';
  syncAppSwitcherUi(activeMode);
}

async function insertSlideImageIntoDocument(payload: {
  title: string;
  /** slide title for the picture's alt text; never the deck file name (doc-09) */
  altText?: string;
  dataUrl: string;
  bytes: Uint8Array;
  widthPt: number;
  heightPt: number;
}): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  try {
    const wHu = 42000;
    const hHu = Math.max(10000, Math.round((wHu * payload.heightPt) / Math.max(1, payload.widthPt)));
    const natW = Math.max(100, Math.round(payload.widthPt * 2));
    const natH = Math.max(100, Math.round(payload.heightPt * 2));

    if (wasm.pageCount > 0) {
      presentationHost?.hide();
      syncAppSwitcherUi('document');
      // Real caret, one-step undo, dirty via the editor's own document-changed (see doc-image-insert.ts).
      const inserted = getAppBridges()?.docGraphics.insertPng({
        png: payload.bytes, widthPx: natW, heightPx: natH, maxWidthMm: 148, altText: payload.altText ?? '',
      });
      if (!inserted?.ok) {
        msg.textContent = t('hop.status.createDocumentFailed', { error: inserted?.reason ?? 'bridges-unavailable' });
        return;
      }
      inputHandler?.activateWithCaretPosition();
      showToast({ message: t('hop.slides.insertedToDoc') });
      return;
    }

    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const desktopPayload = await createDesktopDocxDocument(wasm);
    if (isTauriRuntime() && !desktopPayload) return;
    if (!desktopPayload && !await canReplaceCurrentDocument()) return;

    const cleanStem = (payload.title || 'slide').replace(/[\\/:*?"<>|]+/g, '_');
    const fileName = cleanStem.toLowerCase().endsWith('.docx') ? cleanStem : `${cleanStem}.docx`;
    const docModel: DocxDocument = {
      pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP },
      blocks: [
        {
          kind: 'paragraph',
          style: { alignment: 'left', lineSpacingPercent: 120, spacingAfterHu: 300 },
          runs: [{ text: payload.title, style: { fontFamily: '맑은 고딕', fontSizeHu: 1300, bold: true } }],
        },
        {
          kind: 'paragraph',
          style: { alignment: 'center', lineSpacingPercent: 115 },
          runs: [{
            text: '',
            style: {},
            image: { bytes: payload.bytes, ext: 'png', widthHu: wHu, heightHu: hHu, natWidthPx: natW, natHeightPx: natH, alt: payload.altText ?? '' },
          }],
        },
      ],
    };
    const docInfo = hydrateDocxDocumentIntoWasm(
      wasm as unknown as Parameters<typeof hydrateDocxDocumentIntoWasm>[0],
      docModel,
      fileName,
    );
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePages', { p1: fileName, p2: docInfo.pageCount }),
      undefined,
      'docx',
    );
    showToast({ message: t('hop.slides.insertedToDoc') });
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 슬라이드 문서 삽입 실패:', error);
  } finally {
    documentReplacementPending = false;
  }
}

/** Resolves `true` once the table is in the document, `false` when nothing was inserted (the side pane then stays open). */
async function insertTableSnapshotIntoActiveDocument(snapshot: SheetTableSnapshot): Promise<boolean> {
  if (wasm.pageCount <= 0) {
    showToast({ message: t('hop.tableSheet.noDocOpen') });
    return false;
  }
  const result = insertSheetTableIntoDocument(wasm, inputHandler as unknown as TableInputHandlerLike, snapshot);
  if (!result.ok) {
    showToast({ message: t('hop.tableSheet.noDocOpen') });
    return false;
  }
  (wasm as DirtyAwareBridge).markDocumentDirty?.();
  documentState.markDirty('table-sheet');
  eventBus.emit('document-changed');
  eventBus.emit('command-state-changed');
  await canvasView?.loadDocument();
  inputHandler?.activateWithCaretPosition();
  showToast({
    message: t('hop.tableSheet.insertedToast', {
      rows: String(snapshot.rows),
      cols: String(snapshot.cols),
    }),
  });
  return true;
}

async function insertSheetTableFromWorkspace(payload: SheetTableTransferPayload): Promise<void> {
  if (documentReplacementPending) return;
  documentReplacementPending = true;
  const msg = sbMessage();
  try {
    if (wasm.pageCount > 0) {
      sheetHost?.hide();
      syncAppSwitcherUi('document');
      await insertTableSnapshotIntoActiveDocument(payload.snapshot);
      return;
    }

    tabManager?.snapshotActiveTab();
    msg.textContent = t('hop.status.creatingDocument');
    const desktopPayload = await createDesktopDocxDocument(wasm);
    if (isTauriRuntime() && !desktopPayload) return;
    if (!desktopPayload && !await canReplaceCurrentDocument()) return;

    const rawTitle = (payload.title || t('hop.sheet.title')).trim() || t('hop.sheet.title');
    const sanitizedStem = rawTitle.replace(/[\\/:*?"<>|]+/g, '_');
    const fileName = sanitizedStem.toLowerCase().endsWith('.docx') ? sanitizedStem : `${sanitizedStem}.docx`;
    const headers = payload.headers.length > 0 ? payload.headers : [''];
    const dataRows = payload.rows.length > 0 ? payload.rows : [headers.map(() => '')];
    const tableRows = [headers, ...dataRows];

    const docModel: DocxDocument = {
      pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP },
      blocks: [
        {
          kind: 'paragraph',
          style: { alignment: 'left', lineSpacingPercent: 120, spacingAfterHu: 450 },
          runs: [
            {
              text: rawTitle,
              style: { fontFamily: '맑은 고딕', fontSizeHu: 1500, bold: true, textColor: '#1B365D' },
            },
          ],
        },
        {
          kind: 'table',
          rows: tableRows.map((cells, rIdx) => ({
            cells: cells.map((cellText) => ({
              colSpan: 1,
              rowSpan: 1,
              mergedSkip: false,
              paragraphs: [
                {
                  kind: 'paragraph',
                  style: { alignment: 'left', lineSpacingPercent: 115, spacingAfterHu: 80 },
                  runs: [
                    {
                      text: cellText,
                      style: { fontFamily: '맑은 고딕', fontSizeHu: 1000, bold: rIdx === 0 },
                    },
                  ],
                },
              ],
            })),
          })),
        },
      ],
    };

    const docInfo = hydrateDocxDocumentIntoWasm(
      wasm as unknown as Parameters<typeof hydrateDocxDocumentIntoWasm>[0],
      docModel,
      fileName,
    );
    await initializeDocument(
      docInfo,
      t('ui.sbMessage.filePages', { p1: fileName, p2: docInfo.pageCount }),
      undefined,
      'docx',
    );
    showToast({ message: t('hop.sheet.insertedToDoc') });
  } catch (error) {
    msg.textContent = t('hop.status.createDocumentFailed', { error: String(error) });
    console.error('[main] 시트 표 문서 삽입 실패:', error);
  } finally {
    documentReplacementPending = false;
  }
}

eventBus.on(OPEN_SPREADSHEET_EVENT, (payload) => {
  if (!sheetHost) return;
  const detail = payload as { mode?: 'toggle' | 'blank' } | undefined;
  if (detail?.mode === 'blank') {
    sheetHost.openBlank();
    syncAppSwitcherUi('spreadsheet');
    return;
  }
  if (sheetHost.isVisible()) {
    sheetHost.hide();
    syncAppSwitcherUi('document');
  } else {
    sheetHost.show();
    syncAppSwitcherUi('spreadsheet');
  }
});

eventBus.on(SHEET_COMMAND_EVENT, (payload) => {
  const detail = payload as Partial<SheetCommandEventDetail> | undefined;
  if (detail?.id) sheetHost?.runCommand(detail.id);
});

window.addEventListener('hop-open-spreadsheet-bytes', (event) => {
  const detail = (event as CustomEvent<{ bytes?: Uint8Array; fileName?: string }>).detail;
  if (!detail?.bytes || !detail.fileName || !sheetHost) return;
  void workspaceFiles.openBytes('spreadsheet', detail.bytes, detail.fileName);
});

eventBus.on(SLIDE_COMMAND_EVENT, (payload) => {
  runSlideCommand(presentationHost, (payload as { id?: unknown } | undefined)?.id);
});

eventBus.on(OPEN_PRESENTATION_EVENT, (payload) => {
  if (!presentationHost) return;
  const detail = payload as { mode?: 'toggle' | 'blank' } | undefined;
  if (detail?.mode === 'blank') {
    presentationHost.openBlank();
    syncAppSwitcherUi('presentation');
    return;
  }
  if (presentationHost.isVisible()) {
    presentationHost.hide();
    syncAppSwitcherUi('document');
  } else {
    presentationHost.show();
    syncAppSwitcherUi('presentation');
  }
});

window.addEventListener('hop-open-presentation-bytes', (event) => {
  const detail = (event as CustomEvent<{ bytes?: Uint8Array; fileName?: string }>).detail;
  if (!detail?.bytes || !detail.fileName || !presentationHost) return;
  void workspaceFiles.openBytes('presentation', detail.bytes, detail.fileName);
});

eventBus.on(DRIVE_OPEN_EVENT, () => {
  void driveController?.openExplorer();
});
eventBus.on(DRIVE_SAVE_EVENT, () => {
  void driveController?.openSaveToDrive();
});

initialize();
