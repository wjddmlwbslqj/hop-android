/**
 * createSideSheetController: one open side sheet session (table or chart) in one container.
 *
 *   const sheet = createSideSheetController({
 *     container, idPrefix: 'hop-sl-ts', mode: 'chart', initialData: spec,
 *     onApply: (result) => { if (result.kind === 'chart') apply(result.spec); },
 *   });
 *   ...
 *   sheet.close();          // removes the pane and every listener it installed
 */
import { t } from '../../hop-i18n';
import type { BodyContext, SessionBody } from './body';
import { resolveFeatures } from './body';
import { ChartBody, isChartSpecLike } from './chart-body';
import { raisePaneSlot } from './pane-slot';
import { createShell, type Shell } from './shell';
import { TableBody } from './table-body';
import { isTableSnapshotLike } from './table-workbook';
import type { SideSheetCloseReason, SideSheetController, SideSheetControllerOptions, SideSheetResult } from './types';

function createBody(options: SideSheetControllerOptions, ctx: BodyContext): SessionBody {
  if (options.mode === 'chart') {
    if (options.initialData && !isChartSpecLike(options.initialData)) throw new TypeError('chart side sheet expects a ChartSpec');
    return new ChartBody({ ctx, chart: options.chart ?? {}, initial: options.initialData as never, focus: options.focus });
  }
  if (options.initialData && !isTableSnapshotLike(options.initialData)) throw new TypeError('table side sheet expects a TableSnapshot');
  return new TableBody({
    ctx,
    table: options.table ?? {},
    initial: options.initialData as never,
    focus: options.focus,
    setupSubtitle: options.labels?.setupSubtitle ?? t('hop.tableSheet.setupSubtitle'),
  });
}

function defaultTitle(mode: 'table' | 'chart'): string {
  return mode === 'table' ? `📊 ${t('hop.tableSheet.title')}` : `📈 ${t('hop.sideSheet.chartTitle')}`;
}

const NOTICE_MS = 6000;

/** Lifecycle of one session: apply (never loses data), close, header refresh. */
class Session {
  private closed = false;
  private applying = false;
  private noticeTimer: ReturnType<typeof setTimeout> | null = null;
  private body: SessionBody | null = null;
  private readonly shell: Shell;

  constructor(private readonly options: SideSheetControllerOptions) {
    const { mode, idPrefix } = options;
    const labels = options.labels ?? {};
    const title = labels.title ?? defaultTitle(mode);
    const applyLabel = labels.applyLabel ?? (mode === 'table' ? t('hop.sideSheet.applyTable') : t('hop.sideSheet.applyChart'));
    this.shell = createShell({
      container: options.container,
      paneId: options.paneId ?? `${idPrefix}-pane`,
      idPrefix,
      mode,
      title,
      ariaLabel: labels.ariaLabel ?? title,
      applyLabel,
      legacyOpenAttrRoot: options.legacyOpenAttrRoot,
      onCloseClick: () => this.close('cancel'),
    });
    const ctx: BodyContext = {
      idPrefix,
      features: resolveFeatures(mode, options.features),
      onHeaderChange: () => this.refreshHeader(),
      applyResult: (result) => void this.applyResult(result),
      notify: (text) => this.notify(text),
    };
    const body = createBody(options, ctx);
    this.body = body;
    this.shell.body.appendChild(body.element);
    this.shell.backButton.addEventListener('click', () => {
      body.back?.();
      this.refreshHeader();
    });
    this.shell.applyButton.addEventListener('click', () => void this.apply());
    this.refreshHeader();
    body.mounted();
    this.refreshHeader();
  }

  get element(): HTMLElement {
    return this.shell.element;
  }

  isOpen(): boolean {
    return !this.closed;
  }

  /** The live body; throws once the session is closed. */
  requireOpen(): SessionBody {
    if (this.closed || !this.body) throw new Error('side sheet is closed');
    return this.body;
  }

  /** The body while open, else null (setters used by tests / commands are no-ops after close). */
  current(): SessionBody | null {
    return this.closed ? null : this.body;
  }

  refreshHeader(): void {
    if (this.body && !this.closed) this.shell.setHeader(this.body.header());
  }

  clearStatus(): void {
    this.shell.setStatus('');
  }

  /** Informational message that disappears by itself. */
  private notify(text: string): void {
    this.shell.setStatus(text, 'info');
    if (this.noticeTimer) clearTimeout(this.noticeTimer);
    this.noticeTimer = setTimeout(() => {
      this.noticeTimer = null;
      if (!this.closed) this.shell.setStatus('');
    }, NOTICE_MS);
  }

  private async applyResult(result: SideSheetResult): Promise<boolean> {
    if (this.closed || this.applying) return false;
    this.applying = true;
    this.shell.setBusy(true);
    this.shell.setStatus('');
    try {
      const outcome = await this.options.onApply(result);
      if (this.closed) return true;
      if (outcome === false) {
        this.shell.setStatus(t('hop.sideSheet.applyKeptOpen'), 'error');
        return false;
      }
      this.close('apply');
      return true;
    } catch (error) {
      console.error('[side-sheet] apply failed:', error instanceof Error ? error.name : 'error');
      if (!this.closed) this.shell.setStatus(t('hop.sideSheet.applyFailed'), 'error');
      return false;
    } finally {
      this.applying = false;
      if (!this.closed) {
        this.shell.setBusy(false);
        this.refreshHeader();
      }
    }
  }

  async apply(): Promise<boolean> {
    if (this.closed || !this.body) return false;
    const blocked = this.body.blockedReason();
    if (blocked) {
      this.shell.setStatus(blocked, 'error');
      return false;
    }
    return this.applyResult(this.body.getResult());
  }

  close(reason: SideSheetCloseReason = 'cancel'): void {
    if (this.closed) return;
    this.closed = true;
    if (this.noticeTimer) clearTimeout(this.noticeTimer);
    this.noticeTimer = null;
    this.body?.destroy();
    this.shell.dispose();
    this.options.onClose?.(reason);
  }
}

export function createSideSheetController(options: SideSheetControllerOptions): SideSheetController {
  const session = new Session(options);
  const body = () => session.current();
  return {
    element: session.element,
    mode: options.mode,
    isOpen: () => session.isOpen(),
    setInitialData(data, opts) {
      session.requireOpen().setInitialData(data, opts);
      session.clearStatus();
      session.refreshHeader();
    },
    getResult: () => session.requireOpen().getResult(),
    getIssues: () => body()?.chart?.issues() ?? [],
    focus: () => {
      // asked for again while parked behind another side pane: bring it back to the front first
      if (session.isOpen()) raisePaneSlot(options.container, session.element);
      body()?.focus();
    },
    apply: () => session.apply(),
    setCardsView: (open) => body()?.setCards(open),
    isCardsView: () => body()?.isCards() ?? false,
    setChartKind: (kind) => body()?.chart?.setKind(kind),
    setChartOrientation: (orientation) => body()?.chart?.setOrientation(orientation),
    flushPreview: () => body()?.chart?.flushPreview(),
    close: (reason) => session.close(reason),
    destroy: () => session.close('destroy'),
  };
}
