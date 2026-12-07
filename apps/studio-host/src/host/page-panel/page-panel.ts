/**
 * PowerPoint-style page panel: a thumbnail list of pages with add, duplicate,
 * delete and reorder (buttons or drag). All edits go through HOP page commands, so
 * they are single undo steps and respect form/read-only mode.
 */
import type { CommandDispatcher, CommandServices } from '@/upstream/commands';
import type { EventBus, WasmBridge } from '@/upstream/core';
import { pageEngineOf } from './page-engine';
import { pageCaretStart } from './page-boundaries';
import { runPageAction } from './page-actions';
import { canEditPages, PAGE_PANEL_TOGGLE_EVENT } from './page-commands';
import { PageDragController } from './page-drag';
import {
  createPageListItem,
  createPanelHeader,
  PAGE_ITEM_COMMANDS,
  updatePageListItem,
  type PageItemAction,
  type PageItemState,
  type PageListItem,
} from './page-panel-dom';
import { PagePanelVisibility, type PagePanelMode } from './page-panel-visibility';
import { PageThumbnails } from './page-thumbnails';

export interface PagePanelDependencies {
  root: HTMLElement;
  scrollContainer: HTMLElement;
  wasm: WasmBridge;
  eventBus: EventBus;
  dispatcher: CommandDispatcher;
  services: CommandServices;
}

const THUMB_WIDTH: Record<PagePanelMode, number> = { docked: 116, drawer: 128 };
const TOGGLE_SELECTOR = '[data-cmd="view:page-panel"]';

export class PagePanel {
  private readonly list: HTMLOListElement;
  private readonly indicator: HTMLDivElement;
  private readonly entries: PageListItem[] = [];
  private readonly thumbnails: PageThumbnails;
  private readonly visibility: PagePanelVisibility;
  private readonly drag: PageDragController;
  private mode: PagePanelMode = 'docked';
  private shown = false;
  private activePage = 0;
  private stale = true;
  private refreshTimer: number | null = null;
  /** Ends every DOM listener and event-bus subscription in `dispose()`. */
  private readonly lifetime = new AbortController();
  private readonly unsubscribers: (() => void)[] = [];

  constructor(private readonly deps: PagePanelDependencies) {
    const { root, dispatcher } = deps;
    root.replaceChildren(createPanelHeader(
      () => dispatcher.dispatch('page:add-after', { pageIndex: this.activePage }),
      () => dispatcher.dispatch('view:page-panel'),
    ));
    this.list = document.createElement('ol');
    this.list.className = 'hop-page-list';
    this.indicator = document.createElement('div');
    this.indicator.className = 'hop-page-drop-indicator';
    this.indicator.hidden = true;
    this.list.append(this.indicator);
    root.append(this.list);
    this.thumbnails = new PageThumbnails(deps.wasm, this.list, () => THUMB_WIDTH[this.mode]);
    this.drag = new PageDragController({
      list: this.list,
      indicator: this.indicator,
      itemSelector: '.hop-page-item',
      ignoreSelector: '.hop-page-action',
      pageOf: (item) => Number(item.dataset.page),
      canDrop: (from, to) => this.canEdit() && this.sectionOf(from) === this.sectionOf(to),
      onDrop: (from, to) => this.movePage(from, to),
    });
    const { signal } = this.lifetime;
    this.list.addEventListener('click', (event) => this.onListClick(event), { signal });
    root.addEventListener('mousedown', (event) => {
      // Keep keyboard focus in the editor on desktop; buttons still receive clicks.
      if ((event.target as HTMLElement).closest('button')) event.preventDefault();
    }, { signal });
    this.visibility = new PagePanelVisibility({
      panel: root,
      scrollContainer: deps.scrollContainer,
      onChange: ({ mode, shown }) => this.onVisibilityChange(mode, shown),
    });
    this.subscribe();
  }

  dispose(): void {
    this.lifetime.abort();
    for (const unsubscribe of this.unsubscribers.splice(0)) unsubscribe();
    if (this.refreshTimer !== null) window.clearTimeout(this.refreshTimer);
    this.drag.dispose();
    this.visibility.dispose();
    this.thumbnails.dispose();
    this.deps.root.replaceChildren();
  }

  private subscribe(): void {
    const { eventBus } = this.deps;
    this.unsubscribers.push(
      eventBus.on(PAGE_PANEL_TOGGLE_EVENT, () => this.visibility.toggle()),
      eventBus.on('document-swapped', () => this.clear()),
      eventBus.on('document-view-loaded', () => this.scheduleRefresh(0)),
      eventBus.on('tab-activated', () => this.scheduleRefresh(0)),
      eventBus.on('document-layout-refreshed', () => this.scheduleRefresh(120)),
      eventBus.on('document-changed', () => this.scheduleRefresh(400)),
      eventBus.on('current-page-changed', (page) => this.setActive(Number(page))),
    );
    const statusToggle = document.getElementById('sb-page-panel');
    const { signal } = this.lifetime;
    // Like the toolbar buttons: keep focus (and the soft keyboard) in the editor.
    statusToggle?.addEventListener('mousedown', (event) => event.preventDefault(), { signal });
    statusToggle?.addEventListener('click', () => this.deps.dispatcher.dispatch('view:page-panel'), { signal });
  }

  private canEdit(): boolean {
    return canEditPages(this.deps.services.getContext());
  }

  private onVisibilityChange(mode: PagePanelMode, shown: boolean): void {
    this.deps.root.style.setProperty('--hop-thumb-width', `${THUMB_WIDTH[mode]}px`);
    if (mode !== this.mode) {
      this.mode = mode;
      this.thumbnails.invalidate();
    }
    this.shown = shown;
    for (const toggle of document.querySelectorAll<HTMLElement>(TOGGLE_SELECTOR)) {
      toggle.classList.toggle('active', shown);
      const stateAttribute = toggle.getAttribute('role') === 'menuitemcheckbox' ? 'aria-checked' : 'aria-pressed';
      toggle.setAttribute(stateAttribute, String(shown));
    }
    if (shown && this.stale) this.scheduleRefresh(0);
    if (shown) this.revealActive();
  }

  private scheduleRefresh(delay: number): void {
    this.stale = true;
    if (!this.shown) return;
    if (this.refreshTimer !== null) window.clearTimeout(this.refreshTimer);
    this.refreshTimer = window.setTimeout(() => {
      this.refreshTimer = null;
      this.refresh();
    }, delay);
  }

  private clear(): void {
    for (const entry of this.entries.splice(0)) {
      this.thumbnails.detach(entry.canvas);
      entry.item.remove();
    }
    this.stale = true;
  }

  private refresh(): void {
    const { wasm } = this.deps;
    const count = wasm.pageCount;
    while (this.entries.length > count) {
      const entry = this.entries.pop()!;
      this.thumbnails.detach(entry.canvas);
      entry.item.remove();
    }
    const states = this.readPageStates(count);
    states.forEach((state, page) => this.syncEntry(page, state));
    this.stale = false;
    this.thumbnails.invalidate();
    this.setActive(Math.min(this.activePage, Math.max(0, count - 1)));
  }

  private syncEntry(page: number, state: PageItemState): void {
    let entry = this.entries[page];
    if (!entry) {
      entry = createPageListItem();
      this.entries.push(entry);
      this.list.append(entry.item);
      this.thumbnails.attach(entry.canvas, page);
    }
    updatePageListItem(entry, state);
    this.thumbnails.setPage(entry.canvas, page);
  }

  private readPageStates(count: number): PageItemState[] {
    const infos = Array.from({ length: count }, (_, page) => this.deps.wasm.getPageInfo(page));
    const sectionPages = new Map<number, number>();
    for (const info of infos) sectionPages.set(info.sectionIndex, (sectionPages.get(info.sectionIndex) ?? 0) + 1);
    return infos.map((info, page) => ({
      page,
      pageNumber: info.pageNumber ?? page + 1,
      width: info.width,
      height: info.height,
      section: info.sectionIndex,
      canMoveUp: page > 0 && infos[page - 1].sectionIndex === info.sectionIndex,
      canMoveDown: page + 1 < count && infos[page + 1].sectionIndex === info.sectionIndex,
      canDelete: (sectionPages.get(info.sectionIndex) ?? 0) > 1,
    }));
  }

  private sectionOf(page: number): number | undefined {
    const section = this.entries[page]?.item.dataset.section;
    return section === undefined ? undefined : Number(section);
  }

  private setActive(page: number): void {
    if (!Number.isInteger(page) || page < 0) return;
    this.entries[this.activePage]?.item.classList.remove('is-active');
    this.activePage = page;
    const entry = this.entries[page];
    if (!entry) return;
    entry.item.classList.add('is-active');
    entry.thumb.setAttribute('aria-current', 'page');
    for (const other of this.entries) if (other !== entry) other.thumb.removeAttribute('aria-current');
    this.revealActive();
  }

  /**
   * Scrolls only the list. `scrollIntoView` would also scroll `overflow: hidden`
   * ancestors (the editor row, the page), shifting the whole editor on phones.
   */
  private revealActive(): void {
    const item = this.entries[this.activePage]?.item;
    if (!this.shown || !item || this.list.classList.contains('is-reordering')) return;
    const { list } = this;
    const top = item.offsetTop;
    const bottom = top + item.offsetHeight;
    if (top < list.scrollTop) list.scrollTop = top;
    else if (bottom > list.scrollTop + list.clientHeight) list.scrollTop = bottom - list.clientHeight;
  }

  private onListClick(event: MouseEvent): void {
    const target = event.target as HTMLElement;
    const item = target.closest<HTMLElement>('.hop-page-item');
    if (!item) return;
    const page = Number(item.dataset.page);
    const actionButton = target.closest<HTMLButtonElement>('.hop-page-action');
    if (actionButton) {
      this.runItemAction(actionButton.dataset.pageAction as PageItemAction, page);
    } else if (target.closest('.hop-page-thumb')) {
      this.navigate(page);
    }
  }

  private runItemAction(action: PageItemAction, page: number): void {
    this.deps.dispatcher.dispatch(PAGE_ITEM_COMMANDS[action], { pageIndex: page });
  }

  private movePage(from: number, to: number): void {
    if (!this.canEdit()) return;
    runPageAction(this.deps.services, { kind: 'move', from, to });
  }

  /** Shows `page`; on desktop also puts the caret at its first position. */
  private navigate(page: number): void {
    this.setActive(page);
    if (this.mode === 'docked') this.placeCaretAtPage(page);
    this.deps.services.gotoPage(page);
    this.visibility.closeDrawer();
  }

  private placeCaretAtPage(page: number): void {
    const engine = pageEngineOf(this.deps.wasm);
    const start = engine ? pageCaretStart(engine, page) : null;
    if (!start) return;
    this.deps.services.getInputHandler()?.moveCursorTo({
      sectionIndex: start.section,
      paragraphIndex: start.para,
      charOffset: start.offset,
    });
  }
}

/** Builds the panel inside `#hop-page-panel`; returns null when the host markup is absent. */
export function mountPagePanel(deps: Omit<PagePanelDependencies, 'root' | 'scrollContainer'>): PagePanel | null {
  const root = document.getElementById('hop-page-panel');
  const scrollContainer = document.getElementById('scroll-container');
  if (!root || !scrollContainer) return null;
  return new PagePanel({ ...deps, root, scrollContainer });
}
