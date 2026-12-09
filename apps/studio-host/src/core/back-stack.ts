/**
 * Android hardware Back for HOP overlays (mob-13). Pure logic, no DOM.
 *
 * History entries are anonymous slots: the stack owns which overlay is on top, the browser history only has to
 * hold as many HOP entries as there are open overlays. `history.back()` / `go()` are ASYNCHRONOUS, so the stack
 * never pushes while one of its own pops is still pending (a push in between would be the entry that gets popped,
 * and the depth would drift until Back walks out of the app); it reconciles again when that popstate arrives.
 * Swapping one overlay for another (a side pane parked behind another) costs no history traffic at all.
 *
 * The Android WebView turns hardware Back into `history.back()` while the page has history entries. Every
 * overlay that becomes visible (dialog, side sheet, outline, doc canvas pane, focus mode, find bar…) gets one
 * history entry; a Back press pops the entry and closes the TOPMOST overlay only. When an overlay closes by
 * itself, its entry is consumed with `history.back()` and the resulting popstate is swallowed, so the history
 * depth always equals the number of open overlays and Back with nothing open keeps the old behaviour.
 * An overlay that ignores its close action is not re-registered (a Back press must never be trapped); if closing
 * raised another overlay (e.g. a "discard changes?" dialog) both stay registered, the dialog on top.
 */
export interface HistoryLike {
  pushState(data: unknown, unused: string): void;
  back(): void;
  /** `history.go(delta)`; used to drop several entries in ONE traversal (several back() calls may coalesce) */
  go?(delta: number): void;
}

export class BackStack {
  private stack: string[] = [];
  /** HOP entries currently in the browser history (pending pops already subtracted) */
  private entries = 0;
  /** a pop this class started is still on its way; its popstate is swallowed */
  private popPending = false;
  /** asked to close by the last Back press, not yet seen by `sync` */
  private pendingClose: string | null = null;
  /** asked to close but still visible with nothing new on top: never re-pushed (no Back trap) until it goes away */
  private readonly stuck = new Set<string>();

  constructor(
    private readonly history: HistoryLike,
    private readonly closeOverlay: (key: string) => void,
  ) {}

  /** keys of the currently visible overlays, oldest first */
  sync(visible: readonly string[]): void {
    const open = new Set(visible);
    const kept = this.stack.filter((key) => open.has(key));
    const added = visible.filter((key) => !kept.includes(key));
    if (this.pendingClose !== null && added.length === 1 && added[0] === this.pendingClose) this.stuck.add(this.pendingClose);
    this.pendingClose = null;
    for (const key of [...this.stuck]) if (!open.has(key)) this.stuck.delete(key);
    this.stack = [...kept, ...added.filter((key) => !this.stuck.has(key))];
    this.reconcile();
  }

  /** popstate handler; true when an overlay was asked to close */
  onPopState(): boolean {
    if (this.popPending) {
      this.popPending = false;
      this.reconcile();
      return false;
    }
    // A real Back press: the browser already removed one entry.
    this.entries = Math.max(0, this.entries - 1);
    const key = this.stack.pop();
    if (key === undefined) return false;
    this.pendingClose = key;
    this.closeOverlay(key);
    return true;
  }

  depth(): number {
    return this.stack.length;
  }

  /** Makes the number of HOP history entries match the open overlays, one asynchronous pop at a time. */
  private reconcile(): void {
    if (this.popPending) return;
    const diff = this.stack.length - this.entries;
    for (let i = 0; i < diff; i += 1) this.history.pushState({ hopBack: this.stack[this.entries + i] }, '');
    if (diff < 0) {
      this.popPending = true;
      if (diff === -1 || !this.history.go) this.history.back();
      else this.history.go(diff);
    }
    this.entries = this.stack.length;
  }
}
