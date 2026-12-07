/**
 * Decides where and whether the page panel is shown.
 *
 * - Desktop/tablet (> 767px): a docked column, shown by default; the choice persists.
 * - Phones (<= 767px): an overlay drawer over the editor, closed by default.
 * - Hidden while the home screen is shown and while the soft keyboard is open
 *   (detected from the visual viewport shrinking), so typing keeps the full width.
 */

const STORAGE_KEY = 'hop.page-panel';
const MOBILE_QUERY = '(max-width: 767px)';
/** Visual viewport shrink that indicates an on-screen keyboard rather than browser chrome. */
const KEYBOARD_MIN_SHRINK_PX = 150;

export type PagePanelMode = 'docked' | 'drawer';

export interface PagePanelVisibilityOptions {
  panel: HTMLElement;
  scrollContainer: HTMLElement;
  onChange(state: { mode: PagePanelMode; shown: boolean }): void;
}

function readDockedPreference(): boolean {
  try { return localStorage.getItem(STORAGE_KEY) !== 'hidden'; }
  catch { return true; }
}

function writeDockedPreference(visible: boolean): void {
  try { localStorage.setItem(STORAGE_KEY, visible ? 'shown' : 'hidden'); }
  catch { /* Keep the current window usable when storage is unavailable. */ }
}

export class PagePanelVisibility {
  private readonly mobileQuery = window.matchMedia(MOBILE_QUERY);
  private dockedVisible = readDockedPreference();
  private drawerOpen = false;
  private keyboardOpen = false;
  private homeVisible: boolean;
  private readonly homeObserver: MutationObserver;
  private readonly cleanup: (() => void)[] = [];

  constructor(private readonly options: PagePanelVisibilityOptions) {
    this.homeVisible = options.scrollContainer.classList.contains('home-visible');
    this.homeObserver = new MutationObserver(() => {
      this.homeVisible = options.scrollContainer.classList.contains('home-visible');
      this.apply();
    });
    this.homeObserver.observe(options.scrollContainer, { attributes: true, attributeFilter: ['class'] });
    const onMediaChange = (): void => this.apply();
    this.mobileQuery.addEventListener('change', onMediaChange);
    this.cleanup.push(() => this.mobileQuery.removeEventListener('change', onMediaChange));
    this.watchKeyboard();
    this.apply();
  }

  get mode(): PagePanelMode {
    return this.mobileQuery.matches ? 'drawer' : 'docked';
  }

  get shown(): boolean {
    if (this.homeVisible || this.keyboardOpen) return false;
    return this.mode === 'drawer' ? this.drawerOpen : this.dockedVisible;
  }

  toggle(): void {
    if (this.mode === 'drawer') {
      this.drawerOpen = !this.drawerOpen;
    } else {
      this.dockedVisible = !this.dockedVisible;
      writeDockedPreference(this.dockedVisible);
    }
    this.apply();
  }

  /** Closes the phone drawer, e.g. after the user picked a page. */
  closeDrawer(): void {
    if (this.mode !== 'drawer' || !this.drawerOpen) return;
    this.drawerOpen = false;
    this.apply();
  }

  dispose(): void {
    this.homeObserver.disconnect();
    for (const dispose of this.cleanup) dispose();
  }

  /**
   * Compares the visible height with the tallest one seen at the same visible width.
   * `innerHeight` is not a usable reference: an Android WebView in adjustResize mode
   * shrinks it together with the keyboard, and a zoomed-out layout viewport makes it
   * taller than the screen. Multiplying by `scale` keeps pinch-zoom from looking like
   * a keyboard; a rotation (new width) starts a new baseline.
   */
  private watchKeyboard(): void {
    const viewport = window.visualViewport;
    if (!viewport) return;
    let baselineWidth = 0;
    let baselineHeight = 0;
    const onResize = (): void => {
      const width = Math.round(viewport.width * viewport.scale);
      const height = viewport.height * viewport.scale;
      if (width !== baselineWidth) {
        baselineWidth = width;
        baselineHeight = height;
      }
      baselineHeight = Math.max(baselineHeight, height);
      const open = baselineHeight - height > KEYBOARD_MIN_SHRINK_PX;
      if (open === this.keyboardOpen) return;
      this.keyboardOpen = open;
      this.apply();
    };
    onResize();
    viewport.addEventListener('resize', onResize);
    this.cleanup.push(() => viewport.removeEventListener('resize', onResize));
  }

  private apply(): void {
    const { panel } = this.options;
    const mode = this.mode;
    const shown = this.shown;
    panel.dataset.mode = mode;
    panel.classList.toggle('is-open', shown);
    panel.hidden = this.homeVisible;
    panel.setAttribute('aria-hidden', String(!shown));
    this.options.onChange({ mode, shown });
  }
}
