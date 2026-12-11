import { t } from '../hop-i18n';

/**
 * The shell every print path shares: a hidden `#hop-print-root` container plus an injected
 * `@page` / `@media print` style that hides everything else, then the platform print call
 * (desktop webview print command, Android print service, or plain `window.print`).
 *
 * Document printing (`print-dialog.ts`) and sheet printing both build their pages through this, so
 * there is exactly one place that owns the print-only DOM and its cleanup.
 */
export const PRINT_ROOT_ID = 'hop-print-root';
export const PRINT_STYLE_ID = 'hop-print-style';

const CLEANUP_FALLBACK_MS = 5 * 60 * 1000;

export interface PrintOrientation {
  landscape: boolean;
}

const PAGE_SIZE_DECLARATION = /@page\s*\{[^}]*?\bsize\s*:\s*([^;}]+)/i;
const LENGTH_WITH_UNIT = /(-?\d*\.?\d+)\s*(mm|cm|in|px|pt|pc|q)\b/gi;
const UNIT_IN_MM: Record<string, number> = { mm: 1, cm: 10, q: 0.25, in: 25.4, pt: 25.4 / 72, pc: 25.4 / 6, px: 25.4 / 96 };

export function printOrientationFromPageCss(pageCss: string): PrintOrientation {
  const size = PAGE_SIZE_DECLARATION.exec(pageCss)?.[1]?.trim().toLowerCase() ?? '';
  if (/\blandscape\b/.test(size)) return { landscape: true };
  const lengths = [...size.matchAll(LENGTH_WITH_UNIT)].map(([, value, unit]) => Number(value) * UNIT_IN_MM[unit!.toLowerCase()]!);
  return { landscape: lengths.length === 2 && lengths[0]! > lengths[1]! };
}

export interface PrintJobOptions {
  /** Shown by the system print service (Android job name, PDF file name suggestion). */
  jobName: string;
  /** The `@page { ... }` rule (size and margin) of the job. */
  pageCss: string;
  /** Extra rules applied inside `@media print` (page boxes, svg sizing ...). */
  extraPrintCss?: string;
  /** `data-*` attributes set on the container (diagnostics, tests). */
  rootData?: Record<string, string>;
  /** Fills the empty container with the printable pages. May be async and may report progress itself. */
  buildContent(root: HTMLElement): void | Promise<void>;
  /** Opens the platform print dialog. Default: `window.print()`. */
  print?: (jobName: string, orientation: PrintOrientation) => void | Promise<void>;
  /** Receives the "opening the print dialog" status after the content is ready. */
  onStatus?(message: string): void;
}

function printStyleSheet(options: PrintJobOptions): string {
  return `
  ${options.pageCss}
  @media screen {
    #${PRINT_ROOT_ID} {
      display: none;
    }
  }
  @media print {
    html,
    body {
      margin: 0 !important;
      padding: 0 !important;
      background: #fff !important;
      height: auto !important;
      min-height: 0 !important;
      width: auto !important;
      overflow: visible !important;
      position: static !important;
      display: block !important;
    }
    body > :not(#${PRINT_ROOT_ID}) {
      display: none !important;
    }
    #${PRINT_ROOT_ID} {
      display: block !important;
      margin: 0 !important;
      padding: 0 !important;
      background: #fff !important;
      width: auto !important;
      height: auto !important;
      overflow: visible !important;
      position: static !important;
    }
    ${options.extraPrintCss ?? ''}
  }
`;
}

/** Removes the print container and its style. Safe to call when no job is active. */
export function removePrintJob(): void {
  document.getElementById(PRINT_STYLE_ID)?.remove();
  document.getElementById(PRINT_ROOT_ID)?.remove();
}

function mountPrintShell(options: PrintJobOptions): HTMLElement {
  removePrintJob();
  const style = document.createElement('style');
  style.id = PRINT_STYLE_ID;
  style.textContent = printStyleSheet(options);

  const root = document.createElement('div');
  root.id = PRINT_ROOT_ID;
  root.setAttribute('aria-hidden', 'true');
  root.dataset.jobName = options.jobName;
  for (const [key, value] of Object.entries(options.rootData ?? {})) root.dataset[key] = value;

  document.head.appendChild(style);
  document.body.appendChild(root);
  return root;
}

function nextFrame(): Promise<void> {
  return new Promise((resolve) => requestAnimationFrame(() => resolve()));
}

/**
 * Builds the print container, opens the print dialog and cleans up after it (on `afterprint`, on
 * an error, or after a 5 minute fallback because some webviews never fire `afterprint`).
 * A failed build or print removes the container again and rethrows.
 */
export async function runPrintJob(options: PrintJobOptions): Promise<void> {
  disarmActiveJobCleanup();
  const root = mountPrintShell(options);
  try {
    await options.buildContent(root);
  } catch (error) {
    removePrintJob();
    throw error;
  }

  options.onStatus?.(t('hop.status.openingPrintDialog'));
  await nextFrame();

  const jobCleanup = armJobCleanup();
  try {
    if (options.print) await options.print(options.jobName, printOrientationFromPageCss(options.pageCss));
    else window.print();
    jobCleanup.armFallbackTimer();
  } catch (error) {
    jobCleanup.cleanup();
    throw error;
  }
}

interface JobCleanup {
  cleanup(): void;
  armFallbackTimer(): void;
}

let disarmActiveJobCleanup: () => void = () => {};

function armJobCleanup(): JobCleanup {
  let finished = false;
  let fallbackTimer: number | undefined;
  const disarm = () => {
    finished = true;
    if (fallbackTimer !== undefined) window.clearTimeout(fallbackTimer);
    window.removeEventListener('afterprint', cleanup);
    if (disarmActiveJobCleanup === disarm) disarmActiveJobCleanup = () => {};
  };
  const cleanup = () => {
    if (finished) return;
    disarm();
    removePrintJob();
  };
  disarmActiveJobCleanup = disarm;
  window.addEventListener('afterprint', cleanup, { once: true });
  return {
    cleanup,
    armFallbackTimer() {
      if (!finished) fallbackTimer = window.setTimeout(cleanup, CLEANUP_FALLBACK_MS);
    },
  };
}
