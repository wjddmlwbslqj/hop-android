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
  print?: (jobName: string) => void | Promise<void>;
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
  const root = mountPrintShell(options);
  try {
    await options.buildContent(root);
  } catch (error) {
    removePrintJob();
    throw error;
  }

  options.onStatus?.(t('hop.status.openingPrintDialog'));
  await nextFrame();

  let cleaned = false;
  let cleanupTimer: number | undefined;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    if (cleanupTimer !== undefined) window.clearTimeout(cleanupTimer);
    removePrintJob();
  };
  window.addEventListener('afterprint', cleanup, { once: true });

  try {
    if (options.print) await options.print(options.jobName);
    else window.print();
    if (!cleaned) cleanupTimer = window.setTimeout(cleanup, CLEANUP_FALLBACK_MS);
  } catch (error) {
    window.removeEventListener('afterprint', cleanup);
    cleanup();
    throw error;
  }
}
