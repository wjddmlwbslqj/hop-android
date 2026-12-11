/**
 * Picks the platform print call for a sheet print job, in the order the document print uses:
 * the desktop / Android shell bridge (`printCurrentWebview`: Tauri `print_webview`, or the Android
 * print service inside it), then the Android WebView's own `printWebView`, then `window.print()`.
 * Lazy: the bridge may be created after the sheet host.
 */
import { printWebViewOnAndroid } from '../../core/android-bridge';
import type { PrintOrientation } from '../../ui/print-job';

export interface WebviewPrintDeps {
  /** The shell bridge when it can print the webview (`TauriBridge`), else null. */
  getShellPrinter(): ((jobName: string, orientation: PrintOrientation) => Promise<void>) | null;
  /** Android WebView print service; false when the native bridge is missing or refused. */
  printOnAndroid(jobName: string, landscape: boolean): boolean;
  printWindow(): void;
}

export type WebviewPrinter = (jobName: string, orientation?: PrintOrientation) => Promise<void>;

export function createWebviewPrinter(deps: WebviewPrintDeps): WebviewPrinter {
  return async (jobName, orientation = { landscape: false }) => {
    const shell = deps.getShellPrinter();
    if (shell) {
      await shell(jobName, orientation);
      return;
    }
    if (deps.printOnAndroid(jobName, orientation.landscape)) return;
    deps.printWindow();
  };
}

interface ShellPrintBridge {
  printCurrentWebview?: (jobName?: string, orientation?: PrintOrientation) => Promise<void>;
}

/** Wires `createWebviewPrinter` to the real shell bridge (`getBridge()` returns the app's `wasm` bridge object). */
export function createDefaultWebviewPrinter(getBridge: () => unknown): WebviewPrinter {
  return createWebviewPrinter({
    getShellPrinter() {
      const bridge = getBridge() as ShellPrintBridge | null;
      if (!bridge || typeof bridge.printCurrentWebview !== 'function') return null;
      return (jobName, orientation) => bridge.printCurrentWebview!(jobName, orientation);
    },
    printOnAndroid: printWebViewOnAndroid,
    printWindow: () => window.print(),
  });
}
