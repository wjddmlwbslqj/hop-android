/**
 * Picks the platform print call for a sheet print job, in the order the document print uses:
 * the desktop / Android shell bridge (`printCurrentWebview`: Tauri `print_webview`, or the Android
 * print service inside it), then the Android WebView's own `printWebView`, then `window.print()`.
 * Lazy: the bridge may be created after the sheet host.
 */
import { printWebViewOnAndroid } from '../../core/android-bridge';

export interface WebviewPrintDeps {
  /** The shell bridge when it can print the webview (`TauriBridge`), else null. */
  getShellPrinter(): ((jobName: string) => Promise<void>) | null;
  /** Android WebView print service; false when the native bridge is missing or refused. */
  printOnAndroid(jobName: string): boolean;
  printWindow(): void;
}

export type WebviewPrinter = (jobName: string) => Promise<void>;

export function createWebviewPrinter(deps: WebviewPrintDeps): WebviewPrinter {
  return async (jobName) => {
    const shell = deps.getShellPrinter();
    if (shell) {
      await shell(jobName);
      return;
    }
    if (deps.printOnAndroid(jobName)) return;
    deps.printWindow();
  };
}

interface ShellPrintBridge {
  printCurrentWebview?: (jobName?: string) => Promise<void>;
}

/** Wires `createWebviewPrinter` to the real shell bridge (`getBridge()` returns the app's `wasm` bridge object). */
export function createDefaultWebviewPrinter(getBridge: () => unknown): WebviewPrinter {
  return createWebviewPrinter({
    getShellPrinter() {
      const bridge = getBridge() as ShellPrintBridge | null;
      if (!bridge || typeof bridge.printCurrentWebview !== 'function') return null;
      return (jobName) => bridge.printCurrentWebview!(jobName);
    },
    printOnAndroid: printWebViewOnAndroid,
    printWindow: () => window.print(),
  });
}
