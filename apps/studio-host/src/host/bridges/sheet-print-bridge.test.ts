import { describe, expect, it, vi } from 'vitest';
import { createWebviewPrinter } from './sheet-print-bridge';

function deps(overrides: Partial<Parameters<typeof createWebviewPrinter>[0]> = {}) {
  return {
    getShellPrinter: vi.fn(() => null),
    printOnAndroid: vi.fn(() => false),
    printWindow: vi.fn(),
    ...overrides,
  };
}

describe('createWebviewPrinter', () => {
  it('prefers the shell bridge and hands it the job name', async () => {
    const shell = vi.fn(async () => undefined);
    const d = deps({ getShellPrinter: () => shell });
    await createWebviewPrinter(d)('Book1 - Sheet1');
    expect(shell).toHaveBeenCalledWith('Book1 - Sheet1', { landscape: false });
    expect(d.printOnAndroid).not.toHaveBeenCalled();
    expect(d.printWindow).not.toHaveBeenCalled();
  });

  it('propagates a shell print failure (the job reports it, never window.print as a second dialog)', async () => {
    const d = deps({ getShellPrinter: () => async () => { throw new Error('print_webview failed'); } });
    await expect(createWebviewPrinter(d)('x')).rejects.toThrow('print_webview failed');
    expect(d.printWindow).not.toHaveBeenCalled();
  });

  it('uses the Android print service without a shell bridge', async () => {
    const d = deps({ printOnAndroid: vi.fn(() => true) });
    await createWebviewPrinter(d)('Budget');
    expect(d.printOnAndroid).toHaveBeenCalledWith('Budget', false);
    await createWebviewPrinter(d)('Wide', { landscape: true });
    expect(d.printOnAndroid).toHaveBeenLastCalledWith('Wide', true);
    expect(d.printWindow).not.toHaveBeenCalled();
  });

  it('falls back to window.print when nothing else can print', async () => {
    const d = deps();
    await createWebviewPrinter(d)('x');
    expect(d.printOnAndroid).toHaveBeenCalledWith('x', false);
    expect(d.printWindow).toHaveBeenCalledTimes(1);
  });

  it('asks for the shell bridge lazily on every print', async () => {
    const getShellPrinter = vi.fn(() => null);
    const printer = createWebviewPrinter(deps({ getShellPrinter }));
    expect(getShellPrinter).not.toHaveBeenCalled();
    await printer('a');
    await printer('b');
    expect(getShellPrinter).toHaveBeenCalledTimes(2);
  });
});
