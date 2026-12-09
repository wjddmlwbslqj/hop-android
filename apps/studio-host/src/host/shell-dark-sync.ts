/**
 * jr-19: the shell chrome (menu bar + app switcher, document tab strip) follows the dark mode of the ACTIVE
 * sheet / slide workspace, so a dark workspace never sits under a light menu bar. Documents keep the app theme.
 * The decision is pure (`isShellDark`); the DOM glue mirrors the workspace attribute onto the chrome elements.
 */
export type ShellAppMode = 'document' | 'spreadsheet' | 'presentation';

export const SHELL_CHROME_IDS: readonly string[] = ['menu-bar', 'hop-doc-tabs'];
const WORKSPACE_ROOT: Record<Exclude<ShellAppMode, 'document'>, string> = {
  spreadsheet: '.hop-sh-workspace',
  presentation: '#hop-slide-workspace',
};

export function isShellDark(appMode: string | undefined, workspaceDark: { spreadsheet: boolean; presentation: boolean }): boolean {
  if (appMode === 'spreadsheet') return workspaceDark.spreadsheet;
  if (appMode === 'presentation') return workspaceDark.presentation;
  return false;
}

function isDark(doc: Document, selector: string): boolean {
  return (doc.querySelector<HTMLElement>(selector)?.dataset.viewDark ?? '') === 'true';
}

export function mountShellDarkSync(doc: Document = document): () => void {
  const studioRoot = doc.getElementById('studio-root');
  if (!studioRoot) return () => {};
  const apply = () => {
    const dark = isShellDark(studioRoot.dataset.appMode, {
      spreadsheet: isDark(doc, WORKSPACE_ROOT.spreadsheet),
      presentation: isDark(doc, WORKSPACE_ROOT.presentation),
    });
    for (const id of SHELL_CHROME_IDS) {
      const el = doc.getElementById(id);
      if (!el || (el.dataset.viewDark === 'true') === dark) continue;
      if (dark) el.dataset.viewDark = 'true';
      else delete el.dataset.viewDark;
    }
  };
  const observer = new MutationObserver(apply);
  observer.observe(studioRoot, { subtree: true, attributes: true, attributeFilter: ['data-app-mode', 'data-view-dark'] });
  apply();
  return () => observer.disconnect();
}
