/**
 * Outline / script side panel of the slide workspace: shell (tabs, close, touch toolbar) around the Outline editor and
 * the Script tab. Docks left of the canvas on desktop, becomes a bottom sheet on a phone (CSS only, see
 * `styles/slide-outline.css`). It never overlaps the c1 side sheet: both are flex siblings of the canvas column.
 */
import { t } from '../../hop-i18n';
import { createOutlineEditor, type OutlineEditor, type OutlineEditorDeps, type OutlineToolAction } from './slide-outline-editor';
import { createScriptTab, type ScriptTab, type ScriptTabDeps } from './slide-outline-script';
import type { SlideHostChangeReason } from './slide-host-state';

export type OutlinePanelDeps = OutlineEditorDeps & ScriptTabDeps & { onToggled?(open: boolean): void };

export interface OutlinePanel {
  element: HTMLElement;
  isOpen(): boolean;
  setOpen(open: boolean): void;
  onHostChange(reason: SlideHostChangeReason): void;
  destroy(): void;
}

type TabId = 'outline' | 'script';

interface ToolSpec {
  action: OutlineToolAction['kind'];
  glyph: string;
  labelKey: string;
}

const TOOLS: readonly ToolSpec[] = [
  { action: 'outdent', glyph: '⇤', labelKey: 'hop.slideOutline.outdent' },
  { action: 'indent', glyph: '⇥', labelKey: 'hop.slideOutline.indent' },
  { action: 'up', glyph: '↑', labelKey: 'hop.slideOutline.moveUp' },
  { action: 'down', glyph: '↓', labelKey: 'hop.slideOutline.moveDown' },
  { action: 'addRow', glyph: '+', labelKey: 'hop.slideOutline.addRow' },
  { action: 'addSlide', glyph: '▭+', labelKey: 'hop.slideOutline.addSlide' },
  { action: 'delete', glyph: '✕', labelKey: 'hop.slideOutline.deleteRow' },
];

function button(className: string, text: string, label: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = className;
  b.textContent = text;
  b.title = label;
  b.setAttribute('aria-label', label);
  // keep the caret (and a running composition) in the row while a tool button is pressed
  b.addEventListener('mousedown', (e) => e.preventDefault());
  return b;
}

export function createOutlinePanel(deps: OutlinePanelDeps): OutlinePanel {
  let open = false;
  let tab: TabId = 'outline';

  const root = document.createElement('aside');
  root.id = 'hop-slide-outline';
  root.className = 'hop-so-panel';
  root.hidden = true;
  root.setAttribute('aria-label', t('hop.slideOutline.panelLabel'));

  const head = document.createElement('div');
  head.className = 'hop-so-head';
  const tabs = document.createElement('div');
  tabs.className = 'hop-so-tabs';
  tabs.setAttribute('role', 'tablist');
  tabs.setAttribute('aria-label', t('hop.slideOutline.tabsLabel'));
  const tabButtons = new Map<TabId, HTMLButtonElement>();
  for (const [id, key] of [['outline', 'hop.slideOutline.tabOutline'], ['script', 'hop.slideOutline.tabScript']] as const) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-so-tab';
    b.dataset.soTab = id;
    b.setAttribute('role', 'tab');
    b.id = `hop-so-tab-${id}`;
    b.textContent = t(key);
    b.addEventListener('click', () => setTab(id));
    b.addEventListener('keydown', (e) => {
      if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return;
      e.preventDefault();
      const next: TabId = id === 'outline' ? 'script' : 'outline';
      setTab(next);
      tabButtons.get(next)?.focus();
    });
    tabs.appendChild(b);
    tabButtons.set(id, b);
  }
  const closeBtn = button('hop-so-close', '×', t('hop.slideOutline.close'));
  closeBtn.addEventListener('click', () => setOpen(false));
  head.append(tabs, closeBtn);

  const editor: OutlineEditor = createOutlineEditor(deps, () => syncToolbar());
  const script: ScriptTab = createScriptTab(deps);

  const toolbar = document.createElement('div');
  toolbar.className = 'hop-so-toolbar';
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', t('hop.slideOutline.toolbarLabel'));
  const toolButtons = new Map<ToolSpec['action'], HTMLButtonElement>();
  for (const spec of TOOLS) {
    const b = button('hop-so-tool', spec.glyph, t(spec.labelKey));
    b.dataset.soTool = spec.action;
    b.addEventListener('click', () => editor.runTool({ kind: spec.action }));
    toolbar.appendChild(b);
    toolButtons.set(spec.action, b);
  }
  const hint = document.createElement('p');
  hint.className = 'hop-so-hint hop-so-hint-keys';
  hint.textContent = t('hop.slideOutline.hint');
  const hintTouch = document.createElement('p');
  hintTouch.className = 'hop-so-hint hop-so-hint-touch';
  hintTouch.textContent = t('hop.slideOutline.hintTouch');

  const outlinePane = document.createElement('div');
  outlinePane.className = 'hop-so-pane';
  outlinePane.dataset.soPane = 'outline';
  outlinePane.setAttribute('role', 'tabpanel');
  outlinePane.setAttribute('aria-labelledby', 'hop-so-tab-outline');
  const listWrap = document.createElement('div');
  listWrap.className = 'hop-so-listwrap';
  listWrap.appendChild(editor.element);
  outlinePane.append(toolbar, listWrap, hint, hintTouch);

  const scriptPane = document.createElement('div');
  scriptPane.className = 'hop-so-pane';
  scriptPane.dataset.soPane = 'script';
  scriptPane.setAttribute('role', 'tabpanel');
  scriptPane.setAttribute('aria-labelledby', 'hop-so-tab-script');
  scriptPane.appendChild(script.element);
  root.append(head, outlinePane, scriptPane);

  function syncToolbar(): void {
    const row = editor.currentRow();
    const isTitleRow = Boolean(row && (row.kind === 'title' || row.level <= 0));
    const del = toolButtons.get('delete');
    if (del) {
      const label = t(isTitleRow ? 'hop.slideOutline.deleteSlide' : 'hop.slideOutline.deleteRow');
      del.title = label;
      del.setAttribute('aria-label', label);
    }
  }

  function setTab(next: TabId): void {
    if (tab === 'outline' && next !== 'outline') editor.flush();
    tab = next;
    for (const [id, b] of tabButtons) {
      const on = id === next;
      b.classList.toggle('is-active', on);
      b.setAttribute('aria-selected', String(on));
      b.tabIndex = on ? 0 : -1;
    }
    outlinePane.hidden = next !== 'outline';
    scriptPane.hidden = next !== 'script';
    if (!open) return;
    if (next === 'script') script.refresh();
    else {
      editor.open();
      syncToolbar();
    }
  }

  function setOpen(next: boolean): void {
    if (next === open) return;
    open = next;
    if (!next) editor.close();
    root.hidden = !next;
    if (next) setTab(tab);
    deps.onToggled?.(next);
  }

  // focus left the panel (not just moved between its controls): write the pending batch to the deck
  root.addEventListener('focusout', (e) => {
    if (editor.isRendering()) return;
    const to = e.relatedTarget as Node | null;
    if (!to || !root.contains(to)) editor.flush();
  });
  setTab('outline');

  return {
    element: root,
    isOpen: () => open,
    setOpen,
    onHostChange(reason) {
      if (!open) return;
      if (tab === 'outline') editor.onHostChange(reason);
      else script.onHostChange(reason);
    },
    destroy() {
      editor.destroy();
      script.destroy();
      root.remove();
    },
  };
}
