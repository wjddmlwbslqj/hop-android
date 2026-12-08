import { t } from '../../hop-i18n';

export type KeypadAction =
  | { type: 'text'; value: string }
  | { type: 'backspace' }
  | { type: 'enter' }
  | { type: 'tab' }
  | { type: 'sum' }
  | { type: 'keyboard' };

interface KeyDef {
  label: string;
  action: KeypadAction;
  kind?: 'secondary' | 'emphasis';
  span?: number;
}

const KEY_ROWS: readonly KeyDef[][] = [
  [
    { label: 'Tab', action: { type: 'tab' }, kind: 'secondary' },
    { label: '7', action: { type: 'text', value: '7' } },
    { label: '8', action: { type: 'text', value: '8' } },
    { label: '9', action: { type: 'text', value: '9' } },
    { label: '(', action: { type: 'text', value: '(' }, kind: 'secondary' },
    { label: ')', action: { type: 'text', value: ')' }, kind: 'secondary' },
    { label: '⌫', action: { type: 'backspace' }, kind: 'secondary' },
  ],
  [
    { label: 'Σ', action: { type: 'sum' }, kind: 'secondary' },
    { label: '4', action: { type: 'text', value: '4' } },
    { label: '5', action: { type: 'text', value: '5' } },
    { label: '6', action: { type: 'text', value: '6' } },
    { label: '×', action: { type: 'text', value: '*' }, kind: 'secondary' },
    { label: '÷', action: { type: 'text', value: '/' }, kind: 'secondary' },
    { label: '%', action: { type: 'text', value: '%' }, kind: 'secondary' },
  ],
  [
    { label: ':', action: { type: 'text', value: ':' }, kind: 'secondary' },
    { label: '1', action: { type: 'text', value: '1' } },
    { label: '2', action: { type: 'text', value: '2' } },
    { label: '3', action: { type: 'text', value: '3' } },
    { label: '+', action: { type: 'text', value: '+' }, kind: 'secondary' },
    { label: '−', action: { type: 'text', value: '-' }, kind: 'secondary' },
    { label: '$', action: { type: 'text', value: '$' }, kind: 'secondary' },
  ],
  [
    { label: 'abc', action: { type: 'keyboard' }, kind: 'secondary' },
    { label: '0', action: { type: 'text', value: '0' }, span: 2 },
    { label: '.', action: { type: 'text', value: '.' } },
    { label: ',', action: { type: 'text', value: ',' } },
    { label: '=', action: { type: 'text', value: '=' }, kind: 'secondary' },
    { label: '⏎', action: { type: 'enter' }, kind: 'emphasis' },
  ],
];

export interface KeypadController {
  element: HTMLElement;
  toggle(force?: boolean): boolean;
  isVisible(): boolean;
  destroy(): void;
}

export function createSheetKeypad(
  onAction: (action: KeypadAction) => void,
  options?: { id?: string },
): KeypadController {
  const root = document.createElement('div');
  root.id = options?.id ?? 'hop-sh-keypad';
  root.className = 'hop-sh-keypad';
  root.setAttribute('role', 'group');
  root.setAttribute('aria-label', t('hop.sheet.keypad'));
  root.hidden = true;

  for (const row of KEY_ROWS) {
    const rowEl = document.createElement('div');
    rowEl.className = 'hop-sh-kp-row';
    for (const key of row) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `hop-sh-kp-key${key.kind ? ` is-${key.kind}` : ''}`;
      if (key.span) btn.style.flexGrow = String(key.span);
      btn.textContent = key.label;
      btn.addEventListener('pointerdown', (e) => {
        e.preventDefault();
        onAction(key.action);
      });
      rowEl.appendChild(btn);
    }
    root.appendChild(rowEl);
  }

  return {
    element: root,
    toggle(force?: boolean) {
      const next = typeof force === 'boolean' ? force : Boolean(root.hidden);
      root.hidden = !next;
      return next;
    },
    isVisible: () => !root.hidden,
    destroy() {
      root.remove();
    },
  };
}
