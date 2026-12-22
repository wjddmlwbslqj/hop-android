import { t } from '../hop-i18n';

export interface DriveTextPromptOptions {
  title: string;
  initialValue?: string;
  placeholder?: string;
  confirmLabel?: string;
}

export function openDriveTextPrompt(options: DriveTextPromptOptions): Promise<string | null> {
  return new Promise((resolve) => {
    document.getElementById('hop-drive-prompt-backdrop')?.remove();

    const backdrop = document.createElement('div');
    backdrop.id = 'hop-drive-prompt-backdrop';
    backdrop.className = 'hop-drive-backdrop hop-drive-prompt-backdrop';

    const dialog = document.createElement('div');
    dialog.className = 'hop-drive-dialog hop-drive-prompt-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.tabIndex = -1;

    const header = document.createElement('div');
    header.className = 'hop-drive-dialog-header';
    const heading = document.createElement('h3');
    heading.className = 'hop-drive-dialog-title';
    heading.textContent = options.title;
    header.appendChild(heading);

    const body = document.createElement('div');
    body.className = 'hop-drive-prompt-body';
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'hop-drive-input';
    input.value = options.initialValue ?? '';
    if (options.placeholder) input.placeholder = options.placeholder;
    body.appendChild(input);

    const footer = document.createElement('div');
    footer.className = 'hop-drive-dialog-footer';
    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'hop-drive-btn';
    cancelBtn.textContent = t('hop.common.cancel');
    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'hop-drive-btn hop-drive-btn-primary';
    okBtn.textContent = options.confirmLabel ?? t('hop.common.ok');
    footer.append(cancelBtn, okBtn);

    dialog.append(header, body, footer);
    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);

    let closed = false;
    const finish = (value: string | null) => {
      if (closed) return;
      closed = true;
      window.removeEventListener('keydown', onKeyDown, true);
      backdrop.remove();
      resolve(value);
    };

    const submit = () => {
      const trimmed = input.value.trim();
      if (!trimmed) return;
      finish(trimmed);
    };

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        finish(null);
      } else if (event.key === 'Enter' && document.activeElement === input) {
        event.preventDefault();
        submit();
      }
    };

    cancelBtn.addEventListener('click', () => finish(null));
    okBtn.addEventListener('click', submit);
    backdrop.addEventListener('click', (event) => {
      if (event.target === backdrop) finish(null);
    });
    window.addEventListener('keydown', onKeyDown, true);
    input.focus();
    input.select();
  });
}
