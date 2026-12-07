const OVERLAY_ID = 'hop-loading-overlay';

let activeLoadingCount = 0;

interface LoadingOverlayElements {
  root: HTMLElement;
  label: HTMLElement;
}

function getLoadingOverlayElements(): LoadingOverlayElements | null {
  if (
    typeof document === 'undefined' ||
    !document.body ||
    typeof document.createElement !== 'function' ||
    typeof document.getElementById !== 'function'
  ) {
    return null;
  }

  const existingRoot = document.getElementById(OVERLAY_ID);
  if (existingRoot) {
    const existingLabel = existingRoot.querySelector('.hop-loading-label') as HTMLElement | null;
    if (existingLabel) {
      return { root: existingRoot, label: existingLabel };
    }
    existingRoot.remove();
  }

  const root = document.createElement('div');
  root.id = OVERLAY_ID;
  root.setAttribute('role', 'status');
  root.setAttribute('aria-live', 'polite');
  root.hidden = true;

  const card = document.createElement('div');
  card.className = 'hop-loading-card';

  const spinner = document.createElement('span');
  spinner.className = 'hop-loading-spinner';
  spinner.setAttribute('aria-hidden', 'true');

  const label = document.createElement('span');
  label.className = 'hop-loading-label';

  card.append(spinner, label);
  root.appendChild(card);
  document.body.appendChild(root);
  return { root, label };
}

export function beginLoadingOverlay(message: string): () => void {
  activeLoadingCount += 1;
  const elements = getLoadingOverlayElements();
  if (elements) {
    elements.label.textContent = message;
    elements.root.hidden = false;
  }

  let released = false;
  return () => {
    if (released) return;
    released = true;
    activeLoadingCount = Math.max(0, activeLoadingCount - 1);
    if (activeLoadingCount === 0) {
      const current =
        typeof document !== 'undefined' && typeof document.getElementById === 'function'
          ? document.getElementById(OVERLAY_ID)
          : null;
      if (current) {
        current.hidden = true;
      }
    }
  };
}

export function resetLoadingOverlayForTest(): void {
  activeLoadingCount = 0;
  const current =
    typeof document !== 'undefined' && typeof document.getElementById === 'function'
      ? document.getElementById(OVERLAY_ID)
      : null;
  current?.remove();
}

export async function yieldToNextPaint(): Promise<void> {
  if (typeof requestAnimationFrame !== 'function') return;
  await new Promise<void>((resolve) => {
    requestAnimationFrame(() => resolve());
  });
}
