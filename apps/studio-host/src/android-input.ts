import type { EventBus } from '@/upstream/core';
import type { InputHandler } from '@/upstream/editor';
import { detectDesktopPlatform } from './platform';

export interface AndroidInputOptions {
  container: HTMLElement;
  eventBus: EventBus;
  getInputHandler: () => InputHandler | null;
}

/**
 * Android WebView 가상 키보드(삼성 키보드, Gboard 등) 및 한글 조합(IME) 환경에 맞춘 입력 최적화 계층.
 * - 한글 조합 중(composition) 불필요한 상태 갱신/레이아웃 충돌 방지
 * - 조합 종료(compositionend) 시 최종 음절/문자열 동기화 보장
 * - 캔버스 탭 시 숨김 입력 요소 포커스 유지 및 터치 스크롤 충돌 완화
 */
export function setupAndroidInputOptimization({
  container,
  eventBus,
  getInputHandler,
}: AndroidInputOptions): () => void {
  if (detectDesktopPlatform() !== 'android') {
    return () => {};
  }

  let isComposing = false;
  let lastCommittedValue = '';

  const findImeTarget = (): HTMLTextAreaElement | HTMLElement | null => {
    const active = document.activeElement as HTMLElement | null;
    if (active && (active.tagName === 'TEXTAREA' || active.isContentEditable)) {
      return active;
    }
    return (
      container.querySelector<HTMLTextAreaElement>('textarea') ??
      document.querySelector<HTMLTextAreaElement>('textarea.ime-input, textarea[data-ime]')
    );
  };

  const focusImeForEditing = (): void => {
    const handler = getInputHandler();
    if (!handler || !handler.isActive()) return;
    const imeEl = findImeTarget();
    if (!imeEl) return;
    try {
      imeEl.focus({ preventScroll: true });
    } catch {
      imeEl.focus();
    }
  };

  const handleCompositionStart = (e: CompositionEvent): void => {
    isComposing = true;
    lastCommittedValue = typeof e.data === 'string' ? e.data : '';
    eventBus.emit('android-ime-composing', { composing: true, data: lastCommittedValue });
  };

  const handleCompositionUpdate = (e: CompositionEvent): void => {
    isComposing = true;
    const data = typeof e.data === 'string' ? e.data : '';
    eventBus.emit('android-ime-composing', { composing: true, data });
  };

  const handleCompositionEnd = (e: CompositionEvent): void => {
    const finalText = typeof e.data === 'string' ? e.data : '';
    isComposing = false;
    lastCommittedValue = finalText;
    eventBus.emit('android-ime-composing', { composing: false, data: finalText });
    const target = e.target as HTMLTextAreaElement | HTMLInputElement | null;
    if (target && 'value' in target && target.tagName === 'TEXTAREA') {
      // 조합 완료 후 다음 음절이 꼬이지 않도록 내부 버퍼만 정리
      queueMicrotask(() => {
        if (!isComposing && target.value.length > 0) {
          target.value = '';
        }
      });
    }
  };

  const handleTouchEnd = (e: TouchEvent): void => {
    if (e.touches.length > 0) return;
    const target = e.target as HTMLElement | null;
    if (!target) return;
    if (target.closest('#menu-bar, #icon-toolbar, #style-bar, #status-bar, button, input, select')) {
      return;
    }
    window.setTimeout(() => {
      focusImeForEditing();
    }, 30);
  };

  document.addEventListener('compositionstart', handleCompositionStart, true);
  document.addEventListener('compositionupdate', handleCompositionUpdate, true);
  document.addEventListener('compositionend', handleCompositionEnd, true);
  container.addEventListener('touchend', handleTouchEnd, { passive: true });

  return () => {
    document.removeEventListener('compositionstart', handleCompositionStart, true);
    document.removeEventListener('compositionupdate', handleCompositionUpdate, true);
    document.removeEventListener('compositionend', handleCompositionEnd, true);
    container.removeEventListener('touchend', handleTouchEnd);
  };
}
