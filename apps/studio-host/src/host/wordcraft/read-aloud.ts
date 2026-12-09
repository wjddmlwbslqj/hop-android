import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import {
  speakTextOnAndroid,
  stopSpeakingOnAndroid,
  subscribeAndroidTtsDone,
} from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { emitToolCommand, toolCanExecute } from '../bridges/tools-router';
import {
  extractDocumentSentences,
  type ReadAloudSentence,
  type ReadAloudWasmLike,
} from './read-aloud-core';

export const READ_ALOUD_TOGGLE_EVENT = 'hop-read-aloud-toggle';

export const readAloudCommand: CommandDef = {
  id: 'tools:read-aloud',
  label: t('hop.readAloud.title'),
  canExecute: (ctx) => toolCanExecute(ctx.hasDocument),
  execute(services) {
    emitToolCommand(services.eventBus, 'tools:read-aloud', READ_ALOUD_TOGGLE_EVENT);
  },
};

export interface ReadAloudWasmBridge extends ReadAloudWasmLike {
  getPageOfPosition?(sec: number, para: number): { ok?: boolean; page?: number };
}

export interface ReadAloudOptions {
  wasm: ReadAloudWasmBridge;
  eventBus: EventBus;
  getInputHandler?: () => {
    cursor?: {
      clearSelection?(): void;
      moveTo?(pos: { sectionIndex: number; paragraphIndex: number; charOffset: number }): void;
    };
    updateCaret?(): void;
  } | null;
  getCanvasView?: () => { gotoPage?(page: number): boolean } | null;
  studioRoot?: HTMLElement | null;
}

export interface ReadAloudController {
  element: HTMLElement;
  isActive(): boolean;
  start(): void;
  stop(): void;
  step(delta: -1 | 1): void;
  togglePause(): void;
  destroy(): void;
}

export function mountReadAloud(options: ReadAloudOptions): ReadAloudController {
  const { wasm, eventBus } = options;
  const studioRoot = options.studioRoot ?? document.getElementById('studio-root');

  const bar = document.createElement('div');
  bar.id = 'hop-read-aloud-bar';
  bar.className = 'hop-read-aloud-bar';
  bar.setAttribute('role', 'region');
  bar.setAttribute('aria-label', t('hop.readAloud.title'));
  bar.hidden = true;

  const prevBtn = document.createElement('button');
  prevBtn.type = 'button';
  prevBtn.className = 'hop-ra-btn';
  prevBtn.textContent = '⏮';
  prevBtn.title = t('hop.readAloud.previous');
  prevBtn.setAttribute('aria-label', t('hop.readAloud.previous'));

  const playPauseBtn = document.createElement('button');
  playPauseBtn.type = 'button';
  playPauseBtn.className = 'hop-ra-btn is-primary';
  playPauseBtn.textContent = '⏸';
  playPauseBtn.title = t('hop.readAloud.playPause');
  playPauseBtn.setAttribute('aria-label', t('hop.readAloud.playPause'));

  const nextBtn = document.createElement('button');
  nextBtn.type = 'button';
  nextBtn.className = 'hop-ra-btn';
  nextBtn.textContent = '⏭';
  nextBtn.title = t('hop.readAloud.next');
  nextBtn.setAttribute('aria-label', t('hop.readAloud.next'));

  const statusSpan = document.createElement('span');
  statusSpan.className = 'hop-ra-status';

  const rateSelect = document.createElement('select');
  rateSelect.className = 'hop-ra-rate';
  rateSelect.setAttribute('aria-label', t('hop.readAloud.speed'));
  for (const r of [0.75, 1, 1.25, 1.5, 1.75, 2]) {
    const opt = document.createElement('option');
    opt.value = String(r);
    opt.textContent = `${r}x`;
    rateSelect.appendChild(opt);
  }
  rateSelect.value = '1';

  const voiceSelect = document.createElement('select');
  voiceSelect.className = 'hop-ra-voice';
  voiceSelect.setAttribute('aria-label', t('hop.readAloud.voice'));
  voiceSelect.hidden = true;

  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'hop-ra-btn';
  closeBtn.textContent = '✕';
  closeBtn.title = t('hop.wordCount.close');
  closeBtn.setAttribute('aria-label', t('hop.wordCount.close'));

  bar.append(prevBtn, playPauseBtn, nextBtn, statusSpan, rateSelect, voiceSelect, closeBtn);
  studioRoot?.appendChild(bar);

  let active = false;
  let paused = false;
  let rate = 1;
  let index = 0;
  let sentences: ReadAloudSentence[] = [];
  let token = 0;

  const syncVoices = () => {
    const synth = typeof window !== 'undefined' ? window.speechSynthesis : undefined;
    const voices = synth?.getVoices?.() ?? [];
    if (voices.length === 0 || detectDesktopPlatform() === 'android') {
      voiceSelect.hidden = true;
      return;
    }
    const prev = voiceSelect.value;
    voiceSelect.replaceChildren();
    const defOpt = document.createElement('option');
    defOpt.value = '';
    defOpt.textContent = t('hop.readAloud.defaultVoice');
    voiceSelect.appendChild(defOpt);
    for (const v of voices) {
      const opt = document.createElement('option');
      opt.value = v.name;
      opt.textContent = `${v.name} (${v.lang})`;
      voiceSelect.appendChild(opt);
    }
    if (prev) voiceSelect.value = prev;
    voiceSelect.hidden = false;
  };

  const stopSpeechEngine = () => {
    token += 1;
    if (detectDesktopPlatform() === 'android') {
      stopSpeakingOnAndroid();
    }
    try {
      window.speechSynthesis?.cancel?.();
    } catch {
      // Ignore Web Speech errors in headless environments.
    }
  };

  const updateBarUi = () => {
    bar.hidden = !active;
    if (!active) return;
    playPauseBtn.textContent = paused ? '▶' : '⏸';
    const current = sentences[index];
    const preview = current
      ? (current.text.length > 48 ? `${current.text.slice(0, 48)}…` : current.text)
      : '';
    statusSpan.textContent = current
      ? `${index + 1} / ${sentences.length} · ${preview}`
      : '';
  };

  const revealSentence = (s: ReadAloudSentence) => {
    const ih = options.getInputHandler?.();
    ih?.cursor?.clearSelection?.();
    ih?.cursor?.moveTo?.({
      sectionIndex: s.sectionIndex,
      paragraphIndex: s.paragraphIndex,
      charOffset: 0,
    });
    ih?.updateCaret?.();
    const pageRes = wasm.getPageOfPosition?.(s.sectionIndex, s.paragraphIndex);
    if (pageRes?.ok && typeof pageRes.page === 'number') {
      options.getCanvasView?.()?.gotoPage?.(pageRes.page);
    }
  };

  const speakCurrent = () => {
    if (!active || paused) return;
    const current = sentences[index];
    if (!current) {
      stop();
      return;
    }
    revealSentence(current);
    updateBarUi();

    const myToken = ++token;
    if (detectDesktopPlatform() === 'android' && speakTextOnAndroid(current.text, rate)) {
      return;
    }

    const synth = typeof window !== 'undefined' ? window.speechSynthesis : undefined;
    const Utterance = typeof window !== 'undefined'
      ? (window as unknown as { SpeechSynthesisUtterance?: typeof SpeechSynthesisUtterance }).SpeechSynthesisUtterance
      : undefined;
    if (synth && Utterance) {
      try {
        synth.cancel();
        const utt = new Utterance(current.text);
        utt.rate = rate;
        const chosenVoice = voiceSelect.value;
        if (chosenVoice) {
          const match = synth.getVoices?.().find((v) => v.name === chosenVoice);
          if (match) utt.voice = match;
        }
        utt.onend = () => {
          if (myToken !== token || !active || paused) return;
          if (index + 1 < sentences.length) {
            index += 1;
            speakCurrent();
          } else {
            stop();
          }
        };
        synth.speak(utt);
        return;
      } catch {
        // Fall through to silent state if browser blocks speechSynthesis.
      }
    }
  };

  const start = () => {
    sentences = extractDocumentSentences(wasm);
    if (sentences.length === 0) {
      showToast({ message: t('hop.readAloud.nothingToRead'), durationMs: 2200 });
      return;
    }
    syncVoices();
    active = true;
    paused = false;
    index = 0;
    speakCurrent();
    updateBarUi();
  };

  const stop = () => {
    if (!active) return;
    active = false;
    paused = false;
    stopSpeechEngine();
    updateBarUi();
  };

  const step = (delta: -1 | 1) => {
    if (!active || sentences.length === 0) return;
    const next = Math.max(0, Math.min(sentences.length - 1, index + delta));
    index = next;
    if (paused) {
      revealSentence(sentences[index]);
      updateBarUi();
    } else {
      speakCurrent();
    }
  };

  const togglePause = () => {
    if (!active) return;
    paused = !paused;
    if (paused) {
      stopSpeechEngine();
      updateBarUi();
    } else {
      speakCurrent();
    }
  };

  prevBtn.addEventListener('click', () => step(-1));
  nextBtn.addEventListener('click', () => step(1));
  playPauseBtn.addEventListener('click', togglePause);
  closeBtn.addEventListener('click', stop);
  rateSelect.addEventListener('change', () => {
    const parsed = Number.parseFloat(rateSelect.value);
    if (Number.isFinite(parsed) && parsed > 0) {
      rate = parsed;
      if (active && !paused) speakCurrent();
    }
  });
  voiceSelect.addEventListener('change', () => {
    if (active && !paused) speakCurrent();
  });

  const unsubs = [
    eventBus.on(READ_ALOUD_TOGGLE_EVENT, () => {
      if (active) stop();
      else start();
    }),
    eventBus.on('document-swapped', stop),
    subscribeAndroidTtsDone(() => {
      if (!active || paused) return;
      if (index + 1 < sentences.length) {
        index += 1;
        speakCurrent();
      } else {
        stop();
      }
    }),
  ];

  return {
    element: bar,
    isActive: () => active,
    start,
    stop,
    step,
    togglePause,
    destroy() {
      stop();
      for (const unsub of unsubs) unsub?.();
      bar.remove();
    },
  };
}
