/**
 * Read-aloud bar of the slide workspace: transport (previous slide / play-pause / stop / next slide), where we are,
 * the sentence being read, speed, "include notes" and (only when the device offers a choice) the voice.
 * Presentation only: it renders a `SpeechSessionState` and reports button presses; the session owns the behaviour.
 * The small DOM helpers (`icon`, `iconButton`, `span`, `labelled`, `rateOptions`) are exported for the sheet's bar.
 *
 * The bar is an in-flow row above the status bar (never over the canvas) and wraps on a phone; every control is at
 * least 40px high there. Icons are inline SVG so they look the same on every platform (no emoji glyphs).
 */
import { t } from '../../hop-i18n';
import { SPEECH_RATES, type SpeechSessionState } from '../model/speech-session';

export interface SpeechBarActions {
  prev(): void;
  next(): void;
  toggle(): void;
  stop(): void;
  setRate(rate: number): void;
  setIncludeNotes(include: boolean): void;
  setVoice(name: string | null): void;
}

export interface SpeechVoiceChoice {
  name: string;
  label: string;
}

export interface SpeechBar {
  element: HTMLElement;
  render(state: SpeechSessionState): void;
  /** the voices that match the UI language; the select is shown only when there is a real choice */
  setVoices(voices: readonly SpeechVoiceChoice[], selected: string | null): void;
  destroy(): void;
}

const SVG_NS = 'http://www.w3.org/2000/svg';
export type IconName = 'prev' | 'next' | 'play' | 'pause' | 'stop';
const ICON_PATHS: Record<IconName, string> = {
  prev: 'M6 5h2v14H6zM20 5v14L9 12z',
  next: 'M16 5h2v14h-2zM4 5l11 7L4 19z',
  play: 'M7 4.5v15l12-7.5z',
  pause: 'M6 4.5h4v15H6zM14 4.5h4v15h-4z',
  stop: 'M6 6h12v12H6z',
};

export function icon(name: IconName): SVGSVGElement {
  const svg = document.createElementNS(SVG_NS, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('width', '18');
  svg.setAttribute('height', '18');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('focusable', 'false');
  const path = document.createElementNS(SVG_NS, 'path');
  path.setAttribute('d', ICON_PATHS[name]);
  path.setAttribute('fill', 'currentColor');
  svg.append(path);
  return svg;
}

export function iconButton(name: IconName, label: string, onClick: () => void, action: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = 'hop-ssp-btn';
  b.dataset.sspAction = action;
  b.title = label;
  b.setAttribute('aria-label', label);
  b.append(icon(name));
  b.addEventListener('click', onClick);
  return b;
}

export function span(className: string): HTMLSpanElement {
  const s = document.createElement('span');
  s.className = className;
  return s;
}

export function labelled(text: string, control: HTMLElement, className = 'hop-ssp-field'): HTMLLabelElement {
  const label = document.createElement('label');
  label.className = className;
  const caption = span('hop-ssp-caption');
  caption.textContent = text;
  label.append(caption, control);
  return label;
}

const NOTICE_KEYS = {
  done: 'hop.slideSpeech.done',
  empty: 'hop.slideSpeech.empty',
  unsupported: 'hop.slideSpeech.unsupported',
  failed: 'hop.slideSpeech.failed',
} as const;

export function rateOptions(select: HTMLSelectElement, rate: number): void {
  const rates = SPEECH_RATES.includes(rate) ? SPEECH_RATES : [...SPEECH_RATES, rate].sort((a, b) => a - b);
  if (select.options.length !== rates.length || !rates.every((r, i) => select.options[i]?.value === String(r))) {
    select.replaceChildren(...rates.map((r) => {
      const o = document.createElement('option');
      o.value = String(r);
      o.textContent = `${r}x`;
      return o;
    }));
  }
  select.value = String(rate);
}

export function createSpeechBar(actions: SpeechBarActions): SpeechBar {
  const root = document.createElement('div');
  root.id = 'hop-slide-speech-bar';
  root.className = 'hop-ssp-bar';
  root.hidden = true;
  root.setAttribute('role', 'region');
  root.setAttribute('aria-label', t('hop.slideSpeech.barLabel'));
  // never let a key typed in the bar reach the deck shortcuts on `window`
  root.addEventListener('keydown', (e) => e.stopPropagation());

  const prev = iconButton('prev', t('hop.slideSpeech.prevSlide'), actions.prev, 'prev');
  const toggle = iconButton('play', t('hop.slideSpeech.play'), actions.toggle, 'toggle');
  const stop = iconButton('stop', t('hop.slideSpeech.stop'), actions.stop, 'stop');
  const next = iconButton('next', t('hop.slideSpeech.nextSlide'), actions.next, 'next');
  const transport = span('hop-ssp-transport');
  transport.append(prev, toggle, stop, next);

  const position = span('hop-ssp-position');
  const progress = span('hop-ssp-progress');
  const text = span('hop-ssp-text');
  const notice = span('hop-ssp-notice');
  notice.setAttribute('role', 'status');
  const info = span('hop-ssp-info');
  info.append(position, progress, text, notice);

  const rate = document.createElement('select');
  rate.className = 'hop-ssp-select';
  rate.addEventListener('change', () => actions.setRate(Number(rate.value)));
  const notesBox = document.createElement('input');
  notesBox.type = 'checkbox';
  notesBox.addEventListener('change', () => actions.setIncludeNotes(notesBox.checked));
  const voice = document.createElement('select');
  voice.className = 'hop-ssp-select';
  voice.addEventListener('change', () => actions.setVoice(voice.value === '' ? null : voice.value));
  const voiceField = labelled(t('hop.slideSpeech.voice'), voice);
  voiceField.hidden = true;
  const options = span('hop-ssp-options');
  options.append(
    labelled(t('hop.slideSpeech.speed'), rate),
    labelled(t('hop.slideSpeech.includeNotes'), notesBox, 'hop-ssp-field hop-ssp-check'),
    voiceField,
  );

  root.append(transport, info, options);

  const setToggleIcon = (playing: boolean) => {
    const label = playing ? t('hop.slideSpeech.pause') : t('hop.slideSpeech.play');
    toggle.title = label;
    toggle.setAttribute('aria-label', label);
    toggle.replaceChildren(icon(playing ? 'pause' : 'play'));
  };
  /** with nothing playing (a notice on display) the same button reads "Close" */
  const setStopLabel = (idle: boolean) => {
    const label = idle ? t('hop.common.close') : t('hop.slideSpeech.stop');
    stop.title = label;
    stop.setAttribute('aria-label', label);
  };

  return {
    element: root,
    render(state) {
      root.hidden = !state.visible;
      root.dataset.phase = state.phase;
      if (state.notice) root.dataset.notice = state.notice;
      else delete root.dataset.notice;
      if (!state.visible) return;
      setToggleIcon(state.phase === 'playing');
      setStopLabel(state.phase === 'idle');
      prev.disabled = state.slideIndex <= 0;
      next.disabled = state.slideIndex >= state.slideCount - 1;
      position.textContent = t('hop.slideSpeech.position', { index: state.slideIndex + 1, total: state.slideCount });
      const reading = state.phase !== 'idle' && state.segmentCount > 0;
      progress.textContent = reading ? t('hop.slideSpeech.progress', { current: Math.min(state.segmentIndex + 1, state.segmentCount), total: state.segmentCount }) : '';
      text.textContent = reading ? state.text : '';
      text.title = reading ? state.text : '';
      notice.textContent = state.notice ? t(NOTICE_KEYS[state.notice]) : '';
      rateOptions(rate, state.rate);
      notesBox.checked = state.includeNotes;
    },
    setVoices(voices, selected) {
      voiceField.hidden = voices.length < 2;
      const auto = document.createElement('option');
      auto.value = '';
      auto.textContent = t('hop.slideSpeech.defaultVoice');
      voice.replaceChildren(auto, ...voices.map((v) => {
        const o = document.createElement('option');
        o.value = v.name;
        o.textContent = v.label;
        return o;
      }));
      voice.value = selected !== null && voices.some((v) => v.name === selected) ? selected : '';
    },
    destroy() {
      root.remove();
    },
  };
}
