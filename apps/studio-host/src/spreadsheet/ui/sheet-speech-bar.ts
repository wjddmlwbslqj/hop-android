/**
 * Read-aloud bar of the sheet workspace: transport (previous row / play-pause / stop / next row), where we are, the
 * sentence being read, the range (selection or whole sheet), speed, "keep reading when the selection changes" and
 * (only when the device offers a choice) the voice. Presentation only: it renders a `SheetSpeechState` and reports
 * button presses; the session owns the behaviour. Same look as the slide bar (`hop-ssp-*`), in the sheet accent.
 *
 * The bar is an in-flow row above the sheet tabs (never over the grid) and wraps on a phone.
 */
import { t } from '../../hop-i18n';
import { icon, iconButton, labelled, rateOptions, span } from '../../presentation/ui/slide-speech-bar';
import type { SheetSpeechScope } from '../speech/sheet-speech-source';
import type { SheetSpeechState } from '../speech/sheet-speech-session';

export interface SheetSpeechBarActions {
  prev(): void;
  next(): void;
  toggle(): void;
  stop(): void;
  setRate(rate: number): void;
  setScope(scope: SheetSpeechScope): void;
  setKeepOnSelect(keep: boolean): void;
  setVoice(name: string | null): void;
}

export interface SheetSpeechVoiceChoice {
  name: string;
  label: string;
}

export interface SheetSpeechBar {
  element: HTMLElement;
  render(state: SheetSpeechState): void;
  /** the voices that match the UI language; the select is shown only when there is a real choice */
  setVoices(voices: readonly SheetSpeechVoiceChoice[], selected: string | null): void;
  destroy(): void;
}

const NOTICE_KEYS = {
  done: 'hop.sheetInsights.done',
  empty: 'hop.sheetInsights.empty',
  unsupported: 'hop.sheetInsights.unsupported',
  failed: 'hop.sheetInsights.failed',
} as const;

function option(value: string, label: string): HTMLOptionElement {
  const node = document.createElement('option');
  node.value = value;
  node.textContent = label;
  return node;
}

interface BarOptions {
  element: HTMLElement;
  scope: HTMLSelectElement;
  rate: HTMLSelectElement;
  keep: HTMLInputElement;
  voice: HTMLSelectElement;
  voiceField: HTMLElement;
}

function select(control: string): HTMLSelectElement {
  const node = document.createElement('select');
  node.className = 'hop-ssp-select';
  node.dataset.sspControl = control;
  return node;
}

/** Range, speed, "keep reading" and (only when there is a choice) the voice. */
function buildOptions(actions: SheetSpeechBarActions): BarOptions {
  const scope = select('scope');
  scope.append(option('selection', t('hop.sheetInsights.scopeSelection')), option('sheet', t('hop.sheetInsights.scopeSheet')));
  scope.addEventListener('change', () => actions.setScope(scope.value === 'sheet' ? 'sheet' : 'selection'));
  const rate = select('rate');
  rate.addEventListener('change', () => actions.setRate(Number(rate.value)));
  const keep = document.createElement('input');
  keep.type = 'checkbox';
  keep.dataset.sspControl = 'keep';
  keep.addEventListener('change', () => actions.setKeepOnSelect(keep.checked));
  const voice = select('voice');
  voice.addEventListener('change', () => actions.setVoice(voice.value === '' ? null : voice.value));
  const voiceField = labelled(t('hop.sheetInsights.voice'), voice);
  voiceField.hidden = true;
  const element = span('hop-ssp-options');
  element.append(
    labelled(t('hop.sheetInsights.scope'), scope),
    labelled(t('hop.sheetInsights.speed'), rate),
    labelled(t('hop.sheetInsights.keepOnSelect'), keep, 'hop-ssp-field hop-ssp-check'),
    voiceField,
  );
  return { element, scope, rate, keep, voice, voiceField };
}

export function createSheetSpeechBar(actions: SheetSpeechBarActions): SheetSpeechBar {
  const root = document.createElement('div');
  root.id = 'hop-sheet-speech-bar';
  root.className = 'hop-ssp-bar hop-shsp-bar';
  root.hidden = true;
  root.setAttribute('role', 'region');
  root.setAttribute('aria-label', t('hop.sheetInsights.barLabel'));

  const prev = iconButton('prev', t('hop.sheetInsights.prevRow'), actions.prev, 'prev');
  const toggle = iconButton('play', t('hop.sheetInsights.play'), actions.toggle, 'toggle');
  const stop = iconButton('stop', t('hop.sheetInsights.stop'), actions.stop, 'stop');
  const next = iconButton('next', t('hop.sheetInsights.nextRow'), actions.next, 'next');
  const transport = span('hop-ssp-transport');
  transport.append(prev, toggle, stop, next);

  const position = span('hop-ssp-position');
  const progress = span('hop-ssp-progress');
  const text = span('hop-ssp-text');
  const notice = span('hop-ssp-notice');
  notice.setAttribute('role', 'status');
  const info = span('hop-ssp-info');
  info.append(position, progress, text, notice);

  const options = buildOptions(actions);
  root.append(transport, info, options.element);

  const setToggleIcon = (playing: boolean) => {
    const label = playing ? t('hop.sheetInsights.pause') : t('hop.sheetInsights.play');
    toggle.title = label;
    toggle.setAttribute('aria-label', label);
    toggle.replaceChildren(icon(playing ? 'pause' : 'play'));
  };
  /** with nothing playing (a notice on display) the same button reads "Close" */
  const setStopLabel = (idle: boolean) => {
    const label = idle ? t('hop.common.close') : t('hop.sheetInsights.stop');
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
      const idle = state.phase === 'idle';
      setToggleIcon(state.phase === 'playing');
      setStopLabel(idle);
      prev.disabled = idle || state.index <= 0;
      next.disabled = idle || state.index >= state.count - 1;
      position.textContent = state.target ? t('hop.sheetView.speechRow', { row: state.target.row + 1 }) : '';
      progress.textContent = !idle && state.count > 0 ? t('hop.sheetInsights.progress', { current: Math.min(state.index + 1, state.count), total: state.count }) : '';
      text.textContent = idle ? '' : state.text;
      text.title = idle ? '' : state.text;
      notice.textContent = state.notice ? t(NOTICE_KEYS[state.notice]) : '';
      options.scope.value = state.scope;
      rateOptions(options.rate, state.rate);
      options.keep.checked = state.keepOnSelect;
    },
    setVoices(voices, selected) {
      options.voiceField.hidden = voices.length < 2;
      options.voice.replaceChildren(option('', t('hop.sheetInsights.defaultVoice')), ...voices.map((v) => option(v.name, v.label)));
      options.voice.value = selected !== null && voices.some((v) => v.name === selected) ? selected : '';
    },
    destroy() {
      root.remove();
    },
  };
}
