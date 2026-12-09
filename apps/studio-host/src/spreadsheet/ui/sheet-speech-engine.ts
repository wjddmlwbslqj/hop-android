/**
 * The speech engine of the sheet reader, created on first use. Nothing is probed (no `speechSynthesis` / Android
 * bridge lookup) until somebody presses "read aloud", and the engine is re-configured (UI language, chosen voice)
 * every time it is asked to speak. Web Speech and the Android native bridge both sit behind
 * `host/bridges/speech-engine.ts`; this adapter only makes that engine lazy and feeds the voice list to the bar.
 */
import {
  createSpeechEngine, speechLangTag,
  type SpeechEngine, type SpeechEnvironment,
} from '../../host/bridges/speech-engine';
import type { SessionEngine } from '../../presentation/model/speech-session';
import type { SheetSpeechVoiceChoice } from './sheet-speech-bar';

export interface LazySpeechEngineOptions {
  environment(): SpeechEnvironment;
  locale(): string;
  voiceName(): string | null;
  /** the voices that match the UI language changed (also published right before a reading starts) */
  onVoices(voices: SheetSpeechVoiceChoice[]): void;
}

export interface LazySpeechEngine {
  /** the engine as the session sees it: `available` / `speak` create the real engine on demand, `cancel` never does */
  session: SessionEngine;
  /** the user picked another voice; the sentence being read keeps its voice, the next one uses the new choice */
  setVoice(name: string | null): void;
  destroy(): void;
}

export function createLazySpeechEngine(options: LazySpeechEngineOptions): LazySpeechEngine {
  let engine: SpeechEngine | null = null;
  let unsubscribeVoices: (() => void) | null = null;

  const publishVoices = () => {
    if (engine) options.onVoices(engine.listVoices().map((voice) => ({ name: voice.name, label: voice.name })));
  };

  const ensure = (): SpeechEngine => {
    const config = { lang: speechLangTag(options.locale()), voiceName: options.voiceName() };
    if (!engine) {
      engine = createSpeechEngine(options.environment(), config);
      unsubscribeVoices = engine.onVoicesChanged(publishVoices);
    }
    engine.configure(config);
    return engine;
  };

  return {
    session: {
      get available() {
        const ready = ensure();
        publishVoices();
        return ready.available;
      },
      speak: (text, speakOptions, handlers) => ensure().speak(text, speakOptions, handlers),
      cancel: () => engine?.cancel(),
    },
    setVoice: (name) => engine?.configure({ voiceName: name }),
    destroy() {
      unsubscribeVoices?.();
      engine?.destroy();
      unsubscribeVoices = null;
      engine = null;
    },
  };
}
