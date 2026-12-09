/**
 * "Open Tell Me" requests from UI that has no event bus (the sheet and slide ribbons): a window event, so those
 * modules stay free of the command layer. `mountTellMe` listens for it.
 */
import { matchGlobalShortcut } from '../../command/shortcut-map';

export const TELL_ME_REQUEST_EVENT = 'hop-tell-me-request';

export function requestTellMe(target: Pick<EventTarget, 'dispatchEvent'> = window): void {
  target.dispatchEvent(new CustomEvent(TELL_ME_REQUEST_EVENT));
}

type KeyLike = Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>;

/**
 * True for the Tell Me chord (Ctrl/Cmd+K, Alt+Q, Korean-layout variants included), judged by the one shortcut table the
 * global listener uses. Text fields that swallow their keys call it to let this single chord through: it is no
 * text-editing key and the palette must stay reachable from a cell editor.
 */
export function isTellMeShortcut(event: KeyLike): boolean {
  return matchGlobalShortcut(event, false) === 'tools:tell-me';
}
