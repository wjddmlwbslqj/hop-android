import {
  defaultShortcuts as upstreamDefaultShortcuts,
} from '@/upstream/shortcuts';
import type { ShortcutDef } from '@/upstream/shortcuts';
import { detectDesktopPlatform, hasPrimaryModifier } from '../core/platform';

export type { ShortcutDef };

// 한글 두벌식/IME에서 Ctrl/Alt 조합 시 e.key가 영문 대신 한글 자모로 들어오는 경우를 보완하는 매핑
const HANGUL_TO_LATIN_KEY: Record<string, string> = {
  'ㅁ': 'a',
  'ㅠ': 'b',
  'ㅊ': 'c',
  'ㅇ': 'd',
  'ㄷ': 'e',
  'ㄹ': 'f',
  'ㅎ': 'g',
  'ㅗ': 'h',
  'ㅑ': 'i',
  'ㅓ': 'j',
  'ㅏ': 'k',
  'ㅣ': 'l',
  'ㅡ': 'm',
  'ㅜ': 'n',
  'ㅐ': 'o',
  'ㅔ': 'p',
  'ㅂ': 'q',
  'ㄱ': 'r',
  'ㄴ': 's',
  'ㅅ': 't',
  'ㅕ': 'u',
  'ㅍ': 'v',
  'ㅈ': 'w',
  'ㅌ': 'x',
  'ㅛ': 'y',
  'ㅋ': 'z',
};

const hopShortcuts: [ShortcutDef, string][] = [
  [{ key: 'n', ctrl: true, shift: true }, 'file:new-window'],
  [{ key: 'o', ctrl: true, alt: true }, 'file:open-recent'],
  [{ key: 'd', code: 'KeyD', ctrl: true, alt: true }, 'file:open-drive'],
  [{ key: 'ㅇ', code: 'KeyD', ctrl: true, alt: true }, 'file:open-drive'],
  // 한글 편집 / 한컴 스타일 단축키 보강
  [{ key: 'n', alt: true }, 'file:new-doc'],
  [{ key: 'g', alt: true }, 'edit:goto'],
  [{ key: 'l', alt: true }, 'format:char-shape'],
  [{ key: 't', alt: true }, 'format:para-shape'],
  [{ key: 'F6' }, 'format:style-dialog'],
  [{ key: 'F7' }, 'file:page-setup'],
  [{ key: 'F10', alt: true }, 'insert:symbols'],
  // 명령 검색(Tell Me) 및 서식 단축키
  [{ key: 'k', code: 'KeyK', ctrl: true }, 'tools:tell-me'],
  [{ key: 'ㅏ', code: 'KeyK', ctrl: true }, 'tools:tell-me'],
  [{ key: 'q', code: 'KeyQ', alt: true }, 'tools:tell-me'],
  [{ key: 'ㅂ', code: 'KeyQ', alt: true }, 'tools:tell-me'],
  [{ key: 'F3', shift: true }, 'format:change-case'],
  [{ key: '>', ctrl: true, shift: true }, 'format:grow-font'],
  [{ key: '.', code: 'Period', ctrl: true, shift: true }, 'format:grow-font'],
  [{ key: '<', ctrl: true, shift: true }, 'format:shrink-font'],
  [{ key: ',', code: 'Comma', ctrl: true, shift: true }, 'format:shrink-font'],
  // 프레젠테이션 & 스프레드시트
  [{ key: 'F5', shift: true }, 'view:slideshow'],
  [{ key: 'g', code: 'KeyG', alt: true, shift: true }, 'view:spreadsheet'],
  [{ key: 'ㅎ', code: 'KeyG', alt: true, shift: true }, 'view:spreadsheet'],
  [{ key: 'p', code: 'KeyP', alt: true, shift: true }, 'view:presentation'],
  [{ key: 'ㅔ', code: 'KeyP', alt: true, shift: true }, 'view:presentation'],
];

const hopShortcutKeys = new Set(hopShortcuts.map(([shortcut]) => shortcutKey(shortcut)));

export const defaultShortcuts: [ShortcutDef, string][] = [
  ...hopShortcuts,
  ...upstreamDefaultShortcuts.filter(([shortcut]) => !hopShortcutKeys.has(shortcutKey(shortcut))),
];

export function normalizeHangulKey(key: string): string {
  const lower = key.toLowerCase();
  return HANGUL_TO_LATIN_KEY[lower] ?? lower;
}

export function matchShortcut(
  event: Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>,
  shortcuts: [ShortcutDef, string][],
): string | null {
  const primaryModifier = hasPrimaryModifier(event);
  const anyPrimaryModifier = event.ctrlKey || event.metaKey;
  const platform = detectDesktopPlatform() === 'macos' ? 'mac' : 'other';
  const rawLower = event.key.toLowerCase();
  const normalizedKey = normalizeHangulKey(event.key);
  const eventCode = event.code.toLowerCase();

  for (const [def, commandId] of shortcuts) {
    if (def.platform && def.platform !== platform) continue;
    if (def.ctrl ? !primaryModifier : anyPrimaryModifier) continue;
    if ((def.shift ?? false) !== event.shiftKey) continue;
    if ((def.alt ?? false) !== event.altKey) continue;
    if (rawLower === def.key.toLowerCase() || normalizedKey === def.key.toLowerCase()) {
      return commandId;
    }
    if (def.code && eventCode === def.code.toLowerCase()) return commandId;
  }

  return null;
}

const NO_DOCUMENT_SHORTCUT_COMMANDS = new Set([
  'file:new-doc',
  'file:new-window',
  'file:open',
  'file:open-recent',
  'file:open-drive',
  'file:save',
  'file:save-as',
  'file:print',
  'tools:tell-me',
  'view:spreadsheet',
  'file:new-spreadsheet',
  'view:presentation',
  'file:new-presentation',
]);

export function matchGlobalShortcut(
  event: Pick<KeyboardEvent, 'key' | 'code' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>,
  isEditorActive: boolean,
): string | null {
  const hasModifier = event.ctrlKey || event.metaKey || event.altKey;
  const isFunctionKey = /^F([1-9]|1[0-2])$/i.test(event.key);
  if (!hasModifier && !isFunctionKey) return null;

  const commandId = matchShortcut(event, defaultShortcuts);
  if (!commandId) return null;
  if (!isEditorActive && !NO_DOCUMENT_SHORTCUT_COMMANDS.has(commandId)) return null;
  return commandId;
}

function shortcutKey(shortcut: ShortcutDef): string {
  return [
    shortcut.key.toLowerCase(),
    shortcut.code?.toLowerCase() ?? '',
    shortcut.ctrl ? 'ctrl' : '',
    shortcut.shift ? 'shift' : '',
    shortcut.alt ? 'alt' : '',
    shortcut.platform ?? '',
  ].join(':');
}
