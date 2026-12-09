/**
 * Font choices of the slide font picker (pure; the DOM lives in `ui/slide-font-picker.ts`).
 *
 * Groups, in this order (empty ones are dropped):
 *   theme        the theme heading / body fonts ("Theme heading", "Theme body": they apply the theme's current font)
 *   deck         families already used by the deck
 *   recommended  a short curated list (Korean text faces first)
 *   all          every font HOP registers (`REGISTERED_FONTS`) plus the system fonts the app detected
 *
 * Fonts the authoring policy blocks never appear and typed names are run through `sanitizeAuthoringFontFamily`.
 */
import { isAuthoringBlockedFontFamily, sanitizeAuthoringFontFamily } from '../../core/font-authoring-policy';
import type { PresentationDeck } from './slide-model';

export const THEME_HEADING_VALUE = 'theme:heading';
export const THEME_BODY_VALUE = 'theme:body';

export type FontGroupId = 'theme' | 'deck' | 'recommended' | 'all';

export interface FontOption {
  /** what `onPick` receives: a family name, or one of the theme values */
  value: string;
  /** the family the option stands for (the theme options resolve to the theme's font) */
  family: string;
  theme?: 'heading' | 'body';
}

export interface FontGroup {
  id: FontGroupId;
  options: FontOption[];
}

/** Faces a Korean slide deck usually wants, in display order; only the ones the app can show are offered. */
export const RECOMMENDED_FONTS: readonly string[] = [
  '맑은 고딕', 'Pretendard', '나눔고딕', 'Noto Sans KR', '함초롬돋움', '고운돋움', '돋움', '굴림',
  '나눔명조', 'Noto Serif KR', '함초롬바탕', '고운바탕', '바탕', '궁서',
  'D2Coding', 'Arial', 'Calibri', 'Times New Roman',
];

/** Names every office suite knows; offered even when HOP does not ship the face (the browser falls back). */
const UNIVERSAL_FONTS: ReadonlySet<string> = new Set(['Arial', 'Calibri', 'Times New Roman', '맑은 고딕', '바탕', '돋움', '굴림', '궁서']);

export interface FontGroupInput {
  theme: { headingFont: string; bodyFont: string };
  deckFamilies: readonly string[];
  /** `REGISTERED_FONTS` */
  registered: Iterable<string>;
  /** system fonts found by the font loader */
  detected?: Iterable<string>;
}

/** Lower-case key without spaces / punctuation: "Noto Sans KR" matches "notosanskr" and "noto sans". */
export function normalizeFontKey(name: string): string {
  return name.normalize('NFKC').toLowerCase().replace(/[\s_\-.,'"]+/g, '');
}

function clean(name: unknown): string {
  return typeof name === 'string' ? name.trim().replace(/\s+/g, ' ') : '';
}

function familyOption(family: string): FontOption {
  return { value: family, family };
}

/** Every family used by a run in the deck, in first-use order. */
export function collectDeckFontFamilies(deck: Pick<PresentationDeck, 'slides'>): string[] {
  const seen = new Set<string>();
  for (const slide of deck.slides) {
    for (const el of slide.elements) {
      if (el.kind !== 'text' && el.kind !== 'shape') continue;
      for (const p of el.paragraphs) {
        for (const r of p.runs) {
          const family = clean(r.fontFamily);
          if (family) seen.add(family);
        }
      }
    }
  }
  return [...seen];
}

export function buildFontGroups(input: FontGroupInput): FontGroup[] {
  const used = new Set<string>();
  const take = (names: Iterable<string>, allow?: (name: string) => boolean): FontOption[] => {
    const out: FontOption[] = [];
    for (const raw of names) {
      const name = clean(raw);
      const key = normalizeFontKey(name);
      if (!name || used.has(key) || isAuthoringBlockedFontFamily(name) || (allow && !allow(name))) continue;
      used.add(key);
      out.push(familyOption(name));
    }
    return out;
  };
  const registered = new Set(Array.from(input.registered, clean));
  const detected = new Set(Array.from(input.detected ?? [], clean));
  const known = (name: string): boolean => registered.has(name) || detected.has(name) || UNIVERSAL_FONTS.has(name);

  const themeOptions: FontOption[] = [];
  const heading = clean(input.theme.headingFont);
  const body = clean(input.theme.bodyFont);
  if (heading) themeOptions.push({ value: THEME_HEADING_VALUE, family: heading, theme: 'heading' });
  if (body) themeOptions.push({ value: THEME_BODY_VALUE, family: body, theme: 'body' });

  const deck = take(input.deckFamilies);
  const recommended = take(RECOMMENDED_FONTS, known);
  const all = take([...registered, ...detected].sort((a, b) => a.localeCompare(b, 'ko')));
  const groups: FontGroup[] = [
    { id: 'theme', options: themeOptions },
    { id: 'deck', options: deck },
    { id: 'recommended', options: recommended },
    { id: 'all', options: all },
  ];
  return groups.filter((g) => g.options.length > 0);
}

/** Groups narrowed to the options whose name contains every word of the query (case, spaces and width ignored). */
export function filterFontGroups(groups: readonly FontGroup[], query: string): FontGroup[] {
  const words = query.normalize('NFKC').toLowerCase().split(/\s+/).map(normalizeFontKey).filter(Boolean);
  if (words.length === 0) return groups.map((g) => ({ ...g, options: [...g.options] }));
  const matches = (o: FontOption): boolean => {
    const key = normalizeFontKey(o.family);
    return words.every((w) => key.includes(w));
  };
  return groups.map((g) => ({ ...g, options: g.options.filter(matches) })).filter((g) => g.options.length > 0);
}

/**
 * "Use <typed name>" row: the typed family when it is not already one of the options (the user may type any installed
 * font). Blocked names resolve to the policy's fallback; null for empty / absurd input or when an option has that name.
 */
export function customFontOption(query: string, groups: readonly FontGroup[]): FontOption | null {
  const typed = clean(query);
  if (typed === '' || typed.length > 80 || /[\u0000-\u001f"\\;{}<>]/.test(typed)) return null;
  const family = sanitizeAuthoringFontFamily(typed);
  const key = normalizeFontKey(family);
  const exists = groups.some((g) => g.options.some((o) => normalizeFontKey(o.family) === key && !o.theme));
  return exists ? null : familyOption(family);
}

/** The family a picker value stands for ("theme:heading" -> the theme's heading font). */
export function resolveFontValue(value: string, theme: { headingFont: string; bodyFont: string }): string {
  if (value === THEME_HEADING_VALUE) return clean(theme.headingFont);
  if (value === THEME_BODY_VALUE) return clean(theme.bodyFont);
  return sanitizeAuthoringFontFamily(clean(value));
}
