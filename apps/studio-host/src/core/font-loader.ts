import { detectLocalFontEntries, ensureLocalFontsAvailable } from './local-fonts';
import { isAuthoringBlockedFontFamily } from './font-authoring-policy';
import { FONT_LIST, REGISTERED_FONTS } from './font-catalog';
import type { FontEntry } from './font-catalog';

export { REGISTERED_FONTS } from './font-catalog';
export type { CanvasKitBundledFontSource } from '@/upstream/core';

const CRITICAL_FONTS = new Set(['함초롬바탕', '함초롬돋움']);
const OS_FONT_CANDIDATES = [
  '맑은 고딕', 'Malgun Gothic', '바탕', 'Batang', '돋움', 'Dotum',
  '굴림', 'Gulim', '굴림체', 'GulimChe', '바탕체', 'BatangChe', '궁서', 'Gungsuh',
  'Apple SD Gothic Neo', 'AppleMyungjo', 'AppleGothic',
  'Noto Sans KR', 'Noto Serif KR',
];

let fontFaceRegistered = false;
let fallbackBrowserFontsChecked = false;
let lastSyncedFontCss = '';
const loadedFamilies = new Set<string>();
const fontBufferCache = new Map<string, Promise<ArrayBuffer | null>>();
const detectedOSFonts = new Set<string>();
let substituteFontStyle: HTMLStyleElement | null = null;

export function getDetectedOSFonts(): ReadonlySet<string> {
  return detectedOSFonts;
}

export function hasPendingWebFonts(docFonts?: string[]): boolean {
  const targetSet = buildTargetFontSet(docFonts);
  return FONT_LIST.some(
    (font) =>
      targetSet.has(font.name) &&
      !detectedOSFonts.has(font.name) &&
      !loadedFamilies.has(font.name),
  );
}

export async function loadWebFonts(
  docFonts?: string[],
  onProgress?: (loaded: number, total: number) => void,
): Promise<void> {
  const targetSet = buildTargetFontSet(docFonts);
  await hydrateDetectedFonts(targetSet);

  if (!fontFaceRegistered) {
    registerFontFaces();
    fontFaceRegistered = true;
  } else {
    syncRegisteredFontFaces();
  }

  const fileGroups = groupPendingFontsByFile(targetSet);
  const total = fileGroups.length;
  if (total === 0) return;

  let completed = 0;
  await Promise.all(
    fileGroups.map(async ([file, entries]) => {
      try {
        await loadFontGroup(file, entries);
      } finally {
        completed += 1;
        onProgress?.(completed, total);
      }
    }),
  );
}

async function hydrateDetectedFonts(targetFonts: Set<string>): Promise<void> {
  const localFontEntries = await detectLocalFontEntries().catch(() => []);
  for (const entry of localFontEntries) {
    if (entry.sourceKind !== 'system-installed') continue;
    if (isAuthoringBlockedFontFamily(entry.family)) continue;
    detectedOSFonts.add(entry.family);
  }

  const availableFonts = await ensureLocalFontsAvailable(
    Array.from(targetFonts).filter((family) => !isAuthoringBlockedFontFamily(family)),
  ).catch(() => new Set<string>());
  for (const family of availableFonts) {
    if (isAuthoringBlockedFontFamily(family)) continue;
    detectedOSFonts.add(family);
  }

  if (detectedOSFonts.size === 0 && !fallbackBrowserFontsChecked) {
    fallbackBrowserFontsChecked = true;
    detectFallbackBrowserFonts();
  }
}

function buildTargetFontSet(docFonts?: string[]): Set<string> {
  const targetSet = new Set(CRITICAL_FONTS);
  if (docFonts) {
    for (const font of docFonts) {
      if (font) targetSet.add(font);
    }
  }
  return targetSet;
}

function groupPendingFontsByFile(targetSet: Set<string>): Array<[string, FontEntry[]]> {
  const grouped = new Map<string, FontEntry[]>();
  for (const font of FONT_LIST) {
    if (!targetSet.has(font.name)) continue;
    if (detectedOSFonts.has(font.name) || loadedFamilies.has(font.name)) continue;
    const existing = grouped.get(font.file);
    if (existing) {
      existing.push(font);
    } else {
      grouped.set(font.file, [font]);
    }
  }
  return Array.from(grouped.entries());
}

function fetchFontBuffer(file: string): Promise<ArrayBuffer | null> {
  const cached = fontBufferCache.get(file);
  if (cached) return cached;
  if (typeof fetch !== 'function') {
    const empty = Promise.resolve(null);
    fontBufferCache.set(file, empty);
    return empty;
  }
  const request = fetch(file)
    .then(async (response) => {
      if (!response?.ok) return null;
      const buffer = await response.arrayBuffer();
      return buffer instanceof ArrayBuffer && buffer.byteLength > 0 ? buffer : null;
    })
    .catch(() => null);
  fontBufferCache.set(file, request);
  return request;
}

async function loadFontGroup(file: string, entries: FontEntry[]): Promise<void> {
  const sharedBuffer = await fetchFontBuffer(file);
  await Promise.all(
    entries.map(async (entry) => {
      const source: string | ArrayBuffer =
        sharedBuffer ?? `url("${entry.file}") format("${entry.format ?? 'woff2'}")`;
      const face = new FontFace(
        entry.name,
        source,
        entry.unicodeRange ? { unicodeRange: entry.unicodeRange } : undefined,
      );
      try {
        const loadedFace = await face.load();
        document.fonts.add(loadedFace);
        loadedFamilies.add(entry.name);
      } catch {
        return;
      }
    }),
  );
}

function detectFallbackBrowserFonts(): void {
  for (const name of OS_FONT_CANDIDATES) {
    try {
      if (document.fonts.check(`16px "${name}"`)) {
        detectedOSFonts.add(name);
      }
    } catch {
      continue;
    }
  }
}

function registerFontFaces(): void {
  substituteFontStyle = document.createElement('style');
  document.head.appendChild(substituteFontStyle);
  syncRegisteredFontFaces();
}

function syncRegisteredFontFaces(): void {
  if (!substituteFontStyle) return;

  const nextCss = FONT_LIST
    .filter((font) => !detectedOSFonts.has(font.name))
    .map((font) => {
      const unicodeRange = font.unicodeRange ? ` unicode-range: ${font.unicodeRange};` : '';
      return `@font-face { font-family: "${font.name}"; src: url("${font.file}") format("${font.format ?? 'woff2'}"); font-display: swap;${unicodeRange} }`;
    })
    .join('\n');
  if (nextCss === lastSyncedFontCss) return;
  lastSyncedFontCss = nextCss;
  substituteFontStyle.textContent = nextCss;
}
