import { attr, childElements, childPath, firstChild, type XmlElement } from '../xml';

interface ThemeFontSet {
  latin: string;
  eastAsia: string;
  scripts: Map<string, string>;
}

/** Major/minor font schemes from `word/theme/theme1.xml`. */
export class ThemeFonts {
  private constructor(private readonly major: ThemeFontSet, private readonly minor: ThemeFontSet) {}

  static fromXml(theme: XmlElement | null): ThemeFonts {
    const scheme = theme ? childPath(theme, 'a:themeElements', 'a:fontScheme') : null;
    return new ThemeFonts(readFontSet(firstChild(scheme, 'a:majorFont')), readFontSet(firstChild(scheme, 'a:minorFont')));
  }

  /**
   * Resolves an `asciiTheme`/`eastAsiaTheme` value such as 'minorHAnsi' or
   * 'majorEastAsia'. `eastAsiaLang` picks the script font when the scheme's
   * generic East Asian font is empty (common in Western templates).
   */
  resolve(themeRef: string, eastAsiaLang: string | undefined): string | null {
    const set = themeRef.startsWith('major') ? this.major : this.minor;
    if (!/EastAsia$/.test(themeRef)) return set.latin || null;
    if (set.eastAsia) return set.eastAsia;
    return set.scripts.get(scriptForLang(eastAsiaLang)) ?? null;
  }
}

function readFontSet(font: XmlElement | null): ThemeFontSet {
  const scripts = new Map<string, string>();
  for (const entry of font ? childElements(font, 'a:font') : []) {
    const script = attr(entry, 'script');
    const typeface = attr(entry, 'typeface');
    if (script && typeface) scripts.set(script, typeface);
  }
  return {
    latin: attr(firstChild(font, 'a:latin'), 'typeface') ?? '',
    eastAsia: attr(firstChild(font, 'a:ea'), 'typeface') ?? '',
    scripts,
  };
}

function scriptForLang(lang: string | undefined): string {
  const lower = (lang ?? 'ko-KR').toLowerCase();
  if (lower.startsWith('ja')) return 'Jpan';
  if (lower === 'zh-tw' || lower === 'zh-hk' || lower === 'zh-mo') return 'Hant';
  if (lower.startsWith('zh')) return 'Hans';
  return 'Hang';
}
