/**
 * Slide -> layout -> master -> theme chain of a PPTX (pure): the colours a slide's `schemeClr` names resolve to, the
 * backgrounds it inherits, the placeholder positions it inherits, and the HOP theme the deck's colours correspond to.
 */
import { firstChild, findDescendants, parseXml, type XmlElement } from '../../core/docx/xml';
import { getSlideTheme, SLIDE_THEMES, type SlideTheme, type SlideThemeId } from '../model/themes';
import { buildScheme, parseThemeColors, readColorMap, type SchemeColors } from './pptx-read-color';
import { placeholderLookup, placeholderSources, type PlaceholderText, type PlaceholderXfrm } from './pptx-read-context';
import { placeholderTextDefaults } from './pptx-read-inherit';
import { readThemeFillStyles, type ThemeFillStyles } from './pptx-read-fill';
import {
  decodeUtf8,
  firstRelationshipTarget,
  readRelationships,
  REL_TYPE_SLIDE_LAYOUT,
  REL_TYPE_SLIDE_MASTER,
  REL_TYPE_THEME,
  type Relationship,
} from './pptx-read-package';
import type { SlideChain } from './pptx-read-slide';

const DEFAULT_THEME_PATH = 'ppt/theme/theme1.xml';

interface ThemePart {
  colors: Map<string, string>;
  fillStyles: ThemeFillStyles;
}

/** Parses each part once; a part that is missing or not XML reads as null. */
export class PartCache {
  private readonly xml = new Map<string, XmlElement | null>();
  private readonly themes = new Map<string, ThemePart>();

  constructor(readonly entries: Map<string, Uint8Array>) {}

  root(path: string | undefined): XmlElement | null {
    if (!path) return null;
    if (this.xml.has(path)) return this.xml.get(path) ?? null;
    const bytes = this.entries.get(path);
    let root: XmlElement | null = null;
    try {
      root = bytes ? parseXml(decodeUtf8(bytes)) : null;
    } catch {
      root = null;
    }
    this.xml.set(path, root);
    return root;
  }

  theme(path: string | undefined): ThemePart {
    const key = path && this.entries.has(path) ? path : DEFAULT_THEME_PATH;
    const known = this.themes.get(key);
    if (known) return known;
    const root = this.root(key);
    const bytes = this.entries.get(key);
    const part: ThemePart = {
      colors: parseThemeColors(bytes ? decodeUtf8(bytes) : undefined),
      fillStyles: readThemeFillStyles(firstChild(firstChild(root, 'themeElements'), 'fmtScheme') ?? findDescendants(root, 'fmtScheme')[0]),
    };
    this.themes.set(key, part);
    return part;
  }
}

const sameColor = (a: string | undefined, b: string): boolean => (a ?? '').toUpperCase() === b.toUpperCase();

/** The HOP theme whose colours the file's theme carries exactly (HOP writes them), if any. */
export function matchHopTheme(colors: ReadonlyMap<string, string>): SlideThemeId | undefined {
  return SLIDE_THEMES.find((theme) =>
    sameColor(colors.get('dk1'), theme.titleColor) && sameColor(colors.get('lt1'), theme.bg)
    && sameColor(colors.get('dk2'), theme.bodyColor) && sameColor(colors.get('lt2'), theme.surface)
    && sameColor(colors.get('accent1'), theme.accent1) && sameColor(colors.get('accent2'), theme.accent2)
    && sameColor(colors.get('accent3'), theme.accent3))?.id;
}

export interface DeckTheme {
  theme: SlideTheme;
  colors: Map<string, string>;
}

export function deckTheme(cache: PartCache, presRels: readonly Relationship[], marker: SlideThemeId | undefined): DeckTheme {
  const masterPath = firstRelationshipTarget(presRels, REL_TYPE_SLIDE_MASTER);
  const masterRels = masterPath ? readRelationships(cache.entries, masterPath) : [];
  const themePath = firstRelationshipTarget(masterRels, REL_TYPE_THEME);
  const { colors } = cache.theme(themePath);
  return { theme: getSlideTheme(matchHopTheme(colors) ?? marker), colors };
}

export interface SlideEnvironment {
  scheme: SchemeColors;
  chain: SlideChain;
  placeholderXfrm: PlaceholderXfrm;
  placeholderText: PlaceholderText;
}

const bgOf = (root: XmlElement | null): XmlElement | null => firstChild(firstChild(root, 'cSld'), 'bg');
const treeOf = (root: XmlElement | null): XmlElement | null => firstChild(firstChild(root, 'cSld'), 'spTree');
const overrideOf = (root: XmlElement | null): XmlElement | null => firstChild(firstChild(root, 'clrMapOvr'), 'overrideClrMapping');

/** Everything a slide inherits, from the relationship chain slide -> layout -> master -> theme. */
export function slideEnvironment(cache: PartCache, slideRoot: XmlElement, slideRels: readonly Relationship[]): SlideEnvironment {
  const layoutPath = firstRelationshipTarget(slideRels, REL_TYPE_SLIDE_LAYOUT);
  const layoutRels = layoutPath ? readRelationships(cache.entries, layoutPath) : [];
  const masterPath = firstRelationshipTarget(layoutRels, REL_TYPE_SLIDE_MASTER);
  const masterRels = masterPath ? readRelationships(cache.entries, masterPath) : [];
  const themePath = firstRelationshipTarget(masterRels, REL_TYPE_THEME);
  const layout = cache.root(layoutPath);
  const master = cache.root(masterPath);
  const theme = cache.theme(themePath);

  let clrMap = readColorMap(firstChild(master, 'clrMap'));
  clrMap = readColorMap(overrideOf(layout), clrMap);
  clrMap = readColorMap(overrideOf(slideRoot), clrMap);
  const scheme = buildScheme(theme.colors, clrMap);
  const sources = placeholderSources([treeOf(layout), treeOf(master)]);
  return {
    scheme,
    chain: {
      backgrounds: [bgOf(layout), bgOf(master)],
      fillStyles: theme.fillStyles,
      layoutType: layout?.attrs.type,
    },
    placeholderXfrm: placeholderLookup(sources),
    placeholderText: placeholderTextDefaults(sources, master, scheme),
  };
}

