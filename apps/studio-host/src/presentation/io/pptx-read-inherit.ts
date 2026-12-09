/**
 * Text formatting a placeholder inherits (pure): the slide's text says nothing about its size when the layout or the master
 * decides it, so a title imported from another application keeps its 44 pt instead of falling back to 16 pt.
 *
 * Sources, nearest first: the matching layout placeholder's `a:lstStyle`, the master placeholder's, then the master's
 * `p:txStyles` (`titleStyle` / `bodyStyle` / `otherStyle`), each read at the paragraph's outline level.
 */
import { attr, firstChild, type XmlElement } from '../../core/docx/xml';
import { resolveColor, type SchemeColors } from './pptx-read-color';
import { placeholderKind, type InheritedText, type PlaceholderSources, type PlaceholderText } from './pptx-read-context';
import { isOn, parseAlign } from './pptx-read-text';

const MAX_LEVEL_PROPS = 9;

function levelText(list: XmlElement | null, level: number, scheme: SchemeColors): InheritedText {
  const pPr = firstChild(list, `lvl${Math.min(MAX_LEVEL_PROPS, level + 1)}pPr`);
  const defRPr = firstChild(pPr, 'defRPr');
  const sz = Number(attr(defRPr, 'sz'));
  const color = resolveColor(firstChild(defRPr, 'solidFill'), scheme)?.hex;
  const algn = attr(pPr, 'algn');
  return {
    ...(Number.isFinite(sz) && sz > 0 ? { fontSize: Math.round(sz) / 100 } : {}),
    ...(attr(defRPr, 'b') !== undefined ? { bold: isOn(attr(defRPr, 'b')) } : {}),
    ...(color ? { color } : {}),
    ...(algn ? { align: parseAlign(algn) } : {}),
  };
}

export function placeholderTextDefaults(sources: PlaceholderSources, master: XmlElement | null, scheme: SchemeColors): PlaceholderText {
  const txStyles = firstChild(master, 'txStyles');
  return (placeholder, level) => {
    if (!placeholder) return {};
    const kind = placeholderKind(attr(placeholder, 'type') ?? 'obj');
    const styleTag = kind === 'title' ? 'titleStyle' : kind === 'body' ? 'bodyStyle' : 'otherStyle';
    const lists = [...sources(placeholder).map((sp) => firstChild(firstChild(sp, 'txBody'), 'lstStyle')), firstChild(txStyles, styleTag)];
    // farthest source first, so the nearer one overrides it field by field
    return lists.reverse().reduce<InheritedText>((merged, list) => ({ ...merged, ...levelText(list, level, scheme) }), {});
  };
}
