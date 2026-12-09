/** OPC helpers of the PPTX reader: UTF-8 decoding, relationship parts and relative part paths (pure). */
import { attr, childElements, parseXml } from '../../core/docx/xml';

export const REL_TYPE_SLIDE_LAYOUT = 'slideLayout';
export const REL_TYPE_SLIDE_MASTER = 'slideMaster';
export const REL_TYPE_THEME = 'theme';
export const REL_TYPE_NOTES_SLIDE = 'notesSlide';

export function decodeUtf8(bytes: Uint8Array): string {
  return new TextDecoder().decode(bytes);
}

/** `target` relative to the folder `baseDir` of the part that owns the relationship (`..` and `.` resolved). */
export function resolveRelPath(baseDir: string, target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (target.startsWith('/')) return clean;
  const baseParts = baseDir ? baseDir.split('/').filter(Boolean) : [];
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') baseParts.pop();
    else baseParts.push(seg);
  }
  return baseParts.join('/');
}

export interface Relationship {
  id: string;
  /** Last path segment of the relationship type, e.g. `slideLayout`, `image`, `chart`. */
  type: string;
  /** Resolved part path inside the package. */
  target: string;
}

/** The internal relationships of `partPath` (from `<dir>/_rels/<name>.rels`); an absent part gives an empty list. */
export function readRelationships(entries: Map<string, Uint8Array>, partPath: string): Relationship[] {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash) : '';
  const name = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  const raw = entries.get(dir ? `${dir}/_rels/${name}.rels` : `_rels/${name}.rels`);
  if (!raw) return [];
  const rels: Relationship[] = [];
  for (const rel of childElements(parseXml(decodeUtf8(raw)), 'Relationship')) {
    const id = attr(rel, 'Id');
    const target = attr(rel, 'Target');
    if (!id || !target || attr(rel, 'TargetMode') === 'External') continue;
    rels.push({ id, type: (attr(rel, 'Type') ?? '').split('/').pop() ?? '', target: resolveRelPath(dir, target) });
  }
  return rels;
}

/** `id -> part path` of a part's relationships. */
export function relationshipMap(rels: readonly Relationship[]): Map<string, string> {
  return new Map(rels.map((rel) => [rel.id, rel.target]));
}

export function firstRelationshipTarget(rels: readonly Relationship[], type: string): string | undefined {
  return rels.find((rel) => rel.type === type)?.target;
}
