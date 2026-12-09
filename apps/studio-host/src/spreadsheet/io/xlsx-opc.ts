import { childElements, parseXml } from '../../core/docx/xml';

const decoder = new TextDecoder('utf-8');

/** Resolves a relationship target against the directory of the owning part (`xl/worksheets` + `../drawings/d1.xml`). */
export function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const stack: string[] = [];
  for (const p of parts) {
    if (!p || p === '.') continue;
    if (p === '..') stack.pop();
    else stack.push(p);
  }
  return stack.join('/');
}

export interface PackageRelationship {
  type: string;
  /** Package-absolute part name (`xl/drawings/drawing1.xml`). */
  target: string;
  external: boolean;
}

function dirOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return slash < 0 ? '' : partName.slice(0, slash);
}

/** `xl/worksheets/sheet1.xml` -> `xl/worksheets/_rels/sheet1.xml.rels`. */
export function relsPartName(partName: string): string {
  const slash = partName.lastIndexOf('/');
  const dir = slash < 0 ? '' : partName.slice(0, slash + 1);
  return `${dir}_rels/${partName.slice(slash + 1)}.rels`;
}

/** Relationships of a part keyed by relationship id. Missing/invalid rels parts give an empty map. */
export function readPartRelationships(entries: Map<string, Uint8Array>, partName: string): Map<string, PackageRelationship> {
  const out = new Map<string, PackageRelationship>();
  const bytes = entries.get(relsPartName(partName));
  if (!bytes) return out;
  try {
    const root = parseXml(decoder.decode(bytes));
    const baseDir = dirOf(partName);
    for (const rel of childElements(root, 'Relationship')) {
      const id = rel.attrs.Id;
      const target = rel.attrs.Target;
      if (!id || !target) continue;
      const external = rel.attrs.TargetMode === 'External';
      out.set(id, {
        type: rel.attrs.Type ?? '',
        target: external ? target : resolveTarget(baseDir, target),
        external,
      });
    }
  } catch {
    return new Map();
  }
  return out;
}
