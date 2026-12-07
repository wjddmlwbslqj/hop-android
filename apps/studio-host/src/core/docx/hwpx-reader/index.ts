import type { DocModel, ListDefinition, SectionModel } from '../model';
import { WarningSink } from '../warnings';
import { BinaryImages, HeaderTables, type HwpxReaderContext } from './context';
import { HwpxPackage } from './package';
import { readParagraphs } from './paragraph';
import { readSection } from './section';

export interface HwpxReadResult {
  model: DocModel;
  warnings: WarningSink;
}

/** Parses an HWPX package (as written by the engine's `exportHwpx`) into the format-neutral model. */
export function readHwpx(bytes: Uint8Array, warnings = new WarningSink()): HwpxReadResult {
  const pkg = HwpxPackage.open(bytes);
  const ctx: HwpxReaderContext = {
    pkg,
    header: new HeaderTables(pkg.xml(pkg.headerPath)),
    warnings,
    images: new BinaryImages(pkg, warnings),
    lists: new Map<string, ListDefinition>(),
    outlineNumberingId: 1,
    columns: 1,
    readParagraphs: (container, scope) => readParagraphs(container, ctx, scope),
  };
  const sections: SectionModel[] = [];
  for (const path of pkg.sectionPaths) sections.push(readSection(pkg.xml(path), ctx, sections[sections.length - 1] ?? null));
  return {
    model: { sections, lists: [...ctx.lists.values()], images: ctx.images.assets },
    warnings,
  };
}
