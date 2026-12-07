import type { DocModel, ListDefinition } from '../model';
import { createCounter, type WriterContext } from './context';
import { HeaderRefs } from './header-refs';
import { imagePixelSize } from './image-info';
import { assemblePackage, buildContainerRdf, buildContentHpf, templateXml } from './package';
import { writeBlocks } from './paragraph';
import type { PictureRef } from './picture';
import { readSectionTemplate, writeSection } from './section';
import { blankHwpxTemplate } from './template';

/** Serializes the intermediate model as an HWPX package the engine can load. */
export function writeHwpx(model: DocModel): Uint8Array {
  const template = blankHwpxTemplate();
  const header = templateXml(template, 'Contents/header.xml');
  const sectionTemplate = readSectionTemplate(templateXml(template, 'Contents/section0.xml'));
  const pictures = new Map<string, PictureRef>();
  for (const asset of model.images) {
    pictures.set(asset.id, { binaryItemId: asset.id, pixels: imagePixelSize(asset.bytes, asset.format) });
  }
  const ctx: WriterContext = {
    refs: new HeaderRefs(header),
    lists: new Map<string, ListDefinition>(model.lists.map((list) => [list.id, list])),
    pictures,
    nextParagraphId: createCounter(0),
    nextInstanceId: createCounter(1),
    writeBlocks: (blocks, options) => writeBlocks(blocks, ctx, options),
  };
  const sections = model.sections.length > 0
    ? model.sections.map((section) => writeSection(section, sectionTemplate, ctx))
    : [];
  if (sections.length === 0) throw new Error('DOCX_EMPTY');
  ctx.refs.finalize(sections.length);
  return assemblePackage(template, {
    header,
    sections,
    contentHpf: buildContentHpf(templateXml(template, 'Contents/content.hpf'), sections.length, model.images),
    containerRdf: buildContainerRdf(templateXml(template, 'META-INF/container.rdf'), sections.length),
    images: model.images,
  });
}
