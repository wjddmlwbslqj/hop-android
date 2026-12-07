import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import type { DocxWasmTarget } from '../../core/docx';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import { DOCUMENT_TEMPLATES, createDocumentFromTemplate } from './document-templates';

describe('WordCraft document templates', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('hydrates all 4 Korean and English templates into real rhwp WASM cleanly', () => {
    for (const tpl of DOCUMENT_TEMPLATES) {
      for (const lang of ['ko', 'en'] as const) {
        const doc = createBlankDocument();
        const target: DocxWasmTarget = {
          fileName: '',
          doc: doc as unknown as DocxWasmTarget['doc'],
          createNewDocument() {
            doc.createBlankDocument();
            return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
          },
          getDocumentInfo() {
            return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
          },
        };
        const format = tpl.id === 'letter' ? 'hwp' : 'docx';
        const { docInfo, fileName } = createDocumentFromTemplate(target, tpl.id, format, lang);
        expect(docInfo.pageCount).toBeGreaterThanOrEqual(1);
        expect(fileName.endsWith(`.${format}`)).toBe(true);
        expect(doc.getParagraphCount(0)).toBeGreaterThanOrEqual(5);
      }
    }
  });
});
