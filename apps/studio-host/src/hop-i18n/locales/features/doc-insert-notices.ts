import { defineFeatureCatalog } from '../define';

/** Notices for pictures that are inserted into a document from the side canvas, a chart or a slide. */
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.docInsertNotices.atEnd': '커서가 본문에 없어 문서 끝에 삽입했습니다.',
    'hop.docInsertNotices.otherDocument': '이 도식은 다른 문서에서 열었습니다. 원래 문서로 돌아가거나 창을 닫아 주세요.',
  },
  {
    'hop.docInsertNotices.atEnd': 'The cursor is not in the body text, so it was inserted at the end of the document.',
    'hop.docInsertNotices.otherDocument': 'This diagram was opened from another document. Switch back to that document, or close the pane.',
  },
);
