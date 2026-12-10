import { defineFeatureCatalog } from '../define';

/** 형식 변환(다른 형식으로 저장) 명령과 변환 안내 (command/commands/format-convert.ts, ui/conversion-notices.ts) */
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.formatConvert.command': '형식 변환(다른 형식으로 저장)…',
    'hop.formatConvert.commandTo': '형식 변환: {format}(으)로 저장…',
    'hop.formatConvert.unsupported': '이 문서는 형식 변환을 지원하지 않습니다. HWP, HWPX, DOC, DOCX 문서만 변환할 수 있습니다.',
    'hop.formatConvert.saved': '{format}(으)로 변환해 저장했습니다.',
    'hop.formatConvert.noticesHeader': '변환하면서 다음 내용은 그대로 옮기지 못했습니다.',
    'hop.formatConvert.noticesOk': '확인',
  },
  {
    'hop.formatConvert.command': 'Convert format (save as another format)…',
    'hop.formatConvert.commandTo': 'Convert format: save as {format}…',
    'hop.formatConvert.unsupported': 'This document cannot be converted. Only HWP, HWPX, DOC, and DOCX documents can be converted.',
    'hop.formatConvert.saved': 'Converted and saved as {format}.',
    'hop.formatConvert.noticesHeader': 'Some content could not be carried over as is:',
    'hop.formatConvert.noticesOk': 'OK',
  },
);
