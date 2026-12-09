import type { DocumentInfo } from '@/upstream/core';
import { hydrateDocxDocumentIntoWasm, type DocxWasmTarget } from '../../core/docx';
import { HOP_APP_ACCENT } from '../../core/hop-brand-colors';
import {
  DEFAULT_DOCX_PAGE_SETUP,
  type DocxBlock,
  type DocxDocument,
  type DocxParagraph,
  type DocxTable,
} from '../../core/docx/docx-model';

export type DocumentTemplateId = 'report' | 'resume' | 'letter' | 'meeting';

export interface DocumentTemplateMeta {
  id: DocumentTemplateId;
  titleKey:
    | 'hop.templates.reportTitle'
    | 'hop.templates.resumeTitle'
    | 'hop.templates.letterTitle'
    | 'hop.templates.meetingTitle';
  descKey:
    | 'hop.templates.reportDesc'
    | 'hop.templates.resumeDesc'
    | 'hop.templates.letterDesc'
    | 'hop.templates.meetingDesc';
  icon: string;
  defaultStemKo: string;
  defaultStemEn: string;
}

export const DOCUMENT_TEMPLATES: readonly DocumentTemplateMeta[] = [
  {
    id: 'report',
    titleKey: 'hop.templates.reportTitle',
    descKey: 'hop.templates.reportDesc',
    icon: '📊',
    defaultStemKo: '프로젝트 보고서',
    defaultStemEn: 'Project Report',
  },
  {
    id: 'resume',
    titleKey: 'hop.templates.resumeTitle',
    descKey: 'hop.templates.resumeDesc',
    icon: '🪪',
    defaultStemKo: '이력서',
    defaultStemEn: 'Resume',
  },
  {
    id: 'letter',
    titleKey: 'hop.templates.letterTitle',
    descKey: 'hop.templates.letterDesc',
    icon: '✉',
    defaultStemKo: '안내 공문',
    defaultStemEn: 'Formal Letter',
  },
  {
    id: 'meeting',
    titleKey: 'hop.templates.meetingTitle',
    descKey: 'hop.templates.meetingDesc',
    icon: '📝',
    defaultStemKo: '회의록',
    defaultStemEn: 'Meeting Notes',
  },
];

const FONT = '맑은 고딕';

function p(
  text: string,
  opts: { size?: number; bold?: boolean; italic?: boolean; color?: string; align?: 'left' | 'center' | 'right'; spacingAfter?: number } = {},
): DocxParagraph {
  return {
    kind: 'paragraph',
    style: {
      alignment: opts.align ?? 'left',
      lineSpacingPercent: 120,
      spacingAfterHu: opts.spacingAfter ?? 400,
    },
    runs: [
      {
        text,
        style: {
          fontFamily: FONT,
          fontSizeHu: opts.size ?? 1100,
          bold: opts.bold,
          italic: opts.italic,
          textColor: opts.color,
        },
      },
    ],
  };
}

function table(rows: string[][]): DocxTable {
  return {
    kind: 'table',
    rows: rows.map((cells, rIdx) => ({
      cells: cells.map((cellText) => ({
        colSpan: 1,
        rowSpan: 1,
        mergedSkip: false,
        paragraphs: [
          p(cellText, { size: 1000, bold: rIdx === 0, spacingAfter: 100 }),
        ],
      })),
    })),
  };
}

export function buildTemplateDocument(id: DocumentTemplateId, lang: 'ko' | 'en'): DocxDocument {
  const ko = lang === 'ko';
  let blocks: DocxBlock[] = [];

  if (id === 'report') {
    blocks = ko
      ? [
          p('2026년 프로젝트 추진 보고서', { size: 2200, bold: true, color: '#1B365D', spacingAfter: 600 }),
          p('작성일: 2026-12-07   |   작성자: 홍길동', { size: 1050, color: '#4B5563', spacingAfter: 700 }),
          p('1. 핵심 요약', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          p('본 보고서는 4분기 주요 성과, 일정 진행 현황 및 다음 마일스톤 실행 계획을 정리한 문서입니다.'),
          p('2. 마일스톤 현황', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          table([
            ['단계', '담당', '완료 예정', '상태'],
            ['요구사항 확정', '기획팀', '12월 10일', '완료'],
            ['핵심 모듈 개발', '개발팀', '12월 20일', '진행 중'],
            ['품질 검증 및 배포', 'QA팀', '12월 28일', '대기'],
          ]),
          p('3. 향후 실행 과제', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          p('• 주간 단위 리스크 점검 회의 진행'),
          p('• 사용자 피드백 기반 성능 개선 2차 반영'),
        ]
      : [
          p('Quarterly Project Report', { size: 2200, bold: true, color: '#1B365D', spacingAfter: 600 }),
          p('Date: 2026-12-07   |   Author: Project Lead', { size: 1050, color: '#4B5563', spacingAfter: 700 }),
          p('1. Executive Summary', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          p('This report summarizes key milestones delivered in Q4, current risks, and next-step deliverables.'),
          p('2. Milestone Tracker', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          table([
            ['Phase', 'Owner', 'Target Date', 'Status'],
            ['Specification Sign-off', 'Product', 'Dec 10', 'Done'],
            ['Core Implementation', 'Engineering', 'Dec 20', 'In Progress'],
            ['QA & Release', 'QA', 'Dec 28', 'Planned'],
          ]),
          p('3. Next Steps', { size: 1600, bold: true, color: HOP_APP_ACCENT.document }),
          p('• Run weekly risk review with engineering leads'),
          p('• Ship performance polish pass prior to general release'),
        ];
  } else if (id === 'resume') {
    blocks = ko
      ? [
          p('김하늘 (Haneul Kim)', { size: 2200, bold: true, color: '#111827', align: 'center', spacingAfter: 300 }),
          p('haneul@example.com  ·  010-0000-0000  ·  서울', { size: 1050, color: '#4B5563', align: 'center', spacingAfter: 700 }),
          p('핵심 역량 및 소개', { size: 1550, bold: true, color: '#1B365D' }),
          p('크로스플랫폼 문서 엔진 및 모바일 웹/네이티브 UI 아키텍처를 6년간 설계·개발했습니다.'),
          p('경력 사항', { size: 1550, bold: true, color: '#1B365D' }),
          table([
            ['기간', '소속 및 직무', '주요 성과'],
            ['2023 - 현재', '시니어 엔지니어', 'Android·데스크톱 통합 편집기 성능 40% 개선'],
            ['2020 - 2023', '소프트웨어 엔지니어', '문서 포맷 파서 및 자동화 파이프라인 구축'],
          ]),
          p('기술 스택', { size: 1550, bold: true, color: '#1B365D' }),
          p('Rust · TypeScript · WebAssembly · Kotlin · Android WebView'),
        ]
      : [
          p('Alex Morgan', { size: 2200, bold: true, color: '#111827', align: 'center', spacingAfter: 300 }),
          p('alex.morgan@example.com  ·  +1 (555) 019-2834  ·  Seoul', { size: 1050, color: '#4B5563', align: 'center', spacingAfter: 700 }),
          p('Professional Summary', { size: 1550, bold: true, color: '#1B365D' }),
          p('Software engineer with 6+ years building document engines, cross-platform apps, and responsive editor UIs.'),
          p('Experience', { size: 1550, bold: true, color: '#1B365D' }),
          table([
            ['Period', 'Role', 'Impact'],
            ['2023 - Present', 'Senior Engineer', 'Improved Android/Desktop editor layout speed by 40%'],
            ['2020 - 2023', 'Software Engineer', 'Built OOXML and native document pipelines'],
          ]),
          p('Technical Skills', { size: 1550, bold: true, color: '#1B365D' }),
          p('Rust · TypeScript · WebAssembly · Kotlin · Accessibility UI'),
        ];
  } else if (id === 'letter') {
    blocks = ko
      ? [
          p('2026년 12월 7일', { size: 1100, align: 'right', spacingAfter: 500 }),
          p('수신: 관계자 귀하', { size: 1200, bold: true }),
          p('제목: 서비스 업데이트 및 점검 일정 안내', { size: 1600, bold: true, color: '#1B365D', spacingAfter: 600 }),
          p('안녕하십니까. 항상 저희 서비스를 이용해 주셔서 깊이 감사드립니다.'),
          p('보다 안정적인 문서 호환성 및 모바일 편집 환경 제공을 위해 예정된 업데이트 내용을 아래와 같이 안내드립니다.'),
          p('• 일시: 2026년 12월 15일 02:00 ~ 04:00 (KST)'),
          p('• 주요 내용: DOCX·Markdown 호환 개선 및 접근성 기능 추가'),
          p('문의 사항이 있으시면 언제든 회신 부탁드립니다.', { spacingAfter: 800 }),
          p('HOP 문서 편집기 팀 드림', { bold: true, align: 'right' }),
        ]
      : [
          p('December 7, 2026', { size: 1100, align: 'right', spacingAfter: 500 }),
          p('To: Partners & Team Members', { size: 1200, bold: true }),
          p('Subject: Scheduled Platform Update Notice', { size: 1600, bold: true, color: '#1B365D', spacingAfter: 600 }),
          p('Dear Colleagues,'),
          p('Thank you for your continued support. We are writing to share upcoming improvements to our document workflow and cross-format compatibility.'),
          p('• Window: December 15, 2026, 02:00 – 04:00 UTC'),
          p('• Highlights: Enhanced DOCX & Markdown support, plus navigation and read-aloud tools'),
          p('Please reach out if you have any questions or scheduling concerns.', { spacingAfter: 800 }),
          p('Sincerely, HOP Document Team', { bold: true, align: 'right' }),
        ];
  } else {
    blocks = ko
      ? [
          p('주간 제품 개발 회의록', { size: 2000, bold: true, color: '#1B365D', spacingAfter: 500 }),
          p('일시: 2026-12-07 10:00   |   참석자: 기획, 개발, 디자인, QA', { size: 1050, color: '#4B5563', spacingAfter: 600 }),
          p('1. 주요 논의 안건', { size: 1550, bold: true, color: HOP_APP_ACCENT.document }),
          p('• 모바일 플로팅 툴바 및 다크 페이지 가독성 점검'),
          p('• HWP/DOCX/Markdown 간 문서 변환 품질 확인'),
          p('2. 실행 항목 (Action Items)', { size: 1550, bold: true, color: HOP_APP_ACCENT.document }),
          table([
            ['할 일', '담당자', '마감일'],
            ['명령 검색(Tell Me) 동의어 보강', '프론트엔드', '12월 9일'],
            ['Android TTS 브릿지 실기기 확인', '안드로이드', '12월 11일'],
          ]),
        ]
      : [
          p('Weekly Product Sync Notes', { size: 2000, bold: true, color: '#1B365D', spacingAfter: 500 }),
          p('Date: 2026-12-07 10:00   |   Attendees: Product, Eng, Design, QA', { size: 1050, color: '#4B5563', spacingAfter: 600 }),
          p('1. Agenda & Discussion', { size: 1550, bold: true, color: HOP_APP_ACCENT.document }),
          p('• Review mobile quick-format pill placement and Dark Page contrast'),
          p('• Verify HWP/DOCX/Markdown round-trip fidelity'),
          p('2. Action Items', { size: 1550, bold: true, color: HOP_APP_ACCENT.document }),
          table([
            ['Task', 'Owner', 'Due Date'],
            ['Expand Tell Me bilingual synonyms', 'Frontend', 'Dec 9'],
            ['Verify Android TTS bridge on device', 'Android', 'Dec 11'],
          ]),
        ];
  }

  return { pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP }, blocks };
}

export function createDocumentFromTemplate(
  wasm: DocxWasmTarget,
  id: DocumentTemplateId,
  format: 'docx' | 'hwp',
  lang: 'ko' | 'en',
): { docInfo: DocumentInfo; fileName: string } {
  const meta = DOCUMENT_TEMPLATES.find((tpl) => tpl.id === id) ?? DOCUMENT_TEMPLATES[0];
  const stem = lang === 'ko' ? meta.defaultStemKo : meta.defaultStemEn;
  const fileName = `${stem}.${format}`;
  const docModel = buildTemplateDocument(id, lang);
  const docInfo = hydrateDocxDocumentIntoWasm(wasm, docModel, fileName);
  return { docInfo, fileName };
}
