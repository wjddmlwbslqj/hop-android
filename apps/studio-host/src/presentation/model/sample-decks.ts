import {
  createBlankDeck,
  createChartElement,
  createId,
  createShapeElement,
  createTableElement,
  createTextElement,
  type PresentationDeck,
} from './slide-model';
import { getSlideTheme } from './themes';

export type SampleDeckId = 'blank' | 'pitch' | 'report' | 'lecture';

export function createSampleDeck(id: SampleDeckId, lang: 'ko' | 'en'): PresentationDeck {
  if (id === 'blank') return createBlankDeck(lang);
  if (id === 'report') return createReportDeck(lang);
  if (id === 'lecture') return createLectureDeck(lang);
  return createPitchDeck(lang);
}

function createPitchDeck(lang: 'ko' | 'en'): PresentationDeck {
  const theme = getSlideTheme('executive');
  const ko = lang === 'ko';
  return {
    title: ko ? '비즈니스_제안서.pptx' : 'Business_Pitch.pptx',
    aspectRatio: '16:9',
    slideWidthPt: 960,
    slideHeightPt: 540,
    themeId: theme.id,
    activeSlideIndex: 0,
    slides: [
      {
        id: createId('sld'),
        title: ko ? '표지' : 'Cover',
        layout: 'title',
        bg: '#0F2544',
        bgGradient: { from: '#0F2544', to: '#1B365D', angleDeg: 135 },
        transition: 'fade',
        transitionMs: 400,
        notes: ko ? '청중에게 핵심 제품 비전과 올해 성장 목표를 간단히 소개합니다.' : 'Introduce the core product vision and annual growth targets.',
        elements: [
          createShapeElement('roundRect', theme, { x: 72, y: 92, w: 150, h: 34, fill: '#0284C7', stroke: 'none', strokeWidth: 0, zIndex: 1, text: ko ? '2026 사업 제안' : '2026 PITCH DECK' }),
          createTextElement({
            x: 72, y: 152, w: 816, h: 120, zIndex: 2,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '차세대 문서 자동화 플랫폼 전략' : 'Next-Gen Document Automation Strategy', fontSize: 40, fontFamily: '맑은 고딕', bold: true, color: '#FFFFFF' }] }],
          }),
          createTextElement({
            x: 72, y: 290, w: 720, h: 64, zIndex: 3,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '문서·시트·슬라이드를 하나의 작업 공간에서 통합 편집' : 'Unified workspace across documents, spreadsheets, and slides', fontSize: 20, fontFamily: '맑은 고딕', color: '#BAE6FD' }] }],
          }),
          createShapeElement('rightArrow', theme, { x: 72, y: 392, w: 180, h: 46, fill: '#D97706', stroke: 'none', strokeWidth: 0, zIndex: 4, text: ko ? '핵심 성과 요약' : 'Key Metrics' }),
        ],
      },
      {
        id: createId('sld'),
        title: ko ? '분기별 성장 차트' : 'Growth Metrics',
        layout: 'title-content',
        transition: 'push',
        transitionMs: 450,
        notes: ko ? '3분기 이후 전환율이 가파르게 상승한 배경을 설명하세요.' : 'Highlight the Q3 inflection point driven by enterprise rollout.',
        elements: [
          createTextElement({
            x: 64, y: 34, w: 832, h: 52, zIndex: 1,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '분기별 매출 및 목표 달성 현황' : 'Quarterly Revenue vs Target', fontSize: 28, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createChartElement('column', theme, lang, {
            x: 64, y: 108, w: 500, h: 350, zIndex: 2,
            title: ko ? '분기별 성장 추이 (단위: 백만원)' : 'Quarterly Growth ($M)',
            categories: ko ? ['1분기', '2분기', '3분기', '4분기'] : ['Q1', 'Q2', 'Q3', 'Q4'],
            series: [
              { name: ko ? '목표' : 'Plan', color: '#1B365D', values: [180, 210, 240, 290] },
              { name: ko ? '실적' : 'Actual', color: '#0284C7', values: [195, 228, 276, 338] },
            ],
          }),
          createTextElement({
            x: 590, y: 120, w: 306, h: 320, zIndex: 3, fill: '#FFFFFF', stroke: '#CBD5E1', strokeWidth: 1,
            paragraphs: [
              { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '연간 누적 목표 114% 달성' : '114% attainment against plan', fontSize: 17, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] },
              { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '모바일·태블릿 편집 비중 42% 돌파' : 'Mobile editing adoption crossed 42%', fontSize: 16, fontFamily: '맑은 고딕', color: theme.bodyColor }] },
              { align: 'left', bullet: 'bullet', runs: [{ text: ko ? '표준 OOXML 파일 100% 호환 지원' : 'Native PPTX/DOCX/XLSX compatibility', fontSize: 16, fontFamily: '맑은 고딕', color: theme.bodyColor }] },
            ],
          }),
        ],
      },
      {
        id: createId('sld'),
        title: ko ? '실행 로드맵' : 'Execution Plan',
        layout: 'title-content',
        transition: 'wipe',
        transitionMs: 400,
        notes: ko ? '각 단계별 책임 팀과 마일스톤을 질의응답 전에 짚어줍니다.' : 'Walk through deliverables and ownership by quarter.',
        elements: [
          createTextElement({
            x: 64, y: 34, w: 832, h: 52, zIndex: 1,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '단계별 구축 및 배포 로드맵' : 'Phased Delivery Roadmap', fontSize: 28, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createTableElement(
            ko
              ? [
                  ['단계', '주요 과제', '목표 일정', '상태'],
                  ['1단계', '모바일 편집 · IME 고도화', '1분기', '완료'],
                  ['2단계', '문서·시트 통합 표 편집', '2분기', '완료'],
                  ['3단계', '프레젠테이션 PPTX/발표', '3분기', '진행'],
                ]
              : [
                  ['Phase', 'Milestone', 'Quarter', 'Status'],
                  ['Phase 1', 'Mobile editor & IME polish', 'Q1', 'Done'],
                  ['Phase 2', 'Document & Sheet sync', 'Q2', 'Done'],
                  ['Phase 3', 'Slides PPTX & Presenter', 'Q3', 'Active'],
                ],
            theme,
            { x: 64, y: 118, w: 832, h: 250, zIndex: 2 },
          ),
          createShapeElement('callout', theme, { x: 64, y: 404, w: 832, h: 68, fill: '#E0F2FE', stroke: '#0284C7', strokeWidth: 1.5, zIndex: 3, textColor: '#0C4A6E', text: ko ? 'Q&A — 작성한 파일은 PPTX / PNG / 문서 삽입으로 바로 활용 가능합니다.' : 'Q&A — Export to standard PPTX, PNG slides, or insert directly into documents.' }),
        ],
      },
    ],
  };
}

function createReportDeck(lang: 'ko' | 'en'): PresentationDeck {
  const theme = getSlideTheme('emerald');
  const ko = lang === 'ko';
  return {
    title: ko ? '분기_성과_보고서.pptx' : 'Quarterly_Report.pptx',
    aspectRatio: '16:9',
    slideWidthPt: 960,
    slideHeightPt: 540,
    themeId: theme.id,
    activeSlideIndex: 0,
    slides: [
      {
        id: createId('sld'),
        title: ko ? '요약 표지' : 'Executive Cover',
        layout: 'title',
        transition: 'fade',
        transitionMs: 350,
        notes: ko ? '이번 분기 핵심 지표 요약으로 발표를 시작합니다.' : 'Open with high-level operational highlights.',
        elements: [
          createShapeElement('rect', theme, { x: 0, y: 0, w: 960, h: 14, fill: theme.accent1, stroke: 'none', strokeWidth: 0, zIndex: 1 }),
          createTextElement({
            x: 80, y: 150, w: 800, h: 90, zIndex: 2,
            paragraphs: [{ align: 'center', bullet: 'none', runs: [{ text: ko ? '2026년 4분기 운영 성과 보고' : 'Q4 2026 Operations Review', fontSize: 38, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createTextElement({
            x: 160, y: 264, w: 640, h: 52, zIndex: 3,
            paragraphs: [{ align: 'center', bullet: 'none', runs: [{ text: ko ? '비용 효율화 · 서비스 안정성 · 고객 만족 지표 분석' : 'Cost Efficiency · Reliability · Customer Metrics', fontSize: 19, fontFamily: '맑은 고딕', color: theme.mutedColor }] }],
          }),
        ],
      },
      {
        id: createId('sld'),
        title: ko ? '채널 비중 분석' : 'Channel Mix',
        layout: 'title-content',
        transition: 'zoom',
        transitionMs: 400,
        notes: ko ? '채널별 기여도를 원형 차트로 설명하세요.' : 'Review channel share breakdown.',
        elements: [
          createTextElement({
            x: 64, y: 34, w: 832, h: 52, zIndex: 1,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '서비스 이용 채널별 비중' : 'Channel Contribution Breakdown', fontSize: 28, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createChartElement('pie', theme, lang, {
            x: 64, y: 110, w: 450, h: 340, zIndex: 2,
            title: ko ? '플랫폼별 활성 사용자 비율' : 'Active Share by Platform',
            categories: ko ? ['데스크톱', '안드로이드', '웹 뷰어', '태블릿'] : ['Desktop', 'Android', 'Web', 'Tablet'],
            series: [{ name: ko ? '비중' : 'Share', color: theme.accent1, values: [44, 31, 16, 9] }],
          }),
          createTableElement(
            ko
              ? [
                  ['지표', '전분기', '이번 분기'],
                  ['응답 속도', '180ms', '92ms'],
                  ['문서 호환율', '96.2%', '99.4%'],
                  ['고객 만족도', '4.6 / 5', '4.9 / 5'],
                ]
              : [
                  ['Metric', 'Previous', 'Current'],
                  ['Latency', '180ms', '92ms'],
                  ['Fidelity', '96.2%', '99.4%'],
                  ['CSAT', '4.6 / 5', '4.9 / 5'],
                ],
            theme,
            { x: 540, y: 136, w: 356, h: 210, zIndex: 3 },
          ),
        ],
      },
    ],
  };
}

function createLectureDeck(lang: 'ko' | 'en'): PresentationDeck {
  const theme = getSlideTheme('coral');
  const ko = lang === 'ko';
  return {
    title: ko ? '강의_발표_자료.pptx' : 'Lecture_Slides.pptx',
    aspectRatio: '16:9',
    slideWidthPt: 960,
    slideHeightPt: 540,
    themeId: theme.id,
    activeSlideIndex: 0,
    slides: [
      {
        id: createId('sld'),
        title: ko ? '강의 소개' : 'Lecture Intro',
        layout: 'section',
        transition: 'fade',
        transitionMs: 350,
        notes: ko ? '학습 목표 3가지를 설명한 뒤 다음 슬라이드로 넘어가세요.' : 'Outline the three learning objectives before moving on.',
        elements: [
          createShapeElement('ellipse', theme, { x: 700, y: 90, w: 180, h: 180, fill: '#FFEDD5', stroke: '#EA580C', strokeWidth: 2, zIndex: 1, text: ko ? '핵심 강의' : 'MODULE 01' }),
          createTextElement({
            x: 72, y: 128, w: 600, h: 100, zIndex: 2,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '데이터 시각화와 프레젠테이션 설계' : 'Visual Storytelling & Slide Design', fontSize: 36, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createTextElement({
            x: 72, y: 248, w: 580, h: 140, zIndex: 3,
            paragraphs: [
              { align: 'left', bullet: 'number', runs: [{ text: ko ? '청중 중심의 한 슬라이드 한 메시지 원칙' : 'One clear message per slide', fontSize: 19, fontFamily: '맑은 고딕', color: theme.bodyColor }] },
              { align: 'left', bullet: 'number', runs: [{ text: ko ? '수치 비교는 표와 막대 차트로 명확히 전달' : 'Use tables & charts for numerical clarity', fontSize: 19, fontFamily: '맑은 고딕', color: theme.bodyColor }] },
              { align: 'left', bullet: 'number', runs: [{ text: ko ? '여백과 대비로 시선 흐름 유도' : 'Guide visual attention with contrast', fontSize: 19, fontFamily: '맑은 고딕', color: theme.bodyColor }] },
            ],
          }),
        ],
      },
      {
        id: createId('sld'),
        title: ko ? '실습 예시' : 'Case Study',
        layout: 'two-column',
        transition: 'morph',
        transitionMs: 450,
        notes: ko ? '펜/형광펜 도구로 핵심 포인트를 짚어가며 설명할 수 있습니다.' : 'Use presenter pen or highlighter tools during Q&A.',
        elements: [
          createTextElement({
            x: 64, y: 34, w: 832, h: 52, zIndex: 1,
            paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: ko ? '학습 성취도 추이 비교' : 'Learning Progress Comparison', fontSize: 28, fontFamily: '맑은 고딕', bold: true, color: theme.titleColor }] }],
          }),
          createChartElement('line', theme, lang, {
            x: 64, y: 112, w: 832, h: 350, zIndex: 2,
            title: ko ? '주차별 이해도 점수 추이' : 'Weekly Assessment Trend',
            categories: ko ? ['1주차', '2주차', '3주차', '4주차'] : ['Week 1', 'Week 2', 'Week 3', 'Week 4'],
            series: [
              { name: ko ? '이론반' : 'Theory', color: '#EA580C', values: [68, 74, 81, 88] },
              { name: ko ? '실습반' : 'Workshop', color: '#0D9488', values: [72, 82, 91, 96] },
            ],
          }),
        ],
      },
    ],
  };
}
