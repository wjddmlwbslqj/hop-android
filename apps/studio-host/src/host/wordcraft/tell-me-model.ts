import type { AppMode } from '../bridges/app-mode';

export interface TellMeEntry {
  id: string;
  label: string;
  category: string;
  keywords: string;
  shortcut?: string;
  /** other names people type for it (workspace actions only); a query that starts one ranks like a label start */
  aliases?: readonly string[];
}

const RECENT_STORAGE_KEY = 'hop.tellMe.recentIds';
const MAX_RECENT_IDS = 5;

/** The document list keeps its historical key; the sheet and slide workspaces keep their own list each. */
function recentStorageKey(mode: AppMode): string {
  return mode === 'document' ? RECENT_STORAGE_KEY : `${RECENT_STORAGE_KEY}.${mode}`;
}

export const TELL_ME_SUGGESTED_IDS: readonly string[] = [
  'tools:word-count',
  'view:headings-panel',
  'tools:read-aloud',
  'format:clear-formatting',
  'table:create',
  'insert:image',
  'view:dark-pages',
  'view:focus-mode',
  'view:slideshow',
  'view:slide-sorter',
  'view:selection-pane',
  'design:themes',
  'view:spreadsheet',
  'view:presentation',
  'file:export-markdown',
  'file:save-as-hwpx',
  'file:convert-format',
  'edit:find-replace',
];

const TELL_ME_SYNONYMS: Record<string, string> = {
  'tools:word-count': 'word count words characters stats 글자수 단어수 통계 분량 읽기 시간',
  'view:headings-panel': 'headings outline navigation tree 목차 개요 제목 탐색',
  'tools:read-aloud': 'read aloud tts voice speech speak 소리 내어 읽기 음성 낭독 말하기',
  'tools:tell-me': 'tell me search command 명령 검색 찾기',
  'format:clear-formatting': 'clear formatting reset plain 서식 지우기 초기화 보통',
  'format:change-case': 'change case upper lower title 대소문자 대문자 소문자 제목식',
  'format:grow-font': 'grow increase font size larger 글꼴 크게 글자 키우기',
  'format:shrink-font': 'shrink decrease font size smaller 글꼴 작게 글자 줄이기',
  'format:bold': 'bold strong 굵게 진하게',
  'format:italic': 'italic slant 기울임 이탤릭',
  'format:underline': 'underline 밑줄',
  'format:strikethrough': 'strikethrough strike 취소선',
  'format:subscript': 'subscript 아래 첨자',
  'format:superscript': 'superscript 위 첨자',
  'format:toggle-bullet': 'bullets unordered list 글머리 기호 목록',
  'format:toggle-numbering': 'numbering ordered list 문단 번호 목록',
  'format:align-left': 'align left 왼쪽 정렬',
  'format:align-center': 'align center 가운데 정렬 중앙',
  'format:align-right': 'align right 오른쪽 정렬',
  'format:align-justify': 'justify 양쪽 정렬',
  'table:create': 'table grid rows columns sheet side 표 만들기 삽입 사이드 시트',
  'insert:image': 'image photo picture 그림 사진 이미지',
  'insert:shape': 'shape rectangle circle 도형 그리기',
  'insert:textbox': 'text box 글상자 텍스트 상자',
  'insert:footnote': 'footnote note 각주 주석',
  'insert:symbols': 'symbols special character 문자표 기호',
  'edit:find': 'find search 찾기 검색',
  'edit:find-replace': 'replace 찾아 바꾸기 치환',
  'edit:undo': 'undo 실행 취소 되돌리기',
  'edit:redo': 'redo 다시 실행',
  'page:add-after': 'add page blank slide 빈 페이지 쪽 추가',
  'page:duplicate': 'duplicate page clone 복제',
  'page:header-create': 'header 머리말 헤더',
  'page:footer-create': 'footer 꼬리말 푸터',
  'file:new-doc': 'new hwp document 새 한글 문서',
  'file:new-docx': 'new docx word document 새 워드 문서',
  'file:new-spreadsheet': 'new spreadsheet xlsx excel sheet 새 스프레드시트 엑셀 시트 표 계산',
  'file:new-presentation': 'new presentation ppt pptx slides deck 새 프레젠테이션 파워포인트 슬라이드 발표',
  'file:save': 'save 저장',
  'file:save-as': 'save as 다른 이름으로 저장',
  'file:save-as-docx': 'convert export docx 워드 저장 변환',
  'file:save-as-hwp': 'convert export hwp 한글 저장 변환',
  'file:save-as-hwpx': 'hwpx save export hangul 한글 저장 변환',
  'file:convert-format': 'convert format doc docx hwp hwpx 형식 변환 다른 형식 저장',
  'file:export-pdf': 'pdf export 내보내기',
  'file:export-markdown': 'markdown md export text 마크다운 내보내기 변환',
  'file:export-images': 'png image zip slides export 이미지 내보내기 그림 저장',
  'file:print': 'print 인쇄 프린트',
  'view:page-panel': 'page panel slides thumbnail 쪽 목록 패널 썸네일',
  'view:dark-pages': 'dark pages night invert 어두운 페이지 다크 종이 야간',
  'view:focus-mode': 'focus reading distraction free 집중 모드 전체 화면 읽기',
  'view:zoom-fit-width': 'fit width zoom 폭 맞춤',
  'view:zoom-fit-page': 'fit page one page zoom 쪽 맞춤 한 페이지',
  'view:slideshow': 'slideshow present deck presentation 슬라이드쇼 발표 프레젠테이션',
  'view:slide-sorter': 'slide sorter overview reorder 슬라이드 정렬 전체 쪽 순서',
  'view:selection-pane': 'selection pane objects layers arrange align 선택 창 개체 목록 레이어 정렬 맞춤',
  'view:grid-guides': 'grid guides crosshair snap 눈금선 안내선 가이드 격자',
  'design:themes': 'design theme color palette font scheme 디자인 테마 색상표 스타일',
  'view:spreadsheet': 'spreadsheet excel xlsx csv sheet formula chart 스프레드시트 엑셀 시트 표 계산 차트',
  'view:presentation': 'presentation ppt pptx slides deck presenter 파워포인트 슬라이드 발표 프레젠테이션',
  'tools:doc-to-deck': 'convert document to slides deck presentation outline headings ppt pptx 문서 슬라이드 변환 만들기 발표 프레젠테이션 개요 제목',
};

export function keywordsForCommand(id: string, label: string, shortcut?: string): string {
  const category = id.split(':')[0] ?? '';
  const extra = TELL_ME_SYNONYMS[id] ?? '';
  return [id.replace(/[:_-]/g, ' '), category, label, shortcut ?? '', extra]
    .filter(Boolean)
    .join(' ');
}

function tokenizeWords(text: string): string[] {
  return text
    .toLowerCase()
    .split(/[\s\-&:./()]+/)
    .filter(Boolean);
}

/**
 * Tell Me ranking algorithm:
 * 0: label (or an alias) starts with query
 * 1: label contains query
 * 2: every query word starts some token in label + keywords
 * 3: full query appears anywhere in keywords
 */
export function rankTellMeMatches(
  query: string,
  entries: readonly TellMeEntry[],
  /** equal ranks: by label (document palette) or in the order given (workspace palettes keep their curated order) */
  tieBreak: 'label' | 'order' = 'label',
): TellMeEntry[] {
  const q = query.trim().toLowerCase();
  if (!q) return [];
  const words = q.split(/\s+/).filter(Boolean);

  const ranked: { rank: number; entry: TellMeEntry }[] = [];
  for (const entry of entries) {
    const label = entry.label.toLowerCase();
    const keywords = entry.keywords.toLowerCase();
    const tokens = tokenizeWords(`${label} ${keywords}`);

    let rank: number | null = null;
    if (label.startsWith(q) || entry.aliases?.some((alias) => alias.toLowerCase().startsWith(q))) rank = 0;
    else if (label.includes(q)) rank = 1;
    else if (words.every((w) => tokens.some((tok) => tok.startsWith(w)))) rank = 2;
    else if (keywords.includes(q)) rank = 3;

    if (rank !== null) ranked.push({ rank, entry });
  }

  const byLabel = tieBreak === 'label';
  ranked.sort((a, b) => a.rank - b.rank || (byLabel ? a.entry.label.localeCompare(b.entry.label) : 0));
  return ranked.map((r) => r.entry);
}

export function loadRecentTellMeIds(mode: AppMode = 'document'): string[] {
  try {
    const raw = globalThis.localStorage?.getItem(recentStorageKey(mode));
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed)
      ? parsed.filter((x): x is string => typeof x === 'string').slice(0, MAX_RECENT_IDS)
      : [];
  } catch {
    return [];
  }
}

export function recordRecentTellMeId(id: string, mode: AppMode = 'document'): string[] {
  const next = [id, ...loadRecentTellMeIds(mode).filter((item) => item !== id)].slice(0, MAX_RECENT_IDS);
  try {
    globalThis.localStorage?.setItem(recentStorageKey(mode), JSON.stringify(next));
  } catch {
    // Ignore storage quota issues.
  }
  return next;
}
