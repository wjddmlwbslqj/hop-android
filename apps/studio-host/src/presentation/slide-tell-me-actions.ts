/**
 * Tell Me actions of the slide workspace: one entry per `SLIDE_COMMAND_IDS` id.
 *
 * The label of every entry is the id's own `labelKey` from `slide-command-ids.ts`, so a new id appears in the palette
 * the moment it is added to `SLIDE_COMMANDS`. What this table adds is what people TYPE for it (ko + en keywords), the
 * readable category, the shortcut and the precondition. `slide-tell-me-actions.test.ts` lists the ids that still lack
 * a row; an id without one is offered with generic keywords.
 */
import type { ActionCategory, ActionNeed, ModeActionDef } from '../host/wordcraft/tell-me-modes';
import { SLIDE_COMMANDS, type SlideCommandId } from './slide-command-ids';

interface SlideActionRow {
  keywords: string;
  category: ActionCategory;
  shortcut?: string;
  needs?: ActionNeed;
  aliases?: readonly string[];
}

export const SLIDE_ACTION_ROWS: Readonly<Partial<Record<SlideCommandId, SlideActionRow>>> = {
  'slide:find': { category: 'edit', shortcut: 'Ctrl+F', keywords: '찾기 검색 find search lookup' },
  'slide:replace': { category: 'edit', shortcut: 'Ctrl+H', keywords: '바꾸기 찾아 바꾸기 치환 replace substitute' },
  'slide:outline': { category: 'view', keywords: '개요 대본 발표자 노트 목차 패널 outline script speaker notes panel' },
  'slide:undo': { category: 'edit', shortcut: 'Ctrl+Z', keywords: '실행 취소 되돌리기 undo revert' },
  'slide:redo': { category: 'edit', shortcut: 'Ctrl+Y', keywords: '다시 실행 redo repeat' },
  'slide:new': { category: 'slide', keywords: '새 슬라이드 추가 만들기 페이지 new add create slide page' },
  'slide:duplicate': { category: 'slide', keywords: '슬라이드 복제 복사 duplicate copy clone slide' },
  'slide:delete': { category: 'slide', needs: 'many-slides', keywords: '슬라이드 삭제 지우기 제거 delete remove slide' },
  'slide:next': { category: 'slide', needs: 'next-slide', keywords: '다음 슬라이드 이동 next slide forward go' },
  'slide:previous': { category: 'slide', needs: 'prev-slide', keywords: '이전 슬라이드 이동 previous back slide go' },
  'slide:edit-object': { category: 'object', needs: 'object', keywords: '개체 편집 내용 수정 텍스트 edit object content text modify' },
  'slide:delete-object': { category: 'object', needs: 'object', keywords: '개체 삭제 지우기 제거 delete remove object' },
  'slide:duplicate-object': { category: 'object', needs: 'object', keywords: '개체 복제 복사 duplicate copy clone object' },
  'slide:copy-object': { category: 'object', needs: 'object', keywords: '개체 복사 copy object clipboard' },
  'slide:paste-object': { category: 'object', keywords: '개체 붙여넣기 paste object clipboard' },
  'slide:bring-to-front': { category: 'object', needs: 'object', keywords: '맨 앞으로 가져오기 순서 앞 front bring forward arrange order' },
  'slide:send-to-back': { category: 'object', needs: 'object', keywords: '맨 뒤로 보내기 순서 뒤 back send backward arrange order' },
  'slide:insert-text-box': { category: 'insert', keywords: '텍스트 상자 글상자 삽입 추가 text box insert add' },
  'slide:insert-table': { category: 'insert', keywords: '표 삽입 테이블 시트 table insert grid sheet' },
  'slide:insert-chart': { category: 'insert', keywords: '차트 그래프 삽입 만들기 chart graph insert create plot' },
  'slide:bold': { category: 'text', needs: 'text-object', keywords: '굵게 진하게 bold strong' },
  'slide:italic': { category: 'text', needs: 'text-object', keywords: '기울임 이탤릭 italic slant' },
  'slide:underline': { category: 'text', needs: 'text-object', keywords: '밑줄 underline' },
  'slide:strikethrough': { category: 'text', needs: 'text-object', keywords: '취소선 strikethrough strike' },
  'slide:font-family': { category: 'text', needs: 'text-object', keywords: '글꼴 폰트 서체 글씨체 바꾸기 font family typeface change' },
  'slide:font-size': { category: 'text', needs: 'text-object', keywords: '글자 크기 글꼴 크기 포인트 pt font size points' },
  'slide:format-painter': { category: 'text', needs: 'text-object', keywords: '서식 복사 서식 붙여넣기 서식 브러시 format painter copy format brush' },
  'slide:bullet': { category: 'text', needs: 'text-object', keywords: '글머리 기호 목록 불릿 점 bullet list bulleted points' },
  'slide:print': { category: 'file', shortcut: 'Ctrl+P', keywords: '인쇄 PDF 유인물 출력 프린터 print pdf handout printer' },
  'slide:dark-mode': { category: 'view', keywords: '어두운 모드 다크 야간 어둡게 배경 dark mode night theme' },
  'slide:focus-mode': { category: 'view', keywords: '집중 모드 포커스 방해 없이 전체 화면 focus mode distraction free' },
  'slide:font-up': { category: 'text', needs: 'text-object', keywords: '글자 크기 크게 키우기 font size larger bigger increase' },
  'slide:font-down': { category: 'text', needs: 'text-object', keywords: '글자 크기 작게 줄이기 font size smaller decrease' },
  'slide:sorter': { category: 'view', keywords: '슬라이드 정렬 보기 전체 보기 순서 sorter overview reorder grid' },
  'slide:grid': { category: 'view', keywords: '눈금선 격자 안내선 가이드 grid guides snap' },
  'slide:inspector': { category: 'view', keywords: '속성 창 서식 인스펙터 inspector properties pane format' },
  'slide:start-show': {
    category: 'show',
    shortcut: 'F5',
    aliases: ['present', 'presentation', 'slideshow', 'slide show', '발표', '프레젠테이션', '슬라이드쇼', '슬라이드 쇼'],
    keywords: '발표 슬라이드 쇼 프레젠테이션 처음부터 시작 present slideshow slide show presentation start',
  },
  'slide:start-current': {
    category: 'show',
    shortcut: 'Shift+F5',
    aliases: ['present', '발표'],
    keywords: '발표 현재 슬라이드부터 여기서부터 시작 present current from here slideshow start',
  },
  'slide:export-pptx': { category: 'file', keywords: 'PPTX 저장 내보내기 파워포인트 save export powerpoint ppt' },
  'slide:convert-format': { category: 'file', keywords: '형식 변환 다른 형식으로 저장 PPT PPTX 파워포인트 97 convert format save as legacy' },
  'slide:export-png': { category: 'file', keywords: 'PNG 이미지 그림 저장 현재 슬라이드 내보내기 image picture save export current' },
  'slide:stats': { category: 'tools', keywords: '통계 슬라이드 수 글자 수 발표 시간 stats statistics count words talk time duration' },
  'slide:read-aloud': { category: 'tools', keywords: '소리 내어 읽기 소리내어 낭독 음성 읽어주기 read aloud tts speech voice speak' },
  'slide:stop-read-aloud': { category: 'tools', needs: 'reading', keywords: '읽기 중지 정지 멈춤 stop read aloud tts speech' },
  'slide:export-markdown': { category: 'file', keywords: '마크다운 내보내기 문서 텍스트 md export markdown text outline' },
  'slide:export-handout': { category: 'file', keywords: '유인물 핸드아웃 문서 워드 한글 인쇄 handout export word document print notes' },
  'slide:export-png-zip': { category: 'file', keywords: 'PNG ZIP 모든 슬라이드 이미지 압축 내보내기 export all slides images zip' },
};

/** Words for an id that has no row yet; still offered so a new command is never lost. */
function fallbackRow(id: string): SlideActionRow {
  return { category: 'slide', keywords: id.replace(/[:_-]/g, ' ') };
}

export function buildSlideActionDefs(): ModeActionDef[] {
  return SLIDE_COMMANDS.map((spec) => ({
    id: spec.id,
    labelKey: spec.labelKey,
    ...(SLIDE_ACTION_ROWS[spec.id] ?? fallbackRow(spec.id)),
  }));
}
