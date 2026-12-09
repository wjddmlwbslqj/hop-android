import { defineFeatureCatalog } from '../define';

// 슬라이드 보기 모드(어두운 모드·집중 모드): presentation/ui/slide-view-modes.ts, slide-ribbon-view.ts
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.slideView.darkMode': '어두운 모드',
    'hop.slideView.darkModeTip': '슬라이드 작업 화면을 어두운 배경으로 바꿉니다 (슬라이드에 지정한 색은 그대로 유지)',
    'hop.slideView.focusMode': '집중 모드',
    'hop.slideView.focusModeTip': '리본과 슬라이드 목록을 숨기고 슬라이드를 넓게 봅니다 (Esc로 돌아가기)',
    'hop.slideView.exitFocus': '집중 모드 끝내기',
    'hop.slideView.exitFocusTip': '집중 모드를 끝내고 도구 모음을 다시 표시합니다 (Esc)',
    'hop.slideView.cmdDarkMode': '슬라이드 어두운 모드 켜기/끄기',
    'hop.slideView.cmdFocusMode': '슬라이드 집중 모드 켜기/끄기',
  },
  {
    'hop.slideView.darkMode': 'Dark mode',
    'hop.slideView.darkModeTip': 'Show the slide workspace on a dark background (colors you set on slides are kept)',
    'hop.slideView.focusMode': 'Focus mode',
    'hop.slideView.focusModeTip': 'Hide the ribbon and slide list to see more of the slide (Esc to return)',
    'hop.slideView.exitFocus': 'Exit focus mode',
    'hop.slideView.exitFocusTip': 'Leave focus mode and show the toolbars again (Esc)',
    'hop.slideView.cmdDarkMode': 'Toggle slide dark mode',
    'hop.slideView.cmdFocusMode': 'Toggle slide focus mode',
  },
);
