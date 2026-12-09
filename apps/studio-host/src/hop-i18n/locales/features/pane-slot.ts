import { defineFeatureCatalog } from '../define';

/** One visible side pane per document row (side canvas vs side sheet): notice shown when the other pane is parked. */
export const { ko, en } = defineFeatureCatalog(
  {
    'hop.paneSlot.parked': '열려 있던 다른 옆 창은 잠시 숨겼습니다. 이 창을 닫으면 작업 내용 그대로 다시 나타납니다.',
  },
  {
    'hop.paneSlot.parked': 'The other side pane is hidden for now. It comes back, with your work, when you close this one.',
  },
);
