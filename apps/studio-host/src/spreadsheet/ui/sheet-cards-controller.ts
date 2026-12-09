import { setCellFromUserInput } from '../engine/cell-edit';
import { renderCardsView } from './sheet-cards';
import type { SheetHostContext } from './sheet-host-context';

export interface SheetCardsController {
  element: HTMLElement;
  /** Show/hide the card list instead of the grid. */
  toggle(): void;
  /** Re-render the cards (only while they are open). */
  render(): void;
}

export function createCardsController(ctx: SheetHostContext): SheetCardsController {
  const { state } = ctx;
  const element = document.createElement('div');
  element.id = 'hop-sh-cards';
  element.className = 'hop-sh-cards';
  element.hidden = true;

  const setOpen = (open: boolean) => {
    state.cardsOpen = open;
    state.openCardRow = null;
    element.hidden = !open;
    if (ctx.parts.grid) ctx.parts.grid.scrollEl.hidden = open;
    ctx.sync(false);
  };

  return {
    element,
    toggle: () => setOpen(!state.cardsOpen),
    render() {
      renderCardsView(element, ctx.sheet(), state.openCardRow, (nextRow) => {
        state.openCardRow = nextRow;
        ctx.sync(false);
      }, {
        onCommitCell: (row, col, raw) => {
          ctx.commitHistory();
          setCellFromUserInput(ctx.sheet(), row, col, raw);
          ctx.sync(false);
        },
        onClose: () => setOpen(false),
      });
    },
  };
}
