import { describe, expect, it } from 'vitest';
import { enterPaneSlot, leavePaneSlot, paneSlotStack, raisePaneSlot, type SlotPane } from './pane-slot';

const pane = (): SlotPane => ({ hidden: false });
const visible = (...panes: SlotPane[]) => panes.map((p) => !p.hidden);

describe('pane slot (one visible side pane per container, wire-02)', () => {
  it('canvas then table sheet: the canvas is parked, comes back when the sheet closes', () => {
    const row = {};
    const canvas = pane();
    const sheet = pane();
    expect(enterPaneSlot(row, canvas)).toBe(0);
    expect(enterPaneSlot(row, sheet)).toBe(1);
    expect(visible(canvas, sheet)).toEqual([false, true]);
    expect(leavePaneSlot(row, sheet)).toBe(canvas);
    expect(visible(canvas)).toEqual([true]);
    expect(paneSlotStack(row)).toEqual([canvas]);
  });

  it('table sheet then canvas: the sheet is parked, comes back when the canvas closes', () => {
    const row = {};
    const sheet = pane();
    const canvas = pane();
    enterPaneSlot(row, sheet);
    expect(enterPaneSlot(row, canvas)).toBe(1);
    expect(visible(sheet, canvas)).toEqual([false, true]);
    leavePaneSlot(row, canvas);
    expect(visible(sheet)).toEqual([true]);
  });

  it('diagram -> its own chart data sheet -> back: the owner-hidden canvas is neither parked nor restored here', () => {
    const row = {};
    const canvas = pane();
    enterPaneSlot(row, canvas);
    canvas.hidden = true; // the canvas controller hides its pane while the chart sheet is open
    const chart = pane();
    expect(enterPaneSlot(row, chart)).toBe(0);
    expect(leavePaneSlot(row, chart)).toBeNull();
    expect(canvas.hidden).toBe(true); // the owner shows it again (canvas-controller onClose)
  });

  it('table parked by the canvas stays parked while the canvas edits a chart, returns after the canvas closes', () => {
    const row = {};
    const table = pane();
    const canvas = pane();
    enterPaneSlot(row, table);
    enterPaneSlot(row, canvas);
    canvas.hidden = true;
    const chart = pane();
    enterPaneSlot(row, chart);
    expect(visible(table, canvas, chart)).toEqual([false, false, true]);
    leavePaneSlot(row, chart);
    expect(table.hidden).toBe(true);
    canvas.hidden = false;
    leavePaneSlot(row, canvas);
    expect(table.hidden).toBe(false);
  });

  it('asking for a parked pane again brings it to the front and parks the other one', () => {
    const row = {};
    const canvas = pane();
    const sheet = pane();
    enterPaneSlot(row, canvas);
    enterPaneSlot(row, sheet);
    expect(raisePaneSlot(row, canvas)).toBe(1);
    expect(visible(canvas, sheet)).toEqual([true, false]);
    leavePaneSlot(row, canvas);
    expect(sheet.hidden).toBe(false);
  });

  it('closing a pane that is not in front restores nothing; other containers are independent', () => {
    const row = {};
    const slideMain = {};
    const canvas = pane();
    const sheet = pane();
    const slideSheet = pane();
    enterPaneSlot(row, canvas);
    enterPaneSlot(row, sheet);
    expect(enterPaneSlot(slideMain, slideSheet)).toBe(0);
    expect(leavePaneSlot(row, canvas)).toBeNull();
    expect(visible(sheet, slideSheet)).toEqual([true, true]);
    expect(leavePaneSlot(row, pane())).toBeNull();
    expect(raisePaneSlot({}, sheet)).toBe(0);
  });
});
