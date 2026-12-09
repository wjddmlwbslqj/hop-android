/**
 * One visible side pane per container (wire-02). The document row hosts two kinds of side pane: the side canvas
 * (diagram) pane and the shared side sheet (table / chart data). Side by side they crushed the page to ~72 px, so the
 * container behaves like a stack: opening a pane PARKS (hides, never closes) the panes that are visible, and closing
 * the top pane brings back the pane right below it if this module parked it. Parking keeps unsaved work in either pane; nothing is discarded.
 *
 *   const parked = enterPaneSlot(container, paneElement);   // > 0: tell the user the other pane is kept
 *   raisePaneSlot(container, paneElement);                  // "open" again while parked: bring it back to the front
 *   leavePaneSlot(container, paneElement);                  // on close / destroy
 *
 * A pane its owner hid on purpose (the canvas hides itself while its own chart data sheet is open) is never parked or
 * restored here: only panes this module hid are shown again. Pure apart from writing `hidden`, so Vitest covers it.
 */

export interface SlotPane {
  /** `HTMLElement.hidden` (boolean, or "until-found" which also counts as hidden) */
  hidden: boolean | string;
}

interface Slot {
  /** open order, last = front */
  stack: SlotPane[];
  /** panes this module hid; only these are restored */
  parked: Set<SlotPane>;
}

const slots = new WeakMap<object, Slot>();

function slotOf(container: object): Slot {
  let slot = slots.get(container);
  if (!slot) {
    slot = { stack: [], parked: new Set() };
    slots.set(container, slot);
  }
  return slot;
}

function parkOthers(slot: Slot, front: SlotPane): number {
  let count = 0;
  for (const pane of slot.stack) {
    if (pane === front || pane.hidden) continue;
    pane.hidden = true;
    slot.parked.add(pane);
    count += 1;
  }
  return count;
}

function moveToFront(slot: Slot, pane: SlotPane): void {
  const index = slot.stack.indexOf(pane);
  if (index >= 0) slot.stack.splice(index, 1);
  slot.stack.push(pane);
}

/** Registers `pane` as the front pane of `container`; returns how many visible panes were parked. */
export function enterPaneSlot(container: object, pane: SlotPane): number {
  const slot = slotOf(container);
  moveToFront(slot, pane);
  return parkOthers(slot, pane);
}

/** Brings a registered pane back to the front (shows it if this module parked it); returns how many were parked. */
export function raisePaneSlot(container: object, pane: SlotPane): number {
  const slot = slots.get(container);
  if (!slot || !slot.stack.includes(pane)) return 0;
  if (slot.parked.delete(pane)) pane.hidden = false;
  moveToFront(slot, pane);
  return parkOthers(slot, pane);
}

/** Unregisters `pane`; if it was the front pane, the most recent pane parked by this module is shown again. */
export function leavePaneSlot(container: object, pane: SlotPane): SlotPane | null {
  const slot = slots.get(container);
  if (!slot) return null;
  const index = slot.stack.indexOf(pane);
  if (index < 0) return null;
  const wasFront = index === slot.stack.length - 1;
  slot.stack.splice(index, 1);
  slot.parked.delete(pane);
  if (!wasFront) return null;
  // only the pane right below comes back; one its owner hid (canvas behind its chart sheet) is shown by that owner
  const next = slot.stack[slot.stack.length - 1];
  if (!next || !slot.parked.delete(next)) return null;
  next.hidden = false;
  return next;
}

/** Panes registered for `container`, front last (tests / diagnostics). */
export function paneSlotStack(container: object): readonly SlotPane[] {
  return slots.get(container)?.stack ?? [];
}
