/**
 * Font family picker + size field as one unit: the ribbon and the inspector both show it, both fed by the same host.
 * `sync(style)` pushes the selected text object's state in; no state of its own.
 */
import type { FontGroup } from '../model/slide-fonts';
import type { TextStyleState } from '../model/slide-text-style';
import { createFontPicker, type FontPicker } from './slide-font-picker';
import { createSizeControl, type SizeControl } from './slide-size-control';

/** What the host offers to the family / size controls (ribbon, inspector, mobile action bar). */
export interface TextControlsHost {
  /** a family name or a theme value of `model/slide-fonts.ts` */
  setFontFamily(value: string): void;
  setFontSize(size: number): void;
  getFontGroups(): FontGroup[];
}

export interface TextControls {
  family: FontPicker;
  size: SizeControl;
  sync(style: TextStyleState | null): void;
  destroy(): void;
}

export function createTextControls(host: TextControlsHost): TextControls {
  const family = createFontPicker({ getGroups: () => host.getFontGroups(), onPick: (value) => host.setFontFamily(value) });
  const size = createSizeControl((value) => host.setFontSize(value));
  return {
    family,
    size,
    sync(style) {
      family.setState({ family: style?.family ?? '', mixed: style?.familyMixed ?? false, disabled: style === null });
      size.setState({ size: style?.size ?? null, mixed: style?.sizeMixed ?? false, disabled: style === null });
    },
    destroy() {
      family.destroy();
      size.destroy();
    },
  };
}
