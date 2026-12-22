/**
 * Open / save / export side of the slide host: deck replacement (samples, PPTX/PPT bytes, `openDeck`),
 * PPTX + PNG export, and "insert slide into document".
 */
import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { showToast } from '@/upstream/ui';
import { isLegacyPptOleBytes, presentationExtFromName } from '../io/presentation-files';
import { readLegacyPptBytes } from '../io/ppt-legacy-read';
import { fileNameWithinLimit } from '../io/file-name';
import { buildImportNotice, buildSkippedImagesNotice } from '../io/pptx-import-notice';
import { readPptxWithReport } from '../io/pptx-read';
import { writePptxBytes, writePptxWithReport } from '../io/pptx-write';
import { convertSlideFormat, slideConversionTarget } from './slide-format-convert';
import { createSampleDeck, type SampleDeckId } from '../model/sample-decks';
import type { PresentationDeck } from '../model/slide-model';
import { describeSlideTitle } from '../model/slide-text';
import type { SlideHostState } from './slide-host-state';
import type { OpenDeckOptions, PresentationHostOptions } from './slide-host-types';
import { renderSlideToPngBytes } from './slide-shapes-svg';

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

export function downloadBlob(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

/** Hand bytes to the user: Android share sheet when available, otherwise a browser download. */
export function deliverFile(bytes: Uint8Array, fileName: string, mime: string): void {
  if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, fileName, mime, 'share')) return;
  downloadBlob(bytes, fileName, mime);
}

export interface SlideFilesDeps {
  state: SlideHostState;
  lang: () => 'ko' | 'en';
  /** make the workspace visible (also re-renders) */
  show: () => void;
  /** re-render after a deck swap while already visible */
  sync: () => void;
  options: Pick<PresentationHostOptions, 'onInsertSlideIntoDocument' | 'confirmDiscard' | 'onSaveBytes' | 'onDeckReset'>;
}

export interface SlideFiles {
  /** replace the deck with a sample and re-render (workspace already visible) */
  loadSample(id: SampleDeckId): void;
  openBlank(): void;
  openSample(id: SampleDeckId): void;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
  openDeck(deck: PresentationDeck, opts?: OpenDeckOptions): Promise<boolean>;
  exportPptx(): Promise<void>;
  exportPng(): Promise<void>;
  exportPptxBytes(): Promise<Uint8Array>;
  /** "convert format": save as .pptx when the deck came from a .ppt, otherwise as .ppt (with loss notices) */
  convertFormat(): void;
  conversionTarget(): 'ppt' | 'pptx';
  insertSlideIntoDocument(): Promise<void>;
}

export function createSlideFiles(deps: SlideFilesDeps): SlideFiles {
  const { state, lang, show, sync, options } = deps;
  let legacySource: Uint8Array | null = null;
  const convertDeps = { getDeck: () => state.getDeck(), getLegacySource: () => legacySource, deliver: deliverFile };

  const files: SlideFiles = {
    loadSample(id) {
      legacySource = null;
      options.onDeckReset?.();
      state.replaceDeck(createSampleDeck(id, lang()));
      sync();
    },
    openBlank() {
      legacySource = null;
      options.onDeckReset?.();
      state.replaceDeck(createSampleDeck('blank', lang()));
      show();
    },
    openSample(id) {
      legacySource = null;
      options.onDeckReset?.();
      state.replaceDeck(createSampleDeck(id, lang()));
      show();
    },
    async openFileBytes(bytes, fileName) {
      options.onDeckReset?.();
      const ext = presentationExtFromName(fileName);
      const isLegacy = ext === 'ppt' || isLegacyPptOleBytes(bytes);
      const imported = isLegacy ? null : await readPptxWithReport(bytes, fileName);
      state.replaceDeck(imported ? imported.deck : readLegacyPptBytes(bytes, fileName));
      legacySource = imported ? null : bytes;
      show();
      // ONE message: what was approximated or left out when there is something to say, else the plain "opened"
      const notice = imported ? buildImportNotice(imported.report) : null;
      showToast({ message: notice ?? t('hop.slides.openedFile', { name: fileName }) });
    },
    async openDeck(deck, opts = {}) {
      const confirm = opts.confirmDiscard ?? options.confirmDiscard;
      if (state.isDirty() && confirm && !(await confirm())) return false;
      options.onDeckReset?.();
      if (opts.name) deck.title = opts.name;
      legacySource = null;
      state.replaceDeck(deck, { dirty: opts.markDirty });
      show();
      return true;
    },
    async exportPptx() {
      const deck = state.getDeck();
      const { bytes, report } = await writePptxWithReport(deck);
      const outName = fileNameWithinLimit(deck.title, 'presentation', 'pptx');
      if (await options.onSaveBytes?.(bytes, outName)) {
        state.markClean();
        return;
      }
      deliverFile(bytes, outName, PPTX_MIME);
      state.markClean();
      showToast({ message: buildSkippedImagesNotice(report.skippedImages) ?? t('hop.status.saved') });
    },
    async exportPng() {
      const deck = state.getDeck();
      const rendered = await renderSlideToPngBytes(deck, state.getSlide(), 2);
      deliverFile(rendered.bytes, `slide-${deck.activeSlideIndex + 1}.png`, 'image/png');
      showToast({ message: t('hop.status.saved') });
    },
    exportPptxBytes: () => writePptxBytes(state.getDeck()),
    convertFormat: () => convertSlideFormat(convertDeps),
    conversionTarget: () => slideConversionTarget(convertDeps),
    async insertSlideIntoDocument() {
      const deck = state.getDeck();
      const slide = state.getSlide();
      const rendered = await renderSlideToPngBytes(deck, slide, 2);
      // doc-09: a generated placeholder label ("Slide 3") says nothing to a screen reader; no description is better
      const headline = describeSlideTitle(slide);
      await options.onInsertSlideIntoDocument({
        title: `${deck.title} (${deck.activeSlideIndex + 1})`,
        altText: headline.source === 'placeholder' ? '' : headline.text,
        dataUrl: rendered.dataUrl,
        bytes: rendered.bytes,
        widthPt: deck.slideWidthPt,
        heightPt: deck.slideHeightPt,
      });
    },
  };
  return files;
}
