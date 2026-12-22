import type { DesktopBridgeApi, RecentDocument } from '@/core/tauri-bridge';
import { parsePreviewSvg } from '@/ui/preview-svg';
import { detectDesktopPlatform } from '../core/platform';
import { beginLoadingOverlay, yieldToNextPaint } from './loading-overlay';
import { t } from '../hop-i18n';

import {
  DOCUMENT_TEMPLATES,
  type DocumentTemplateId,
} from '../host/wordcraft/document-templates';
import {
  providerLabelKey,
  type DriveMountSummary,
} from '../drive/drive-types';
import type { SampleWorkbookId } from '../spreadsheet/engine/sample-workbooks';
import type { SampleDeckId } from '../presentation/model/sample-decks';

type HomeScreenBridge = Partial<Pick<
  DesktopBridgeApi,
  'listRecentDocuments' | 'openDocumentByPath' | 'renderDocumentPreview'
>>;
const RECENT_DOCUMENTS_PER_PAGE = 5;

interface HomeScreenActions {
  openFile(): void;
  createNewDocument(): void;
  createNewDocxDocument?: () => void;
  createFromTemplate?: (templateId: DocumentTemplateId, format: 'docx' | 'hwp') => void;
  openSpreadsheet?: (sampleId?: SampleWorkbookId) => void;
  openPresentation?: (sampleId?: SampleDeckId) => void;
  listMountedDrives?: () => Promise<DriveMountSummary[]>;
  openDriveExplorer?: (mountId?: string) => void;
  connectNewDrive?: () => void;
  onBeforeDocumentReplace?: () => void;
  onDocumentLoaded(payload: unknown): void;
  setMessage(message: string): void;
}

export class HomeScreen {
  private root: HTMLElement;
  private driveSection: HTMLElement;
  private driveGrid: HTMLElement;
  private recentSection: HTMLElement;
  private recentTrack: HTMLElement;
  private recentHint: HTMLElement;
  private recentPagination: HTMLElement;
  private recentPageLabel: HTMLElement;
  private prevButton: HTMLButtonElement;
  private nextButton: HTMLButtonElement;
  private readonly bridge: HomeScreenBridge;
  private currentPage = 0;
  private recentDocuments: RecentDocument[] = [];
  private templateFormat: 'docx' | 'hwp' = 'docx';

  constructor(
    private container: HTMLElement,
    bridge: unknown,
    private actions: HomeScreenActions,
  ) {
    this.bridge = (bridge && typeof bridge === 'object') ? bridge as HomeScreenBridge : {};
    this.root = this.build();
    this.driveSection = this.root.querySelector('.hop-drive-home-section') as HTMLElement;
    this.driveGrid = this.root.querySelector('.hop-drive-home-grid') as HTMLElement;
    this.recentSection = this.root.querySelector('.home-recent') as HTMLElement;
    this.recentTrack = this.root.querySelector('.home-recent-track') as HTMLElement;
    this.recentHint = this.root.querySelector('.home-recent-hint') as HTMLElement;
    this.recentPagination = this.root.querySelector('.home-recent-pagination') as HTMLElement;
    this.recentPageLabel = this.root.querySelector('.home-recent-page-label') as HTMLElement;
    this.prevButton = this.root.querySelector('.home-recent-page-prev') as HTMLButtonElement;
    this.nextButton = this.root.querySelector('.home-recent-page-next') as HTMLButtonElement;
    this.container.appendChild(this.root);
  }

  async refresh(hasDocument: boolean): Promise<void> {
    this.root.hidden = hasDocument;
    this.container.classList.toggle('home-visible', !hasDocument);
    if (hasDocument) return;

    const [recentDocuments, mountedDrives] = await Promise.all([
      this.loadRecentDocuments(),
      this.loadMountedDrives(),
    ]);
    this.renderMountedDrives(mountedDrives);
    this.renderRecentDocuments(recentDocuments);
  }

  private build(): HTMLElement {
    const root = document.createElement('section');
    root.className = 'home-screen';
    root.hidden = true;
    root.append(
      this.createHero(),
      this.createDriveSection(),
      this.createTemplatesSection(),
      this.createSpreadsheetSection(),
      this.createPresentationSection(),
      this.createRecentSection(),
      this.createDropHint(),
    );
    return root;
  }

  private createDriveSection(): HTMLElement {
    const section = document.createElement('section');
    section.className = 'hop-drive-home-section';
    const header = document.createElement('div');
    header.className = 'home-section-header';
    const heading = document.createElement('h2');
    heading.className = 'home-section-title';
    heading.textContent = t('hop.drive.sectionTitle');
    header.appendChild(heading);

    const hint = document.createElement('p');
    hint.className = 'home-recent-hint';
    hint.textContent = t('hop.drive.sectionHint');

    const grid = document.createElement('div');
    grid.className = 'hop-drive-home-grid';
    section.append(header, hint, grid);
    return section;
  }

  private createPresentationSection(): HTMLElement {
    const section = document.createElement('section');
    section.className = 'home-slide-section';

    const header = document.createElement('div');
    header.className = 'home-section-header';
    const heading = document.createElement('h2');
    heading.className = 'home-section-title';
    heading.textContent = t('hop.slides.title');
    header.appendChild(heading);

    const grid = document.createElement('div');
    grid.className = 'home-slide-grid';
    const samples: Array<{ id: SampleDeckId; icon: string; titleKey: Parameters<typeof t>[0]; descKey: Parameters<typeof t>[0] }> = [
      { id: 'pitch', icon: '🚀', titleKey: 'hop.slides.samplePitch', descKey: 'hop.slides.samplePitchDesc' },
      { id: 'report', icon: '📊', titleKey: 'hop.slides.sampleReport', descKey: 'hop.slides.sampleReportDesc' },
      { id: 'lecture', icon: '🎓', titleKey: 'hop.slides.sampleLecture', descKey: 'hop.slides.sampleLectureDesc' },
    ];
    for (const s of samples) {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'home-slide-card';
      card.dataset.slideSample = s.id;
      const iconEl = document.createElement('span');
      iconEl.className = 'home-template-icon';
      iconEl.textContent = s.icon;
      const titleEl = document.createElement('span');
      titleEl.className = 'home-action-title';
      titleEl.textContent = t(s.titleKey);
      const descEl = document.createElement('span');
      descEl.className = 'home-action-description';
      descEl.textContent = t(s.descKey);
      card.append(iconEl, titleEl, descEl);
      card.addEventListener('click', () => {
        this.actions.openPresentation?.(s.id);
      });
      grid.appendChild(card);
    }

    section.append(header, grid);
    return section;
  }

  private createSpreadsheetSection(): HTMLElement {
    const section = document.createElement('section');
    section.className = 'home-sheet-section';

    const header = document.createElement('div');
    header.className = 'home-section-header';
    const heading = document.createElement('h2');
    heading.className = 'home-section-title';
    heading.textContent = t('hop.sheet.title');
    header.appendChild(heading);

    const grid = document.createElement('div');
    grid.className = 'home-sheet-grid';
    const samples: Array<{ id: SampleWorkbookId; icon: string; titleKey: Parameters<typeof t>[0]; descKey: Parameters<typeof t>[0] }> = [
      { id: 'sales', icon: '📈', titleKey: 'hop.sheet.sampleSales', descKey: 'hop.sheet.sampleSalesDesc' },
      { id: 'budget', icon: '💰', titleKey: 'hop.sheet.sampleBudget', descKey: 'hop.sheet.sampleBudgetDesc' },
      { id: 'grades', icon: '🎓', titleKey: 'hop.sheet.sampleGrades', descKey: 'hop.sheet.sampleGradesDesc' },
    ];
    for (const s of samples) {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'home-sheet-card';
      card.dataset.sheetSample = s.id;
      const iconEl = document.createElement('span');
      iconEl.className = 'home-template-icon';
      iconEl.textContent = s.icon;
      const titleEl = document.createElement('span');
      titleEl.className = 'home-action-title';
      titleEl.textContent = t(s.titleKey);
      const descEl = document.createElement('span');
      descEl.className = 'home-action-description';
      descEl.textContent = t(s.descKey);
      card.append(iconEl, titleEl, descEl);
      card.addEventListener('click', () => {
        this.actions.openSpreadsheet?.(s.id);
      });
      grid.appendChild(card);
    }

    section.append(header, grid);
    return section;
  }

  private createTemplatesSection(): HTMLElement {
    const section = document.createElement('section');
    section.className = 'home-templates';

    const header = document.createElement('div');
    header.className = 'home-section-header';
    const heading = document.createElement('h2');
    heading.className = 'home-section-title';
    heading.textContent = t('hop.templates.sectionTitle');

    const toggleGroup = document.createElement('div');
    toggleGroup.className = 'home-template-format-group';
    toggleGroup.setAttribute('role', 'group');

    const docxBtn = document.createElement('button');
    docxBtn.type = 'button';
    docxBtn.className = 'home-template-fmt-btn is-active';
    docxBtn.dataset.templateFormat = 'docx';
    docxBtn.textContent = 'DOCX';

    const hwpBtn = document.createElement('button');
    hwpBtn.type = 'button';
    hwpBtn.className = 'home-template-fmt-btn';
    hwpBtn.dataset.templateFormat = 'hwp';
    hwpBtn.textContent = 'HWP';

    const syncFormatButtons = () => {
      docxBtn.classList.toggle('is-active', this.templateFormat === 'docx');
      hwpBtn.classList.toggle('is-active', this.templateFormat === 'hwp');
    };
    docxBtn.addEventListener('click', () => {
      this.templateFormat = 'docx';
      syncFormatButtons();
    });
    hwpBtn.addEventListener('click', () => {
      this.templateFormat = 'hwp';
      syncFormatButtons();
    });
    toggleGroup.append(docxBtn, hwpBtn);
    header.append(heading, toggleGroup);

    const grid = document.createElement('div');
    grid.className = 'home-template-grid';
    for (const tpl of DOCUMENT_TEMPLATES) {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'home-template-card';
      card.dataset.templateId = tpl.id;
      const iconEl = document.createElement('span');
      iconEl.className = 'home-template-icon';
      iconEl.textContent = tpl.icon;
      const titleEl = document.createElement('span');
      titleEl.className = 'home-action-title';
      titleEl.textContent = t(tpl.titleKey);
      const descEl = document.createElement('span');
      descEl.className = 'home-action-description';
      descEl.textContent = t(tpl.descKey);
      card.append(iconEl, titleEl, descEl);
      card.addEventListener('click', () => {
        if (this.actions.createFromTemplate) {
          this.actions.createFromTemplate(tpl.id, this.templateFormat);
        } else if (this.templateFormat === 'docx' && this.actions.createNewDocxDocument) {
          this.actions.createNewDocxDocument();
        } else {
          this.actions.createNewDocument();
        }
      });
      grid.appendChild(card);
    }

    section.append(header, grid);
    return section;
  }

  private createHero(): HTMLElement {
    const hero = document.createElement('div');
    hero.className = 'home-hero';
    const title = document.createElement('h1');
    title.className = 'home-title';
    title.textContent = t('hop.home.title');
    const subtitle = document.createElement('p');
    subtitle.className = 'home-subtitle';
    subtitle.textContent = t('hop.home.subtitle');
    const actions = document.createElement('div');
    actions.className = 'home-actions';
    actions.append(
      this.createActionButton(t('hop.home.openTitle'), t('hop.home.openDescription'), () => {
        this.actions.openFile();
      }),
      this.createActionButton(t('hop.home.newTitle'), t('hop.home.newDescription'), () => {
        this.actions.createNewDocument();
      }),
      this.createActionButton(t('hop.home.newDocxTitle'), t('hop.home.newDocxDescription'), () => {
        (this.actions.createNewDocxDocument ?? this.actions.createNewDocument)();
      }),
      this.createActionButton(t('hop.sheet.newActionTitle'), t('hop.sheet.newActionDesc'), () => {
        this.actions.openSpreadsheet?.('blank');
      }),
      this.createActionButton(t('hop.slides.newActionTitle'), t('hop.slides.newActionDesc'), () => {
        this.actions.openPresentation?.('blank');
      }),
    );
    hero.append(title, subtitle, actions);
    return hero;
  }

  private createRecentSection(): HTMLElement {
    const recentSection = document.createElement('section');
    recentSection.className = 'home-recent';
    const recentHeader = document.createElement('div');
    recentHeader.className = 'home-section-header';
    const recentTitle = document.createElement('h2');
    recentTitle.className = 'home-section-title';
    recentTitle.textContent = t('menu.file.label.x625d99');
    const recentPagination = document.createElement('div');
    recentPagination.className = 'home-recent-pagination';
    const prevButton = document.createElement('button');
    prevButton.type = 'button';
    prevButton.className = 'home-recent-page-btn home-recent-page-prev';
    prevButton.textContent = t('hop.home.previous');
    prevButton.addEventListener('click', () => {
      this.changePage(-1);
    });
    const pageLabel = document.createElement('span');
    pageLabel.className = 'home-recent-page-label';
    const nextButton = document.createElement('button');
    nextButton.type = 'button';
    nextButton.className = 'home-recent-page-btn home-recent-page-next';
    nextButton.textContent = t('hop.home.next');
    nextButton.addEventListener('click', () => {
      this.changePage(1);
    });
    recentPagination.append(prevButton, pageLabel, nextButton);
    const recentHint = document.createElement('p');
    recentHint.className = 'home-recent-hint';
    const recentTrack = document.createElement('div');
    recentTrack.className = 'home-recent-track';
    recentHeader.append(recentTitle, recentPagination);
    recentSection.append(recentHeader, recentHint, recentTrack);
    return recentSection;
  }

  private createDropHint(): HTMLElement {
    const dropHint = document.createElement('div');
    dropHint.className = 'home-drop-hint';
    dropHint.textContent = t('hop.home.dropHint');
    return dropHint;
  }

  private createActionButton(label: string, description: string, action: () => void): HTMLButtonElement {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'home-action';
    const title = document.createElement('span');
    title.className = 'home-action-title';
    title.textContent = label;
    const subtitle = document.createElement('span');
    subtitle.className = 'home-action-description';
    subtitle.textContent = description;
    button.append(title, subtitle);
    button.addEventListener('click', action);
    return button;
  }

  private async loadRecentDocuments(): Promise<RecentDocument[]> {
    if (!this.bridge.listRecentDocuments) return [];
    try {
      return await this.bridge.listRecentDocuments();
    } catch (error) {
      console.warn('[home-screen] recent document load failed:', error);
      return [];
    }
  }

  private async loadMountedDrives(): Promise<DriveMountSummary[]> {
    if (!this.actions.listMountedDrives) return [];
    try {
      return await this.actions.listMountedDrives();
    } catch {
      return [];
    }
  }

  private renderMountedDrives(mounts: DriveMountSummary[]): void {
    const show = Boolean(this.actions.openDriveExplorer || this.actions.connectNewDrive);
    this.driveSection.hidden = !show;
    if (!show) return;

    this.driveGrid.replaceChildren();
    for (const mount of mounts) {
      const card = document.createElement('button');
      card.type = 'button';
      card.className = 'hop-drive-home-card';
      const top = document.createElement('div');
      top.className = 'hop-drive-home-card-top';
      const title = document.createElement('span');
      title.className = 'home-action-title';
      title.textContent = mount.name;
      const badge = document.createElement('span');
      badge.className = 'hop-drive-home-badge';
      badge.textContent = mount.connected ? t('hop.drive.connectedBadge') : t(providerLabelKey(mount.kind));
      top.append(title, badge);
      const desc = document.createElement('span');
      desc.className = 'home-action-description';
      desc.textContent = mount.accountLabel
        ? `${t(providerLabelKey(mount.kind))} · ${mount.accountLabel}`
        : t(providerLabelKey(mount.kind));
      card.append(top, desc);
      card.addEventListener('click', () => {
        this.actions.openDriveExplorer?.(mount.id);
      });
      this.driveGrid.appendChild(card);
    }

    if (this.actions.connectNewDrive) {
      const addCard = document.createElement('button');
      addCard.type = 'button';
      addCard.className = 'hop-drive-home-card is-connect';
      const title = document.createElement('span');
      title.className = 'home-action-title';
      title.textContent = t('hop.drive.connectTitle');
      const desc = document.createElement('span');
      desc.className = 'home-action-description';
      desc.textContent = t('hop.drive.connectDesc');
      addCard.append(title, desc);
      addCard.addEventListener('click', () => {
        this.actions.connectNewDrive?.();
      });
      this.driveGrid.appendChild(addCard);
    }
  }

  private renderRecentDocuments(documents: RecentDocument[]): void {
    this.recentDocuments = documents;
    const totalPages = this.totalPages();
    this.currentPage = totalPages === 0 ? 0 : Math.min(this.currentPage, totalPages - 1);
    this.recentTrack.replaceChildren();
    if (documents.length === 0) {
      this.recentSection.classList.add('is-empty');
      this.recentHint.textContent = t('hop.home.recentEmpty');
      this.updatePagination();
      return;
    }

    this.recentSection.classList.remove('is-empty');
    this.recentHint.textContent = t('hop.home.recentHint');

    const pageStart = this.currentPage * RECENT_DOCUMENTS_PER_PAGE;
    const pageItems = documents.slice(pageStart, pageStart + RECENT_DOCUMENTS_PER_PAGE);
    for (const documentInfo of pageItems) {
      this.recentTrack.appendChild(this.createRecentCard(documentInfo));
    }
    for (let index = pageItems.length; index < RECENT_DOCUMENTS_PER_PAGE; index += 1) {
      this.recentTrack.appendChild(this.createPlaceholderCard());
    }
    this.updatePagination();
  }

  private createRecentCard(documentInfo: RecentDocument): HTMLButtonElement {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'home-recent-card';
    const meta = document.createElement('div');
    meta.className = 'home-recent-meta';
    const fileName = document.createElement('div');
    fileName.className = 'home-recent-name';
    fileName.textContent = documentInfo.fileName;

    const filePath = document.createElement('div');
    filePath.className = 'home-recent-path';
    filePath.textContent = documentInfo.path;

    meta.append(fileName, filePath);

    const preview = document.createElement('div');
    preview.className = 'home-recent-preview';
    preview.append(
      this.createPreviewLine('home-preview-line is-wide'),
      this.createPreviewLine('home-preview-line'),
      this.createPreviewLine('home-preview-line is-short'),
      this.createPreviewLine('home-preview-line is-wide'),
      this.createPreviewGrid(),
    );
    void this.loadRecentPreview(preview, documentInfo.path);

    card.append(meta, preview);
    card.addEventListener('click', () => {
      void this.openRecentDocument(documentInfo);
    });
    return card;
  }

  private createPlaceholderCard(): HTMLElement {
    const placeholder = document.createElement('div');
    placeholder.className = 'home-recent-card is-placeholder';
    placeholder.setAttribute('aria-hidden', 'true');
    const meta = document.createElement('div');
    meta.className = 'home-recent-meta';
    const preview = document.createElement('div');
    preview.className = 'home-recent-preview';
    placeholder.append(meta, preview);
    return placeholder;
  }

  private async loadRecentPreview(preview: HTMLElement, path: string): Promise<void> {
    if (!this.bridge.renderDocumentPreview) return;

    try {
      const svgMarkup = await this.bridge.renderDocumentPreview(path);
      const svgNode = parsePreviewSvg(svgMarkup);
      if (!svgNode) return;

      preview.replaceChildren(svgNode);
      preview.classList.add('is-loaded');
    } catch (error) {
      console.warn('[home-screen] recent preview render failed:', error);
    }
  }

  private createPreviewLine(className: string): HTMLElement {
    const line = document.createElement('div');
    line.className = className;
    return line;
  }

  private createPreviewGrid(): HTMLElement {
    const grid = document.createElement('div');
    grid.className = 'home-preview-grid';
    for (let index = 0; index < 6; index += 1) {
      const cell = document.createElement('div');
      cell.className = 'home-preview-cell';
      grid.appendChild(cell);
    }
    return grid;
  }

  private async openRecentDocument(documentInfo: RecentDocument): Promise<void> {
    if (!this.bridge.openDocumentByPath) return;

    const releaseOverlay = beginLoadingOverlay(t('hop.status.loadingFile'));
    try {
      this.actions.setMessage(t('hop.status.loadingFile'));
      await yieldToNextPaint();
      this.actions.onBeforeDocumentReplace?.();
      const shouldPassOpenOptions =
        detectDesktopPlatform() === 'android' || Boolean(documentInfo.cachePath);
      const payload = shouldPassOpenOptions
        ? await this.bridge.openDocumentByPath(documentInfo.path, {
            fileName: documentInfo.fileName,
            cachePath: documentInfo.cachePath,
          })
        : await this.bridge.openDocumentByPath(documentInfo.path);
      if (payload) this.actions.onDocumentLoaded(payload);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      const statusMessage = t('hop.status.fileLoadFailed', { error: message });
      this.actions.setMessage(statusMessage);
      if (
        typeof alert === 'function' &&
        (detectDesktopPlatform() === 'android' ||
          (typeof window !== 'undefined' && window.innerWidth < 768))
      ) {
        alert(statusMessage);
      }
      console.error('[home-screen] recent document open failed:', error);
    } finally {
      releaseOverlay();
    }
  }

  private changePage(direction: -1 | 1): void {
    const nextPage = this.currentPage + direction;
    if (nextPage < 0 || nextPage >= this.totalPages()) return;
    this.currentPage = nextPage;
    this.renderRecentDocuments(this.recentDocuments);
  }

  private updatePagination(): void {
    const totalPages = this.totalPages();
    const hasPages = totalPages > 1;
    this.recentPagination.hidden = !hasPages;
    this.recentPageLabel.textContent = totalPages === 0 ? '' : `${this.currentPage + 1} / ${totalPages}`;
    this.prevButton.disabled = this.currentPage === 0;
    this.nextButton.disabled = totalPages === 0 || this.currentPage >= totalPages - 1;
  }

  private totalPages(): number {
    return Math.ceil(this.recentDocuments.length / RECENT_DOCUMENTS_PER_PAGE);
  }
}
