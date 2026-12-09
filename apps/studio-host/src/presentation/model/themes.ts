import { CHART_PALETTE } from '../../charts/chart-palette';
import { TABLE_HEADER_STYLE } from '../../core/hop-brand-colors';

export type SlideThemeId = 'clean' | 'executive' | 'midnight' | 'emerald' | 'coral' | 'minimal';

export interface SlideTheme {
  id: SlideThemeId;
  nameKo: string;
  nameEn: string;
  bg: string;
  bgGradient?: { from: string; to: string; angleDeg: number };
  surface: string;
  titleColor: string;
  bodyColor: string;
  mutedColor: string;
  accent1: string;
  accent2: string;
  accent3: string;
  shapeFill: string;
  shapeStroke: string;
  tableHeaderBg: string;
  tableHeaderText: string;
  tableStripeBg: string;
  headingFont: string;
  bodyFont: string;
}

export const SLIDE_THEMES: readonly SlideTheme[] = [
  {
    id: 'clean',
    nameKo: 'HOP 클래식',
    nameEn: 'HOP Classic',
    bg: '#FFFFFF',
    surface: '#F8FAFC',
    titleColor: '#0F172A',
    bodyColor: '#334155',
    mutedColor: '#64748B',
    // The default theme IS the shared HOP palette (charts, PPTX accents) and table header look.
    accent1: CHART_PALETTE[0],
    accent2: CHART_PALETTE[1],
    accent3: CHART_PALETTE[2],
    shapeFill: '#EEF2FF',
    shapeStroke: CHART_PALETTE[0],
    tableHeaderBg: TABLE_HEADER_STYLE.bg,
    tableHeaderText: TABLE_HEADER_STYLE.text,
    tableStripeBg: '#F5F8FE',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
  {
    id: 'executive',
    nameKo: '이그제큐티브 네이비',
    nameEn: 'Executive Navy',
    bg: '#F8FAFC',
    bgGradient: { from: '#FFFFFF', to: '#E2E8F0', angleDeg: 135 },
    surface: '#FFFFFF',
    titleColor: '#0F2544',
    bodyColor: '#1E293B',
    mutedColor: '#475569',
    accent1: '#1B365D',
    accent2: '#0284C7',
    accent3: '#D97706',
    shapeFill: '#E0F2FE',
    shapeStroke: '#1B365D',
    tableHeaderBg: '#1B365D',
    tableHeaderText: '#FFFFFF',
    tableStripeBg: '#EFF6FF',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
  {
    id: 'midnight',
    nameKo: '미드나이트 다크',
    nameEn: 'Midnight Dark',
    bg: '#0F172A',
    bgGradient: { from: '#0F172A', to: '#1E1B4B', angleDeg: 145 },
    surface: '#1E293B',
    titleColor: '#F8FAFC',
    bodyColor: '#E2E8F0',
    mutedColor: '#94A3B8',
    accent1: '#38BDF8',
    accent2: '#A78BFA',
    accent3: '#34D399',
    shapeFill: '#1E293B',
    shapeStroke: '#38BDF8',
    tableHeaderBg: '#0369A1',
    tableHeaderText: '#FFFFFF',
    tableStripeBg: '#1E293B',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
  {
    id: 'emerald',
    nameKo: '에메랄드 모던',
    nameEn: 'Emerald Modern',
    bg: '#F7FBF9',
    surface: '#FFFFFF',
    titleColor: '#064E3B',
    bodyColor: '#1F2937',
    mutedColor: '#4B5563',
    accent1: '#059669',
    accent2: '#0D9488',
    accent3: '#2563EB',
    shapeFill: '#D1FAE5',
    shapeStroke: '#059669',
    tableHeaderBg: '#065F46',
    tableHeaderText: '#FFFFFF',
    tableStripeBg: '#ECFDF5',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
  {
    id: 'coral',
    nameKo: '코랄 피치',
    nameEn: 'Coral Pitch',
    bg: '#FFFBF7',
    bgGradient: { from: '#FFFBF7', to: '#FFE8DC', angleDeg: 135 },
    surface: '#FFFFFF',
    titleColor: '#431407',
    bodyColor: '#44403C',
    mutedColor: '#78716C',
    accent1: '#EA580C',
    accent2: '#DB2777',
    accent3: '#0D9488',
    shapeFill: '#FFEDD5',
    shapeStroke: '#EA580C',
    tableHeaderBg: '#C2410C',
    tableHeaderText: '#FFFFFF',
    tableStripeBg: '#FFF7ED',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
  {
    id: 'minimal',
    nameKo: '미니멀 스톤',
    nameEn: 'Minimal Stone',
    bg: '#FAFAFA',
    surface: '#FFFFFF',
    titleColor: '#18181B',
    bodyColor: '#3F3F46',
    mutedColor: '#71717A',
    accent1: '#18181B',
    accent2: '#52525B',
    accent3: CHART_PALETTE[1],
    shapeFill: '#F4F4F5',
    shapeStroke: '#52525B',
    tableHeaderBg: '#27272A',
    tableHeaderText: '#FFFFFF',
    tableStripeBg: '#F4F4F5',
    headingFont: '맑은 고딕',
    bodyFont: '맑은 고딕',
  },
];

export function getSlideTheme(id?: string): SlideTheme {
  return SLIDE_THEMES.find((theme) => theme.id === id) ?? SLIDE_THEMES[0];
}
