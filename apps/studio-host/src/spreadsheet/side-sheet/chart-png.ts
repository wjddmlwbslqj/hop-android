/**
 * Hi-res PNG of a chart spec for callers that put the chart into a document / canvas (side sheet "insert as picture").
 * Uses the same SVG as the live preview (`buildChartSvgMarkup`) through the shared rasterizer.
 */
import type { ChartSpec } from '../../charts/chart-spec';
import { renderChartSpecToPngBytes } from '../../presentation/ui/slide-shapes-svg';
import { DEFAULT_PREVIEW_SIZE } from './chart-data';

export interface ChartPngOptions {
  /** Logical size (aspect of the picture). Default 640 x 380, the side sheet preview. */
  width?: number;
  height?: number;
  /** Pixel density multiplier. Default 3 (1920 x 1140 for the default size), clamped by the rasterizer. */
  scale?: number;
  /** White rounded card around the chart. Default true. */
  frame?: boolean;
}

export interface ChartPngResult {
  bytes: Uint8Array;
  /** Pixel size of the PNG. */
  widthPx: number;
  heightPx: number;
  /** Logical size that was rendered. */
  width: number;
  height: number;
}

export async function renderSideSheetChartPng(spec: ChartSpec, options: ChartPngOptions = {}): Promise<ChartPngResult> {
  const width = options.width ?? DEFAULT_PREVIEW_SIZE.width;
  const height = options.height ?? DEFAULT_PREVIEW_SIZE.height;
  const result = await renderChartSpecToPngBytes(spec, { width, height, scale: options.scale ?? 3, frame: options.frame });
  return { bytes: result.bytes, widthPx: result.pixelWidth, heightPx: result.pixelHeight, width, height };
}
