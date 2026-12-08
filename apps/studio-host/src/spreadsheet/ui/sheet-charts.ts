import { parseRangeRef } from '../engine/cell-ref';
import { getCell, type ChartSpec, type ChartType, type Worksheet } from '../engine/workbook-model';

const SERIES_COLORS = ['#107C41', '#2563EB', '#D97706', '#DC2626', '#7C3AED', '#0891B2'];
const CHART_TYPES: readonly ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];

interface ExtractedSeries {
  categories: string[];
  series: Array<{ name: string; values: number[]; color: string }>;
}

function extractChartData(sheet: Worksheet, dataRange: string): ExtractedSeries {
  const range = parseRangeRef(dataRange);
  if (!range) return { categories: [], series: [] };
  const rows = Math.max(1, range.endRow - range.startRow + 1);
  const cols = Math.max(1, range.endCol - range.startCol + 1);

  if (rows < 2 || cols < 2) {
    const categories: string[] = [];
    const values: number[] = [];
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      const lbl = String(getCell(sheet, r, range.startCol)?.value ?? r + 1);
      const val = Number(getCell(sheet, r, Math.min(range.endCol, range.startCol + 1))?.value ?? 0);
      categories.push(lbl);
      values.push(Number.isFinite(val) ? val : 0);
    }
    return { categories, series: [{ name: 'Series 1', values, color: SERIES_COLORS[0] }] };
  }

  const categories: string[] = [];
  for (let r = range.startRow + 1; r <= range.endRow; r += 1) {
    categories.push(String(getCell(sheet, r, range.startCol)?.value ?? `${r + 1}`));
  }

  const series: ExtractedSeries['series'] = [];
  for (let c = range.startCol + 1; c <= range.endCol; c += 1) {
    const name = String(getCell(sheet, range.startRow, c)?.value ?? `S${c - range.startCol}`);
    const values: number[] = [];
    for (let r = range.startRow + 1; r <= range.endRow; r += 1) {
      const rawVal = getCell(sheet, r, c)?.value;
      const num = typeof rawVal === 'number' && Number.isFinite(rawVal) ? rawVal : Number(rawVal ?? 0);
      values.push(Number.isFinite(num) ? num : 0);
    }
    series.push({
      name,
      values,
      color: SERIES_COLORS[series.length % SERIES_COLORS.length],
    });
  }
  return { categories, series };
}

function createSvgEl<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number>): SVGElementTagNameMap[K] {
  const el = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [k, v] of Object.entries(attrs)) {
    el.setAttribute(k, String(v));
  }
  return el;
}

function renderChartSvg(spec: ChartSpec, data: ExtractedSeries, w: number, h: number): SVGSVGElement {
  const svg = createSvgEl('svg', { viewBox: `0 0 ${w} ${h}`, width: '100%', height: '100%' });
  if (data.categories.length === 0 || data.series.length === 0) return svg;

  const padL = 48;
  const padR = 14;
  const padT = 14;
  const padB = 42;
  const plotW = Math.max(40, w - padL - padR);
  const plotH = Math.max(40, h - padT - padB);

  if (spec.type === 'pie' || spec.type === 'doughnut') {
    const vals = data.series[0].values.map((v) => Math.max(0, v));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = w / 2;
    const cy = (h - 24) / 2;
    const r = Math.max(24, Math.min(cx - 24, cy - 12));
    const innerR = spec.type === 'doughnut' ? r * 0.52 : 0;
    let angle = -Math.PI / 2;

    vals.forEach((v, idx) => {
      const slice = (v / total) * Math.PI * 2;
      const end = angle + slice;
      const large = slice > Math.PI ? 1 : 0;
      const x1 = cx + r * Math.cos(angle);
      const y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      let d: string;
      if (innerR > 0) {
        const ix1 = cx + innerR * Math.cos(end);
        const iy1 = cy + innerR * Math.sin(end);
        const ix2 = cx + innerR * Math.cos(angle);
        const iy2 = cy + innerR * Math.sin(angle);
        d = `M ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${innerR} ${innerR} 0 ${large} 0 ${ix2} ${iy2} Z`;
      } else {
        d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`;
      }
      svg.appendChild(createSvgEl('path', {
        d,
        fill: SERIES_COLORS[idx % SERIES_COLORS.length],
        stroke: '#ffffff',
        'stroke-width': 1.5,
      }));
      angle = end;
    });

    data.categories.slice(0, 6).forEach((cat, idx) => {
      const lx = 10 + (idx % 3) * (w / 3);
      const ly = h - 22 + Math.floor(idx / 3) * 12;
      svg.appendChild(createSvgEl('rect', { x: lx, y: ly, width: 8, height: 8, rx: 2, fill: SERIES_COLORS[idx % SERIES_COLORS.length] }));
      const lbl = createSvgEl('text', { x: lx + 11, y: ly + 7, 'font-size': 9, fill: 'currentColor' });
      lbl.textContent = cat.slice(0, 10);
      svg.appendChild(lbl);
    });
    return svg;
  }

  const allVals = data.series.flatMap((s) => s.values);
  const maxVal = Math.max(1, ...allVals);
  const minVal = Math.min(0, ...allVals);
  const span = Math.max(1e-6, maxVal - minVal);

  // Axes & grid lines
  for (let i = 0; i <= 4; i += 1) {
    const ratio = i / 4;
    const y = padT + plotH * (1 - ratio);
    svg.appendChild(createSvgEl('line', {
      x1: padL,
      y1: y,
      x2: padL + plotW,
      y2: y,
      stroke: 'currentColor',
      'stroke-opacity': 0.14,
      'stroke-width': 1,
    }));
    const v = minVal + span * ratio;
    const txt = createSvgEl('text', {
      x: padL - 5,
      y: y + 3,
      'text-anchor': 'end',
      'font-size': 9,
      fill: 'currentColor',
      opacity: 0.72,
    });
    txt.textContent = Math.abs(v) >= 10000 ? `${Math.round(v / 1000)}k` : String(Math.round(v));
    svg.appendChild(txt);
  }

  const nCats = data.categories.length;
  const nSeries = data.series.length;

  if (spec.type === 'bar') {
    const groupH = plotH / nCats;
    const barH = Math.max(4, (groupH * 0.72) / nSeries);
    data.categories.forEach((cat, ci) => {
      const yBase = padT + ci * groupH + groupH * 0.14;
      const lbl = createSvgEl('text', {
        x: padL - 5,
        y: padT + ci * groupH + groupH * 0.55,
        'text-anchor': 'end',
        'font-size': 9,
        fill: 'currentColor',
      });
      lbl.textContent = cat.slice(0, 8);
      svg.appendChild(lbl);
      data.series.forEach((ser, si) => {
        const val = ser.values[ci] ?? 0;
        const bw = Math.max(2, ((val - minVal) / span) * plotW);
        svg.appendChild(createSvgEl('rect', {
          x: padL,
          y: yBase + si * barH,
          width: bw,
          height: Math.max(2, barH - 1),
          rx: 2,
          fill: ser.color,
        }));
      });
    });
  } else if (spec.type === 'line' || spec.type === 'area') {
    const stepX = nCats > 1 ? plotW / (nCats - 1) : plotW;
    data.series.forEach((ser) => {
      const pts = ser.values.map((v, idx) => {
        const px = padL + (nCats > 1 ? idx * stepX : plotW / 2);
        const py = padT + plotH * (1 - (v - minVal) / span);
        return `${px.toFixed(1)},${py.toFixed(1)}`;
      });
      if (spec.type === 'area' && pts.length > 0) {
        const firstX = padL;
        const lastX = padL + (nCats > 1 ? (pts.length - 1) * stepX : plotW / 2);
        const baseY = padT + plotH;
        svg.appendChild(createSvgEl('polygon', {
          points: `${firstX},${baseY} ${pts.join(' ')} ${lastX},${baseY}`,
          fill: ser.color,
          'fill-opacity': 0.2,
        }));
      }
      svg.appendChild(createSvgEl('polyline', {
        points: pts.join(' '),
        fill: 'none',
        stroke: ser.color,
        'stroke-width': 2.2,
      }));
      ser.values.forEach((v, idx) => {
        const cx = padL + (nCats > 1 ? idx * stepX : plotW / 2);
        const cy = padT + plotH * (1 - (v - minVal) / span);
        svg.appendChild(createSvgEl('circle', { cx, cy, r: 3, fill: ser.color }));
      });
    });
    data.categories.forEach((cat, ci) => {
      const tx = padL + (nCats > 1 ? ci * stepX : plotW / 2);
      const lbl = createSvgEl('text', { x: tx, y: padT + plotH + 14, 'text-anchor': 'middle', 'font-size': 9, fill: 'currentColor' });
      lbl.textContent = cat.slice(0, 9);
      svg.appendChild(lbl);
    });
  } else {
    // column
    const groupW = plotW / nCats;
    const barW = Math.max(4, (groupW * 0.72) / nSeries);
    data.categories.forEach((cat, ci) => {
      const gx = padL + ci * groupW + groupW * 0.14;
      data.series.forEach((ser, si) => {
        const val = ser.values[ci] ?? 0;
        const bh = Math.max(2, ((val - minVal) / span) * plotH);
        svg.appendChild(createSvgEl('rect', {
          x: gx + si * barW,
          y: padT + plotH - bh,
          width: Math.max(2, barW - 1),
          height: bh,
          rx: 2,
          fill: ser.color,
        }));
      });
      const lbl = createSvgEl('text', {
        x: padL + ci * groupW + groupW / 2,
        y: padT + plotH + 13,
        'text-anchor': 'middle',
        'font-size': 9,
        fill: 'currentColor',
      });
      lbl.textContent = cat.slice(0, 8);
      svg.appendChild(lbl);
    });
  }

  // Legend
  data.series.slice(0, 4).forEach((ser, idx) => {
    const lx = padL + idx * 96;
    const ly = h - 12;
    svg.appendChild(createSvgEl('rect', { x: lx, y: ly - 7, width: 8, height: 8, rx: 2, fill: ser.color }));
    const lbl = createSvgEl('text', { x: lx + 11, y: ly, 'font-size': 9, fill: 'currentColor' });
    lbl.textContent = ser.name.slice(0, 11);
    svg.appendChild(lbl);
  });

  return svg;
}

export interface ChartsLayerCallbacks {
  onMutateChart: (chartId: string, mutate: (spec: ChartSpec) => ChartSpec) => void;
  onDeleteChart: (chartId: string) => void;
}

export function renderChartsLayer(
  layer: HTMLElement,
  sheet: Worksheet,
  cb: ChartsLayerCallbacks,
): void {
  layer.replaceChildren();
  for (const spec of sheet.charts) {
    const card = document.createElement('div');
    card.className = 'hop-sh-chart';
    card.dataset.chartId = spec.id;
    card.style.left = `${spec.x}px`;
    card.style.top = `${spec.y}px`;
    card.style.width = `${spec.width}px`;
    card.style.height = `${spec.height}px`;

    const head = document.createElement('div');
    head.className = 'hop-sh-chart-head';
    const titleSpan = document.createElement('span');
    titleSpan.className = 'hop-sh-chart-title';
    titleSpan.textContent = spec.title || spec.dataRange;

    const typeBtn = document.createElement('button');
    typeBtn.type = 'button';
    typeBtn.className = 'hop-sh-chart-btn';
    typeBtn.textContent = spec.type;
    typeBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      const next = CHART_TYPES[(CHART_TYPES.indexOf(spec.type) + 1) % CHART_TYPES.length];
      cb.onMutateChart(spec.id, (prev) => ({ ...prev, type: next }));
    });

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'hop-sh-chart-btn';
    delBtn.textContent = '×';
    delBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      cb.onDeleteChart(spec.id);
    });
    head.append(titleSpan, typeBtn, delBtn);

    // Drag card by header
    head.addEventListener('pointerdown', (e) => {
      if ((e.target as HTMLElement).closest('button')) return;
      e.preventDefault();
      const startX = e.clientX;
      const startY = e.clientY;
      const origX = spec.x;
      const origY = spec.y;
      const onMove = (ev: PointerEvent) => {
        card.style.left = `${Math.max(0, origX + (ev.clientX - startX))}px`;
        card.style.top = `${Math.max(0, origY + (ev.clientY - startY))}px`;
      };
      const onUp = (ev: PointerEvent) => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        const nx = Math.max(0, Math.round(origX + (ev.clientX - startX)));
        const ny = Math.max(0, Math.round(origY + (ev.clientY - startY)));
        if (nx !== origX || ny !== origY) cb.onMutateChart(spec.id, (p) => ({ ...p, x: nx, y: ny }));
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
    });

    const body = document.createElement('div');
    body.className = 'hop-sh-chart-body';
    const data = extractChartData(sheet, spec.dataRange);
    body.appendChild(renderChartSvg(spec, data, Math.max(180, spec.width - 12), Math.max(110, spec.height - 34)));

    const resize = document.createElement('div');
    resize.className = 'hop-sh-chart-resize';
    resize.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const startX = e.clientX;
      const startY = e.clientY;
      const origW = spec.width;
      const origH = spec.height;
      const onMove = (ev: PointerEvent) => {
        card.style.width = `${Math.max(220, origW + (ev.clientX - startX))}px`;
        card.style.height = `${Math.max(150, origH + (ev.clientY - startY))}px`;
      };
      const onUp = (ev: PointerEvent) => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        const nw = Math.max(220, Math.round(origW + (ev.clientX - startX)));
        const nh = Math.max(150, Math.round(origH + (ev.clientY - startY)));
        cb.onMutateChart(spec.id, (p) => ({ ...p, width: nw, height: nh }));
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
    });

    card.append(head, body, resize);
    layer.appendChild(card);
  }
}
