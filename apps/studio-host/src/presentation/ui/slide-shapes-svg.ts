import {
  type ChartElement,
  paragraphsToPlainText,
  type PresentationDeck,
  type ShapeElement,
  type Slide,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';

const SVG_NS = 'http://www.w3.org/2000/svg';
const CHART_COLORS = ['#D24726', '#2563EB', '#059669', '#D97706', '#7C3AED', '#0891B2'];

function svgEl<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number> = {}): SVGElementTagNameMap[K] {
  const el = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(v));
  return el;
}

export function renderShapeSvg(el: ShapeElement, uid: string): SVGSVGElement {
  const w = Math.max(16, el.w);
  const h = Math.max(12, el.h);
  const svg = svgEl('svg', { viewBox: `0 0 ${w} ${h}`, width: '100%', height: '100%', preserveAspectRatio: 'none' });
  const defs = svgEl('defs');
  let fillAttr = el.fill === 'none' ? 'none' : el.fill;
  if (el.fillGradient) {
    const gradId = `g-${uid}`;
    const grad = svgEl('linearGradient', { id: gradId, x1: '0%', y1: '0%', x2: '100%', y2: '100%' });
    grad.append(
      svgEl('stop', { offset: '0%', 'stop-color': el.fillGradient.from }),
      svgEl('stop', { offset: '100%', 'stop-color': el.fillGradient.to }),
    );
    defs.appendChild(grad);
    fillAttr = `url(#${gradId})`;
  }
  const strokeAttr = el.stroke && el.stroke !== 'none' && el.strokeWidth > 0 ? el.stroke : 'none';
  const sw = el.strokeWidth > 0 ? el.strokeWidth : 0;

  if (el.preset === 'arrowLine') {
    const mId = `arr-${uid}`;
    const marker = svgEl('marker', { id: mId, markerWidth: 8, markerHeight: 8, refX: 6, refY: 4, orient: 'auto' });
    marker.appendChild(svgEl('path', { d: 'M0,1 L7,4 L0,7 Z', fill: el.stroke || '#2563EB' }));
    defs.appendChild(marker);
    svg.appendChild(defs);
    svg.appendChild(svgEl('line', {
      x1: 2, y1: h / 2, x2: Math.max(6, w - 4), y2: h / 2,
      stroke: el.stroke || '#2563EB', 'stroke-width': Math.max(2, sw), 'marker-end': `url(#${mId})`,
    }));
    return svg;
  }
  if (el.preset === 'line') {
    svg.appendChild(defs);
    svg.appendChild(svgEl('line', {
      x1: 2, y1: h / 2, x2: w - 2, y2: h / 2,
      stroke: el.stroke || '#2563EB', 'stroke-width': Math.max(2, sw),
    }));
    return svg;
  }

  svg.appendChild(defs);
  const pad = Math.max(1, sw / 2);
  const iw = Math.max(4, w - pad * 2);
  const ih = Math.max(4, h - pad * 2);
  const common = { fill: fillAttr, stroke: strokeAttr, 'stroke-width': sw };
  let shape: SVGElement;

  if (el.preset === 'ellipse') {
    shape = svgEl('ellipse', { cx: w / 2, cy: h / 2, rx: iw / 2, ry: ih / 2, ...common });
  } else if (el.preset === 'roundRect') {
    const r = Math.min(18, iw / 5, ih / 5);
    shape = svgEl('rect', { x: pad, y: pad, width: iw, height: ih, rx: r, ry: r, ...common });
  } else if (el.preset === 'triangle') {
    shape = svgEl('polygon', { points: `${w / 2},${pad} ${w - pad},${h - pad} ${pad},${h - pad}`, ...common });
  } else if (el.preset === 'diamond') {
    shape = svgEl('polygon', { points: `${w / 2},${pad} ${w - pad},${h / 2} ${w / 2},${h - pad} ${pad},${h / 2}`, ...common });
  } else if (el.preset === 'rightArrow') {
    const hx = w - pad - iw * 0.34;
    shape = svgEl('polygon', {
      points: `${pad},${h * 0.28} ${hx},${h * 0.28} ${hx},${pad} ${w - pad},${h / 2} ${hx},${h - pad} ${hx},${h * 0.72} ${pad},${h * 0.72}`,
      ...common,
    });
  } else if (el.preset === 'leftArrow') {
    const hx = pad + iw * 0.34;
    shape = svgEl('polygon', {
      points: `${pad},${h / 2} ${hx},${pad} ${hx},${h * 0.28} ${w - pad},${h * 0.28} ${w - pad},${h * 0.72} ${hx},${h * 0.72} ${hx},${h - pad}`,
      ...common,
    });
  } else if (el.preset === 'upArrow') {
    const hy = pad + ih * 0.36;
    shape = svgEl('polygon', {
      points: `${w / 2},${pad} ${w - pad},${hy} ${w * 0.7},${hy} ${w * 0.7},${h - pad} ${w * 0.3},${h - pad} ${w * 0.3},${hy} ${pad},${hy}`,
      ...common,
    });
  } else if (el.preset === 'downArrow') {
    const hy = h - pad - ih * 0.36;
    shape = svgEl('polygon', {
      points: `${w * 0.3},${pad} ${w * 0.7},${pad} ${w * 0.7},${hy} ${w - pad},${hy} ${w / 2},${h - pad} ${pad},${hy} ${w * 0.3},${hy}`,
      ...common,
    });
  } else if (el.preset === 'star5') {
    const cx = w / 2;
    const cy = h / 2;
    const pts: string[] = [];
    for (let i = 0; i < 10; i += 1) {
      const ang = -Math.PI / 2 + (i * Math.PI) / 5;
      const rx = (i % 2 === 0 ? 0.5 : 0.22) * iw;
      const ry = (i % 2 === 0 ? 0.5 : 0.22) * ih;
      pts.push(`${(cx + Math.cos(ang) * rx).toFixed(1)},${(cy + Math.sin(ang) * ry).toFixed(1)}`);
    }
    shape = svgEl('polygon', { points: pts.join(' '), ...common });
  } else if (el.preset === 'callout') {
    const by = h - pad - ih * 0.22;
    shape = svgEl('path', {
      d: `M${pad + 10},${pad} H${w - pad - 10} Q${w - pad},${pad} ${w - pad},${pad + 10} V${by - 10} Q${w - pad},${by} ${w - pad - 10},${by} H${w * 0.42} L${w * 0.25},${h - pad} L${w * 0.28},${by} H${pad + 10} Q${pad},${by} ${pad},${by - 10} V${pad + 10} Q${pad},${pad} ${pad + 10},${pad} Z`,
      ...common,
    });
  } else {
    shape = svgEl('rect', { x: pad, y: pad, width: iw, height: ih, ...common });
  }
  svg.appendChild(shape);
  return svg;
}

export function renderChartSvg(el: ChartElement): SVGSVGElement {
  const w = Math.max(180, el.w);
  const h = Math.max(120, el.h);
  const svg = svgEl('svg', { viewBox: `0 0 ${w} ${h}`, width: '100%', height: '100%' });
  svg.appendChild(svgEl('rect', { x: 0.5, y: 0.5, width: w - 1, height: h - 1, rx: 6, fill: '#FFFFFF', stroke: '#E2E8F0' }));

  const titleOffset = el.title ? 28 : 10;
  if (el.title) {
    const titleEl = svgEl('text', { x: w / 2, y: 20, 'text-anchor': 'middle', fill: '#0F172A', 'font-size': 13, 'font-weight': '700' });
    titleEl.textContent = el.title;
    svg.appendChild(titleEl);
  }

  const legendH = el.showLegend ? 24 : 8;
  const padL = 42;
  const padR = 16;
  const plotW = Math.max(40, w - padL - padR);
  const plotH = Math.max(40, h - titleOffset - legendH - 24);
  const plotTop = titleOffset + 6;
  const cats = el.categories.length ? el.categories : ['-'];
  const series = el.series.length ? el.series : [{ name: '-', color: CHART_COLORS[0], values: [0] }];
  const allVals = series.flatMap((s) => s.values);
  const maxVal = Math.max(1, ...allVals, 0);

  if (el.chartType === 'pie') {
    const vals = series[0].values.map((v) => Math.max(0, v));
    const sum = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = w / 2;
    const cy = plotTop + plotH / 2;
    const radius = Math.max(20, Math.min(plotW, plotH) * 0.42);
    let ang = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const slice = (v / sum) * Math.PI * 2;
      const x1 = cx + Math.cos(ang) * radius;
      const y1 = cy + Math.sin(ang) * radius;
      const x2 = cx + Math.cos(ang + slice) * radius;
      const y2 = cy + Math.sin(ang + slice) * radius;
      const large = slice > Math.PI ? 1 : 0;
      const d = `M${cx},${cy} L${x1.toFixed(1)},${y1.toFixed(1)} A${radius},${radius} 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z`;
      svg.appendChild(svgEl('path', { d, fill: CHART_COLORS[idx % CHART_COLORS.length], stroke: '#FFFFFF', 'stroke-width': 1.5 }));
      ang += slice;
    });
  } else if (el.chartType === 'bar') {
    for (let i = 0; i <= 4; i += 1) {
      const gx = padL + (plotW * i) / 4;
      svg.appendChild(svgEl('line', { x1: gx, y1: plotTop, x2: gx, y2: plotTop + plotH, stroke: '#E2E8F0' }));
    }
    const groupH = plotH / cats.length;
    const barH = Math.max(5, Math.min(18, (groupH * 0.72) / series.length));
    cats.forEach((cat, cIdx) => {
      const gy = plotTop + cIdx * groupH;
      const lbl = svgEl('text', { x: padL - 6, y: gy + groupH / 2 + 4, 'text-anchor': 'end', fill: '#475569', 'font-size': 10 });
      lbl.textContent = cat.slice(0, 8);
      svg.appendChild(lbl);
      series.forEach((s, sIdx) => {
        const bw = (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotW;
        svg.appendChild(svgEl('rect', {
          x: padL, y: gy + (groupH - series.length * barH) / 2 + sIdx * barH,
          width: bw, height: Math.max(2, barH - 2), rx: 2, fill: s.color || CHART_COLORS[sIdx % CHART_COLORS.length],
        }));
      });
    });
  } else {
    for (let i = 0; i <= 4; i += 1) {
      const gy = plotTop + (plotH * i) / 4;
      svg.appendChild(svgEl('line', { x1: padL, y1: gy, x2: padL + plotW, y2: gy, stroke: '#E2E8F0' }));
      const tick = svgEl('text', { x: padL - 6, y: gy + 3, 'text-anchor': 'end', fill: '#64748B', 'font-size': 9 });
      tick.textContent = String(Math.round(maxVal * (1 - i / 4)));
      svg.appendChild(tick);
    }
    const stepW = plotW / cats.length;
    if (el.chartType === 'line') {
      series.forEach((s, sIdx) => {
        const pts: string[] = [];
        const clr = s.color || CHART_COLORS[sIdx % CHART_COLORS.length];
        cats.forEach((_c, cIdx) => {
          const px = padL + cIdx * stepW + stepW / 2;
          const py = plotTop + plotH - (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotH;
          pts.push(`${px.toFixed(1)},${py.toFixed(1)}`);
          svg.appendChild(svgEl('circle', { cx: px, cy: py, r: 4, fill: clr, stroke: '#FFFFFF', 'stroke-width': 1.5 }));
        });
        svg.appendChild(svgEl('polyline', { fill: 'none', stroke: clr, 'stroke-width': 2.5, points: pts.join(' ') }));
      });
    } else {
      const barW = Math.max(6, Math.min(26, (stepW * 0.72) / series.length));
      cats.forEach((_c, cIdx) => {
        const gx = padL + cIdx * stepW;
        const startX = gx + (stepW - series.length * barW) / 2;
        series.forEach((s, sIdx) => {
          const bh = (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotH;
          svg.appendChild(svgEl('rect', {
            x: startX + sIdx * barW, y: plotTop + plotH - bh, width: Math.max(3, barW - 2), height: bh,
            rx: 2, fill: s.color || CHART_COLORS[sIdx % CHART_COLORS.length],
          }));
        });
      });
    }
    cats.forEach((cat, cIdx) => {
      const tx = svgEl('text', { x: padL + cIdx * stepW + stepW / 2, y: plotTop + plotH + 14, 'text-anchor': 'middle', fill: '#475569', 'font-size': 10 });
      tx.textContent = cat.slice(0, 8);
      svg.appendChild(tx);
    });
  }

  if (el.showLegend) {
    const items = el.chartType === 'pie'
      ? cats.map((name, i) => ({ name, color: CHART_COLORS[i % CHART_COLORS.length] }))
      : series.map((s, i) => ({ name: s.name, color: s.color || CHART_COLORS[i % CHART_COLORS.length] }));
    const slotW = Math.min(110, (w - 24) / Math.max(1, items.length));
    const startX = (w - slotW * items.length) / 2;
    items.forEach((item, i) => {
      const lx = startX + i * slotW;
      const ly = h - 14;
      svg.appendChild(svgEl('rect', { x: lx, y: ly - 7, width: 9, height: 9, rx: 2, fill: item.color }));
      const txt = svgEl('text', { x: lx + 13, y: ly + 1, fill: '#334155', 'font-size': 10 });
      txt.textContent = item.name.slice(0, 10);
      svg.appendChild(txt);
    });
  }
  return svg;
}

export async function renderSlideToPngBytes(
  deck: PresentationDeck,
  slide: Slide,
  scale = 2,
): Promise<{ bytes: Uint8Array; dataUrl: string }> {
  const theme = getSlideTheme(deck.themeId);
  const w = Math.round(deck.slideWidthPt * scale);
  const h = Math.round(deck.slideHeightPt * scale);
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Canvas 2D context unavailable');
  ctx.scale(scale, scale);

  if (slide.bgGradient) {
    const grad = ctx.createLinearGradient(0, 0, deck.slideWidthPt, deck.slideHeightPt);
    grad.addColorStop(0, slide.bgGradient.from);
    grad.addColorStop(1, slide.bgGradient.to);
    ctx.fillStyle = grad;
  } else {
    ctx.fillStyle = slide.bg ?? theme.bg;
  }
  ctx.fillRect(0, 0, deck.slideWidthPt, deck.slideHeightPt);

  const sorted = [...slide.elements].sort((a, b) => a.zIndex - b.zIndex);
  for (const el of sorted) {
    ctx.save();
    ctx.globalAlpha = el.opacity ?? 1;
    if (el.kind === 'shape') {
      ctx.fillStyle = el.fill === 'none' ? 'transparent' : el.fill;
      ctx.strokeStyle = el.stroke && el.stroke !== 'none' ? el.stroke : 'transparent';
      ctx.lineWidth = el.strokeWidth || 1;
      if (el.preset === 'ellipse') {
        ctx.beginPath();
        ctx.ellipse(el.x + el.w / 2, el.y + el.h / 2, el.w / 2, el.h / 2, 0, 0, Math.PI * 2);
        if (el.fill !== 'none') ctx.fill();
        if (el.stroke !== 'none') ctx.stroke();
      } else {
        if (el.fill !== 'none') ctx.fillRect(el.x, el.y, el.w, el.h);
        if (el.stroke !== 'none' && el.strokeWidth > 0) ctx.strokeRect(el.x, el.y, el.w, el.h);
      }
      const txt = paragraphsToPlainText(el.paragraphs).trim();
      if (txt) {
        ctx.fillStyle = el.paragraphs[0]?.runs[0]?.color ?? '#FFFFFF';
        ctx.font = `bold 15px "맑은 고딕", sans-serif`;
        ctx.textAlign = 'center';
        ctx.fillText(txt, el.x + el.w / 2, el.y + el.h / 2 + 5, Math.max(10, el.w - 12));
      }
    } else if (el.kind === 'text') {
      if (el.fill && el.fill !== 'none') {
        ctx.fillStyle = el.fill;
        ctx.fillRect(el.x, el.y, el.w, el.h);
      }
      let ty = el.y + 8;
      for (const p of el.paragraphs) {
        const run = p.runs[0] ?? {};
        const fz = run.fontSize ?? 18;
        ctx.font = `${run.bold ? 'bold ' : ''}${fz}px "${run.fontFamily ?? '맑은 고딕'}", sans-serif`;
        ctx.fillStyle = run.color ?? theme.bodyColor;
        ctx.textAlign = p.align === 'center' ? 'center' : p.align === 'right' ? 'right' : 'left';
        const line = p.runs.map((r) => r.text).join('');
        const prefix = p.bullet === 'bullet' ? '• ' : p.bullet === 'number' ? '1. ' : '';
        const tx = p.align === 'center' ? el.x + el.w / 2 : p.align === 'right' ? el.x + el.w - 8 : el.x + 8;
        ty += fz * 1.15;
        ctx.fillText(prefix + line, tx, ty, Math.max(20, el.w - 16));
      }
    } else if (el.kind === 'table') {
      let ry = el.y;
      for (const row of el.rows) {
        const rh = row.height ?? 40;
        let cx = el.x;
        row.cells.forEach((cell, idx) => {
          const cw = el.colWidths[idx] ?? 100;
          ctx.fillStyle = cell.fill ?? '#FFFFFF';
          ctx.fillRect(cx, ry, cw, rh);
          ctx.strokeStyle = el.borderColor || '#CBD5E1';
          ctx.strokeRect(cx, ry, cw, rh);
          ctx.fillStyle = cell.color ?? '#1E293B';
          ctx.font = `${cell.bold ? 'bold ' : ''}12px "맑은 고딕", sans-serif`;
          ctx.textAlign = 'center';
          ctx.fillText(cell.text, cx + cw / 2, ry + rh / 2 + 4, Math.max(8, cw - 8));
          cx += cw;
        });
        ry += rh;
      }
    } else if (el.kind === 'image') {
      try {
        const img = new Image();
        img.src = el.dataUrl;
        await img.decode().catch(() => undefined);
        ctx.drawImage(img, el.x, el.y, el.w, el.h);
      } catch {
        ctx.strokeStyle = '#94A3B8';
        ctx.strokeRect(el.x, el.y, el.w, el.h);
      }
    } else if (el.kind === 'chart') {
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(el.x, el.y, el.w, el.h);
      ctx.strokeStyle = '#CBD5E1';
      ctx.strokeRect(el.x, el.y, el.w, el.h);
      ctx.fillStyle = '#0F172A';
      ctx.font = 'bold 13px "맑은 고딕", sans-serif';
      ctx.textAlign = 'center';
      ctx.fillText(el.title || 'Chart', el.x + el.w / 2, el.y + 22);
    }
    ctx.restore();
  }

  const dataUrl = canvas.toDataURL('image/png');
  const b64 = dataUrl.split(',')[1] ?? '';
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return { bytes, dataUrl };
}
