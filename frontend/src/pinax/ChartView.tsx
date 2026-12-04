/**
 * Draws a chart as SVG, in the manner of PowerPoint's default chart style: title on top,
 * light gridlines, value axis with round steps, legend where the file puts it.
 */
import type { ReactElement } from 'react';
import type { ChartData } from './pptx/chart';

export interface ChartPalette {
  /** accent1..accent6 as hex. */
  accents: string[];
  text: string;
  font: string;
}

/** Round axis steps: about `count` ticks covering [min, max]. */
export function niceScale(min: number, max: number, count = 5): { min: number; max: number; step: number } {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return { min: 0, max: 1, step: 0.2 };
  if (min === max) {
    if (min === 0) return { min: 0, max: 1, step: 0.2 };
    if (min > 0) min = 0;
    else max = 0;
  }
  const raw = (max - min) / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) ?? 10 * mag;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  return { min: lo, max: hi === lo ? lo + step : hi, step };
}

/** Short number for labels: 1200 -> "1,200", 0.25 -> "0.25", 1.000000001 -> "1". */
export function fmtNum(n: number, percent = false): string {
  if (percent) return `${Math.round(n * 100)}%`;
  const r = Math.round(n * 1e6) / 1e6;
  return r.toLocaleString('en-US', { maximumFractionDigits: 6 });
}

const colorAt = (data: ChartData, pal: ChartPalette, k: number) => `#${data.series[k]?.color ?? pal.accents[k % pal.accents.length] ?? '4472C4'}`;
const shade = (hex: string, k: number) => {
  // Later cycles of the palette are darker, as in Office.
  const cycle = Math.floor(k / 6);
  if (!cycle) return hex;
  const n = parseInt(hex.slice(1), 16);
  const f = Math.max(0.3, 1 - 0.25 * cycle);
  const c = (s: number) => Math.round(((n >> s) & 255) * f);
  return `#${[c(16), c(8), c(0)].map((v) => v.toString(16).padStart(2, '0')).join('')}`;
};

export function ChartSvg({ data, width, height, pal }: { data: ChartData; width: number; height: number; pal: ChartPalette }): ReactElement {
  const W = Math.max(width, 1);
  const H = Math.max(height, 1);
  const fs = Math.max(8, Math.min(14, Math.min(W, H) / 22));
  const pieLike = data.kind === 'pie' || data.kind === 'doughnut';
  const out: ReactElement[] = [];
  let top = 6;
  if (data.title) {
    const lines = data.title.split('\n');
    lines.forEach((line, i) =>
      out.push(
        <text key={`t${i}`} x={W / 2} y={top + fs * 1.4 * (i + 1)} textAnchor="middle" fontSize={fs * 1.4} fill={pal.text} data-part="title">
          {line}
        </text>,
      ),
    );
    top += fs * 1.4 * lines.length + fs * 0.6;
  }
  // Legend entries: the categories for pie charts, the series otherwise.
  const entries = pieLike
    ? data.categories.map((c, i) => ({ label: c, color: data.series[0]?.pointColors?.[i] ? `#${data.series[0].pointColors[i]}` : shade(`#${pal.accents[i % pal.accents.length] ?? '4472C4'}`, i) }))
    : data.series.map((s, k) => ({ label: s.name, color: shade(colorAt(data, pal, k), k) }));
  let right = W - 6;
  let bottom = H - 6;
  let left = 6;
  if (data.legend && entries.length) {
    if (data.legend === 'r' || data.legend === 'tr' || data.legend === 'l') {
      const lw = Math.min(W * 0.35, Math.max(...entries.map((e) => e.label.length)) * fs * 0.6 + fs * 2);
      const x0 = data.legend === 'l' ? left : right - lw;
      const y0 = Math.max(top, H / 2 - (entries.length * fs * 1.5) / 2);
      entries.forEach((e, i) =>
        out.push(
          <g key={`l${i}`} data-part="legend">
            <rect x={x0} y={y0 + i * fs * 1.5} width={fs * 0.8} height={fs * 0.8} fill={e.color} />
            <text x={x0 + fs * 1.2} y={y0 + i * fs * 1.5 + fs * 0.8} fontSize={fs} fill={pal.text}>
              {e.label}
            </text>
          </g>,
        ),
      );
      if (data.legend === 'l') left += lw + fs;
      else right -= lw + fs;
    } else {
      const widths = entries.map((e) => e.label.length * fs * 0.6 + fs * 2.2);
      const total = widths.reduce((a, b) => a + b, 0);
      let x = Math.max(left, W / 2 - total / 2);
      const y = data.legend === 't' ? top + fs : bottom - fs * 0.3;
      entries.forEach((e, i) => {
        out.push(
          <g key={`l${i}`} data-part="legend">
            <rect x={x} y={y - fs * 0.8} width={fs * 0.8} height={fs * 0.8} fill={e.color} />
            <text x={x + fs * 1.2} y={y} fontSize={fs} fill={pal.text}>
              {e.label}
            </text>
          </g>,
        );
        x += widths[i];
      });
      if (data.legend === 't') top += fs * 1.8;
      else bottom -= fs * 1.8;
    }
  }

  if (pieLike) {
    const s = data.series[0];
    const vals = data.categories.map((_, i) => Math.max(0, s?.values[i] ?? 0));
    const total = vals.reduce((a, b) => a + b, 0);
    const cx = (left + right) / 2;
    const cy = (top + bottom) / 2;
    const r = Math.max(1, Math.min(right - left, bottom - top) / 2 - 4);
    const hole = data.kind === 'doughnut' ? r * 0.5 : 0;
    let a = -Math.PI / 2;
    vals.forEach((v, i) => {
      if (!total || !v) return;
      const sweep = (v / total) * Math.PI * 2;
      const a2 = a + sweep;
      const color = entries[i]?.color ?? '#4472C4';
      const large = sweep > Math.PI ? 1 : 0;
      const p = (rad: number, ang: number) => `${cx + rad * Math.cos(ang)} ${cy + rad * Math.sin(ang)}`;
      const d =
        sweep >= Math.PI * 2 - 1e-9
          ? `M ${p(r, 0)} A ${r} ${r} 0 1 1 ${p(r, Math.PI)} A ${r} ${r} 0 1 1 ${p(r, 0)} Z` +
            (hole ? ` M ${p(hole, 0)} A ${hole} ${hole} 0 1 0 ${p(hole, Math.PI)} A ${hole} ${hole} 0 1 0 ${p(hole, 0)} Z` : '')
          : hole
            ? `M ${p(r, a)} A ${r} ${r} 0 ${large} 1 ${p(r, a2)} L ${p(hole, a2)} A ${hole} ${hole} 0 ${large} 0 ${p(hole, a)} Z`
            : `M ${cx} ${cy} L ${p(r, a)} A ${r} ${r} 0 ${large} 1 ${p(r, a2)} Z`;
      out.push(<path key={`s${i}`} d={d} fill={color} stroke="#fff" strokeWidth={1.5} fillRule="evenodd" data-part="slice" />);
      if (data.labels) {
        const mid = a + sweep / 2;
        const lr = hole ? (r + hole) / 2 : r * 0.65;
        out.push(
          <text key={`v${i}`} x={cx + lr * Math.cos(mid)} y={cy + lr * Math.sin(mid) + fs * 0.35} textAnchor="middle" fontSize={fs} fill="#fff" data-part="label">
            {fmtNum(v / total, true)}
          </text>,
        );
      }
      a = a2;
    });
    return wrap(W, H, pal, out);
  }

  // Axis charts.
  const horizontal = data.kind === 'bar';
  const stacked = data.grouping !== 'clustered' && data.kind !== 'scatter';
  const percent = data.grouping === 'percentStacked' && data.kind !== 'scatter';
  const n = data.kind === 'scatter' ? 0 : data.categories.length;
  let lo = 0;
  let hi = 0;
  if (data.kind === 'scatter') {
    lo = Infinity;
    hi = -Infinity;
  }
  const totals = (i: number) => data.series.reduce((acc, s) => acc + Math.abs(s.values[i] ?? 0), 0);
  if (data.kind === 'scatter') {
    for (const s of data.series) for (const v of s.values) if (v !== null) ((lo = Math.min(lo, v)), (hi = Math.max(hi, v)));
    if (!Number.isFinite(lo)) ((lo = 0), (hi = 1));
    lo = Math.min(0, lo);
  } else if (percent) {
    hi = 1;
  } else if (stacked) {
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      for (const s of data.series) {
        const v = s.values[i] ?? 0;
        if (v >= 0) pos += v;
        else neg += v;
      }
      hi = Math.max(hi, pos);
      lo = Math.min(lo, neg);
    }
  } else {
    for (const s of data.series) for (const v of s.values) if (v !== null) ((lo = Math.min(lo, v)), (hi = Math.max(hi, v)));
  }
  const sc = niceScale(lo, hi);
  const ticks: number[] = [];
  for (let t = sc.min; t <= sc.max + sc.step / 2; t += sc.step) ticks.push(Math.round(t / sc.step) * sc.step);
  const labelW = Math.max(...ticks.map((t) => fmtNum(t, percent).length)) * fs * 0.6 + fs * 0.5;
  const catW = horizontal ? Math.min((right - left) * 0.3, Math.max(0, ...data.categories.map((c) => c.length)) * fs * 0.6 + fs * 0.5) : 0;
  const plot = {
    x: left + (horizontal ? catW : labelW),
    y: top + fs * 0.5,
    w: 0,
    h: 0,
  };
  plot.w = Math.max(1, right - plot.x - fs * 0.5);
  plot.h = Math.max(1, bottom - plot.y - fs * 1.8);
  const vpos = (v: number) => (v - sc.min) / (sc.max - sc.min || 1);
  // Gridlines and value labels.
  ticks.forEach((t, i) => {
    const f = vpos(t);
    if (horizontal) {
      const x = plot.x + f * plot.w;
      out.push(<line key={`g${i}`} x1={x} x2={x} y1={plot.y} y2={plot.y + plot.h} stroke="#D9D9D9" strokeWidth={0.75} />);
      out.push(
        <text key={`gt${i}`} x={x} y={plot.y + plot.h + fs * 1.3} textAnchor="middle" fontSize={fs} fill={pal.text} data-part="axis">
          {fmtNum(t, percent)}
        </text>,
      );
    } else {
      const y = plot.y + plot.h - f * plot.h;
      out.push(<line key={`g${i}`} x1={plot.x} x2={plot.x + plot.w} y1={y} y2={y} stroke="#D9D9D9" strokeWidth={0.75} />);
      out.push(
        <text key={`gt${i}`} x={plot.x - fs * 0.4} y={y + fs * 0.35} textAnchor="end" fontSize={fs} fill={pal.text} data-part="axis">
          {fmtNum(t, percent)}
        </text>,
      );
    }
  });

  if (data.kind === 'scatter') {
    let xlo = Infinity;
    let xhi = -Infinity;
    for (const s of data.series) for (const v of s.x ?? []) if (v !== null) ((xlo = Math.min(xlo, v)), (xhi = Math.max(xhi, v)));
    if (!Number.isFinite(xlo)) ((xlo = 0), (xhi = 1));
    const xs = niceScale(Math.min(0, xlo), xhi);
    for (let t = xs.min; t <= xs.max + xs.step / 2; t += xs.step) {
      const x = plot.x + ((t - xs.min) / (xs.max - xs.min || 1)) * plot.w;
      out.push(
        <text key={`xt${t}`} x={x} y={plot.y + plot.h + fs * 1.3} textAnchor="middle" fontSize={fs} fill={pal.text} data-part="axis">
          {fmtNum(Math.round(t / xs.step) * xs.step)}
        </text>,
      );
    }
    data.series.forEach((s, k) => {
      const color = shade(colorAt(data, pal, k), k);
      s.values.forEach((v, i) => {
        const xv = s.x?.[i] ?? data.series[0]?.x?.[i] ?? null;
        if (v === null || xv === null) return;
        const x = plot.x + ((xv - xs.min) / (xs.max - xs.min || 1)) * plot.w;
        const y = plot.y + plot.h - vpos(v) * plot.h;
        out.push(<circle key={`p${k}-${i}`} cx={x} cy={y} r={Math.max(2, fs * 0.3)} fill={color} data-part="point" />);
      });
    });
    return wrap(W, H, pal, out);
  }

  // Category labels.
  const band = (horizontal ? plot.h : plot.w) / Math.max(1, n);
  data.categories.forEach((c, i) => {
    if (horizontal) {
      // Bar charts list the first category at the bottom, as PowerPoint does.
      const y = plot.y + plot.h - (i + 0.5) * band;
      out.push(
        <text key={`c${i}`} x={plot.x - fs * 0.4} y={y + fs * 0.35} textAnchor="end" fontSize={fs} fill={pal.text} data-part="category">
          {c}
        </text>,
      );
    } else {
      out.push(
        <text key={`c${i}`} x={plot.x + (i + 0.5) * band} y={plot.y + plot.h + fs * 1.3} textAnchor="middle" fontSize={fs} fill={pal.text} data-part="category">
          {c}
        </text>,
      );
    }
  });
  const zero = vpos(Math.max(sc.min, Math.min(sc.max, 0)));

  if (data.kind === 'column' || data.kind === 'bar') {
    const m = data.series.length || 1;
    const groupW = band * (stacked ? 0.6 : 0.7);
    const barW = stacked ? groupW : groupW / m;
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      const tot = totals(i) || 1;
      data.series.forEach((s, k) => {
        const raw = s.values[i];
        if (raw === null || raw === undefined) return;
        const v = percent ? raw / tot : raw;
        let from: number;
        let to: number;
        if (stacked) {
          if (v >= 0) ((from = pos), (to = pos + v), (pos += v));
          else ((from = neg), (to = neg + v), (neg += v));
        } else ((from = 0), (to = v));
        const f1 = vpos(from);
        const f2 = vpos(to);
        const off = (band - groupW) / 2 + (stacked ? 0 : k * barW);
        const color = shade(colorAt(data, pal, k), k);
        if (horizontal) {
          const y = plot.y + plot.h - (i + 1) * band + off;
          const x = plot.x + Math.min(f1, f2) * plot.w;
          out.push(<rect key={`b${k}-${i}`} x={x} y={y} width={Math.abs(f2 - f1) * plot.w} height={barW} fill={color} data-part="bar" />);
          if (data.labels) out.push(<text key={`bl${k}-${i}`} x={plot.x + Math.max(f1, f2) * plot.w + 3} y={y + barW / 2 + fs * 0.35} fontSize={fs * 0.9} fill={pal.text} data-part="label">{fmtNum(raw)}</text>);
        } else {
          const x = plot.x + i * band + off;
          const y = plot.y + plot.h - Math.max(f1, f2) * plot.h;
          out.push(<rect key={`b${k}-${i}`} x={x} y={y} width={barW} height={Math.abs(f2 - f1) * plot.h} fill={color} data-part="bar" />);
          if (data.labels) out.push(<text key={`bl${k}-${i}`} x={x + barW / 2} y={y - 3} textAnchor="middle" fontSize={fs * 0.9} fill={pal.text} data-part="label">{fmtNum(raw)}</text>);
        }
      });
    }
  } else {
    // Line and area: one point per category, in the middle of its band.
    const acc = new Array(n).fill(0);
    const layers: { k: number; top: (number | null)[]; base: number[] }[] = [];
    data.series.forEach((s, k) => {
      const base = [...acc];
      const topV = data.categories.map((_, i) => {
        const raw = s.values[i];
        if (raw === null || raw === undefined) return null;
        const v = percent ? raw / (totals(i) || 1) : raw;
        const t = stacked ? acc[i] + v : v;
        if (stacked) acc[i] = t;
        return t;
      });
      layers.push({ k, top: topV, base });
    });
    const X = (i: number) => plot.x + (i + 0.5) * band;
    const Y = (v: number) => plot.y + plot.h - vpos(v) * plot.h;
    const order = data.kind === 'area' && !stacked ? [...layers] : layers;
    for (const { k, top: tv, base } of order) {
      const color = shade(colorAt(data, pal, k), k);
      if (data.kind === 'area') {
        const pts = tv.map((v, i) => `${X(i)},${Y(v ?? (stacked ? base[i] : 0))}`);
        const back = (stacked ? base : base.map(() => Math.max(sc.min, Math.min(sc.max, 0)))).map((v, i) => `${X(i)},${Y(v)}`).reverse();
        out.push(<polygon key={`a${k}`} points={[...pts, ...back].join(' ')} fill={color} fillOpacity={stacked ? 1 : 0.85} data-part="area" />);
      } else {
        // Gaps in the data break the line, as "Show empty cells as gaps".
        let d = '';
        let pen = false;
        tv.forEach((v, i) => {
          if (v === null) {
            pen = false;
            return;
          }
          d += `${pen ? 'L' : 'M'} ${X(i)} ${Y(v)} `;
          pen = true;
        });
        out.push(<path key={`ln${k}`} d={d.trim()} fill="none" stroke={color} strokeWidth={Math.max(1.5, fs * 0.2)} strokeLinejoin="round" strokeLinecap="round" data-part="line" />);
        if (data.series[k].markers)
          tv.forEach((v, i) => {
            if (v !== null) out.push(<circle key={`mk${k}-${i}`} cx={X(i)} cy={Y(v)} r={Math.max(2.5, fs * 0.35)} fill={color} data-part="marker" />);
          });
      }
      if (data.labels) {
        tv.forEach((v, i) => {
          if (v === null) return;
          out.push(<text key={`lv${k}-${i}`} x={X(i)} y={Y(v) - 4} textAnchor="middle" fontSize={fs * 0.9} fill={pal.text} data-part="label">{fmtNum(data.series[k].values[i] ?? 0)}</text>);
        });
      }
    }
  }
  // Axis line at zero.
  if (horizontal) out.push(<line key="axis" x1={plot.x + zero * plot.w} x2={plot.x + zero * plot.w} y1={plot.y} y2={plot.y + plot.h} stroke="#BFBFBF" strokeWidth={0.75} />);
  else out.push(<line key="axis" x1={plot.x} x2={plot.x + plot.w} y1={plot.y + plot.h - zero * plot.h} y2={plot.y + plot.h - zero * plot.h} stroke="#BFBFBF" strokeWidth={0.75} />);
  return wrap(W, H, pal, out);
}

function wrap(W: number, H: number, pal: ChartPalette, children: ReactElement[]) {
  return (
    <svg className="px-chart" width={W} height={H} viewBox={`0 0 ${W} ${H}`} fontFamily={pal.font} role="img" aria-label="Chart">
      {children}
    </svg>
  );
}
