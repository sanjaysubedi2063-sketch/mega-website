import { attr, kid, kids } from './docx-model';

/** Outlines of Word's ready-made and hand-drawn shapes, as SVG path text. */

const f = (n: number) => (Math.round(n * 1000) / 1000).toString();
const poly = (points: Array<[number, number]>, close = true) => `M${points.map(([x, y]) => `${f(x)} ${f(y)}`).join(' L')}${close ? ' Z' : ''}`;
const ellipse = (cx: number, cy: number, rx: number, ry: number) =>
  `M${f(cx - rx)} ${f(cy)} A${f(rx)} ${f(ry)} 0 1 1 ${f(cx + rx)} ${f(cy)} A${f(rx)} ${f(ry)} 0 1 1 ${f(cx - rx)} ${f(cy)} Z`;

/** Rectangle whose corners (top-left, top-right, bottom-right, bottom-left) are round, cut or square. */
function cornered(w: number, h: number, r: number[], cut = false): string {
  const [a, b, c, d] = r;
  const turn = (q: number, x: number, y: number) => (q <= 0 ? '' : cut ? ` L${f(x)} ${f(y)}` : ` A${f(q)} ${f(q)} 0 0 1 ${f(x)} ${f(y)}`);
  return `M${f(a)} 0 L${f(w - b)} 0${turn(b, w, b)} L${f(w)} ${f(h - c)}${turn(c, w - c, h)} L${f(d)} ${f(h)}${turn(d, 0, h - d)} L0 ${f(a)}${turn(a, a, 0)} Z`;
}

function star(w: number, h: number, points: number, inner: number): string {
  const out: Array<[number, number]> = [];
  for (let i = 0; i < points * 2; i++) {
    const a = (Math.PI * i) / points - Math.PI / 2;
    const r = i % 2 === 0 ? 1 : inner;
    out.push([w / 2 + (w / 2) * r * Math.cos(a), h / 2 + (h / 2) * r * Math.sin(a)]);
  }
  return poly(out);
}

const regular = (w: number, h: number, n: number, turn = -Math.PI / 2) =>
  poly(Array.from({ length: n }, (_, i): [number, number] => [w / 2 + (w / 2) * Math.cos(turn + (2 * Math.PI * i) / n), h / 2 + (h / 2) * Math.sin(turn + (2 * Math.PI * i) / n)]));

/** Arc of an ellipse in degrees, clockwise from the right, as Word measures them. */
function arcPoint(w: number, h: number, deg: number): [number, number] {
  const a = (deg * Math.PI) / 180;
  const k = Math.atan2(w * Math.sin(a), h * Math.cos(a));
  return [w / 2 + (w / 2) * Math.cos(k), h / 2 + (h / 2) * Math.sin(k)];
}

export interface Outline {
  d: string;
  /** Parts drawn with the line only. */
  lines?: string;
  /** Text area as shares of the box: left, top, right, bottom insets. */
  text?: [number, number, number, number];
  open?: boolean;
  evenOdd?: boolean;
}

/** Outline of a preset shape. `adj` holds the shape's own adjustments, in 1/100000 unless noted. */
export function presetOutline(name: string, w: number, h: number, adj: Record<string, number>): Outline {
  const s = Math.min(w, h);
  const a = (n: string, dflt: number) => adj[n] ?? dflt;
  const part = (n: string, dflt: number) => a(n, dflt) / 100000;
  const box: Outline = { d: `M0 0 L${f(w)} 0 L${f(w)} ${f(h)} L0 ${f(h)} Z` };

  switch (name) {
    case 'rect': case 'flowChartProcess': case 'actionButtonBlank': case 'textPlain': case 'textNoShape':
      return box;
    case 'roundRect': case 'flowChartAlternateProcess': {
      const r = s * Math.min(0.5, part('adj', 16667));
      const t = (r * 0.29) ;
      return { d: cornered(w, h, [r, r, r, r]), text: [t / w, t / h, t / w, t / h] };
    }
    case 'round1Rect': return { d: cornered(w, h, [0, s * part('adj', 16667), 0, 0]) };
    case 'round2SameRect': {
      const [p, q] = [s * part('adj1', 16667), s * part('adj2', 0)];
      return { d: cornered(w, h, [p, p, q, q]) };
    }
    case 'round2DiagRect': {
      const [p, q] = [s * part('adj1', 16667), s * part('adj2', 0)];
      return { d: cornered(w, h, [p, q, p, q]) };
    }
    case 'snip1Rect': case 'flowChartPunchedCard':
      return name === 'snip1Rect' ? { d: cornered(w, h, [0, s * part('adj', 16667), 0, 0], true) } : { d: cornered(w, h, [s * 0.2, 0, 0, 0], true) };
    case 'snip2SameRect': {
      const [p, q] = [s * part('adj1', 16667), s * part('adj2', 0)];
      return { d: cornered(w, h, [p, p, q, q], true) };
    }
    case 'snip2DiagRect': {
      const [p, q] = [s * part('adj1', 0), s * part('adj2', 16667)];
      return { d: cornered(w, h, [p, q, p, q], true) };
    }
    case 'plaque': {
      const r = s * part('adj', 16667);
      return { d: `M0 ${f(r)} A${f(r)} ${f(r)} 0 0 0 ${f(r)} 0 L${f(w - r)} 0 A${f(r)} ${f(r)} 0 0 0 ${f(w)} ${f(r)} L${f(w)} ${f(h - r)} A${f(r)} ${f(r)} 0 0 0 ${f(w - r)} ${f(h)} L${f(r)} ${f(h)} A${f(r)} ${f(r)} 0 0 0 0 ${f(h - r)} Z` };
    }
    case 'ellipse': case 'flowChartConnector': return { d: ellipse(w / 2, h / 2, w / 2, h / 2), text: [0.1464, 0.1464, 0.1464, 0.1464] };
    case 'line': case 'straightConnector1': return { d: `M0 0 L${f(w)} ${f(h)}`, open: true };
    case 'bentConnector2': return { d: `M0 0 L${f(w)} 0 L${f(w)} ${f(h)}`, open: true };
    case 'bentConnector3': {
      const x = w * part('adj1', 50000);
      return { d: `M0 0 L${f(x)} 0 L${f(x)} ${f(h)} L${f(w)} ${f(h)}`, open: true };
    }
    case 'curvedConnector2': return { d: `M0 0 C${f(w / 2)} 0 ${f(w)} ${f(h / 2)} ${f(w)} ${f(h)}`, open: true };
    case 'curvedConnector3': {
      const x = w * part('adj1', 50000);
      return { d: `M0 0 C${f(x)} 0 ${f(x)} 0 ${f(x)} ${f(h / 2)} C${f(x)} ${f(h)} ${f(x)} ${f(h)} ${f(w)} ${f(h)}`, open: true };
    }
    case 'triangle': case 'flowChartExtract': {
      const x = w * part('adj', 50000);
      return { d: poly([[x, 0], [w, h], [0, h]]), text: [0.25, 0.5, 0.25, 0] };
    }
    case 'flowChartMerge': return { d: poly([[0, 0], [w, 0], [w / 2, h]]), text: [0.25, 0, 0.25, 0.5] };
    case 'rtTriangle': return { d: poly([[0, 0], [w, h], [0, h]]), text: [0.0833, 0.5833, 0.4167, 0.0833] };
    case 'diamond': case 'flowChartDecision': return { d: poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]), text: [0.25, 0.25, 0.25, 0.25] };
    case 'parallelogram': case 'flowChartInputOutput': {
      const x = name === 'parallelogram' ? s * part('adj', 25000) : w * 0.2;
      return { d: poly([[x, 0], [w, 0], [w - x, h], [0, h]]), text: [0.15, 0.05, 0.15, 0.05] };
    }
    case 'trapezoid': {
      const x = s * part('adj', 25000);
      return { d: poly([[x, 0], [w - x, 0], [w, h], [0, h]]), text: [0.15, 0.1, 0.15, 0] };
    }
    case 'flowChartManualOperation': return { d: poly([[0, 0], [w, 0], [w * 0.8, h], [w * 0.2, h]]), text: [0.2, 0, 0.2, 0] };
    case 'flowChartManualInput': return { d: poly([[0, h * 0.2], [w, 0], [w, h], [0, h]]), text: [0, 0.2, 0, 0] };
    case 'pentagon': return { d: regular(w, h, 5), text: [0.18, 0.25, 0.18, 0] };
    case 'hexagon': case 'flowChartPreparation': {
      const x = name === 'hexagon' ? s * part('adj', 25000) : w * 0.2;
      return { d: poly([[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]]), text: [0.12, 0.12, 0.12, 0.12] };
    }
    case 'heptagon': return { d: regular(w, h, 7) };
    case 'octagon': {
      const x = s * part('adj', 29289);
      return { d: cornered(w, h, [x, x, x, x], true) };
    }
    case 'decagon': return { d: regular(w, h, 10, 0) };
    case 'dodecagon': return { d: regular(w, h, 12, Math.PI / 12) };
    case 'plus': case 'mathPlus': {
      const t = name === 'plus' ? s * part('adj', 25000) : 0;
      const [x, y] = name === 'plus' ? [t, t] : [(w - s * 0.2352) / 2, (h - s * 0.2352) / 2];
      return { d: poly([[x, 0], [w - x, 0], [w - x, y], [w, y], [w, h - y], [w - x, h - y], [w - x, h], [x, h], [x, h - y], [0, h - y], [0, y], [x, y]]) };
    }
    case 'mathMinus': return { d: `M${f(w * 0.13)} ${f(h * 0.38)} H${f(w * 0.87)} V${f(h * 0.62)} H${f(w * 0.13)} Z` };
    case 'mathEqual': return { d: `M${f(w * 0.13)} ${f(h * 0.2)} H${f(w * 0.87)} V${f(h * 0.44)} H${f(w * 0.13)} Z M${f(w * 0.13)} ${f(h * 0.56)} H${f(w * 0.87)} V${f(h * 0.8)} H${f(w * 0.13)} Z` };
    case 'star4': return { d: star(w, h, 4, part('adj', 12500) * 2) };
    case 'star5': return { d: star(w, h, 5, part('adj', 19098) * 2), text: [0.3, 0.38, 0.3, 0.24] };
    case 'star6': return { d: star(w, h, 6, part('adj', 28868) * 2) };
    case 'star7': return { d: star(w, h, 7, part('adj', 34601) * 2) };
    case 'star8': case 'star10': case 'star12': case 'star16': case 'star24': case 'star32':
      return { d: star(w, h, Number(name.slice(4)), part('adj', name === 'star10' ? 42533 : 37500) * 2), text: [0.2, 0.2, 0.2, 0.2] };
    case 'irregularSeal1': return { d: star(w, h, 12, 0.6), text: [0.2, 0.25, 0.2, 0.25] };
    case 'irregularSeal2': return { d: star(w, h, 14, 0.6), text: [0.2, 0.25, 0.2, 0.25] };
    case 'rightArrow': case 'leftArrow': case 'notchedRightArrow': case 'stripedRightArrow': {
      const y = (h * (1 - part('adj1', 50000))) / 2;
      const x = w - Math.min(w, s * part('adj2', 50000));
      const notch = name === 'notchedRightArrow' ? ((h - 2 * y) * (w - x)) / h : 0;
      let pts: Array<[number, number]> = [[0, y], [x, y], [x, 0], [w, h / 2], [x, h], [x, h - y], [0, h - y], ...(notch ? [[notch, h / 2] as [number, number]] : [])];
      if (name === 'leftArrow') pts = pts.map(([px, py]) => [w - px, py]);
      return { d: poly(pts), text: [0, y / h, 0, y / h] };
    }
    case 'upArrow': case 'downArrow': {
      const x = (w * (1 - part('adj1', 50000))) / 2;
      const y = Math.min(h, s * part('adj2', 50000));
      let pts: Array<[number, number]> = [[w / 2, 0], [w, y], [w - x, y], [w - x, h], [x, h], [x, y], [0, y]];
      if (name === 'downArrow') pts = pts.map(([px, py]) => [px, h - py]);
      return { d: poly(pts), text: [x / w, 0, x / w, 0] };
    }
    case 'leftRightArrow': {
      const y = (h * (1 - part('adj1', 50000))) / 2;
      const x = Math.min(w / 2, s * part('adj2', 50000));
      return { d: poly([[0, h / 2], [x, 0], [x, y], [w - x, y], [w - x, 0], [w, h / 2], [w - x, h], [w - x, h - y], [x, h - y], [x, h]]), text: [0.1, y / h, 0.1, y / h] };
    }
    case 'upDownArrow': {
      const x = (w * (1 - part('adj1', 50000))) / 2;
      const y = Math.min(h / 2, s * part('adj2', 50000));
      return { d: poly([[w / 2, 0], [w, y], [w - x, y], [w - x, h - y], [w, h - y], [w / 2, h], [0, h - y], [x, h - y], [x, y], [0, y]]), text: [x / w, 0.1, x / w, 0.1] };
    }
    case 'bentUpArrow': return { d: poly([[0, h * 0.75], [w * 0.75 - s * 0.125, h * 0.75], [w * 0.75 - s * 0.125, s * 0.25], [w - s * 0.5, s * 0.25], [w - s * 0.25, 0], [w, s * 0.25], [w - s * 0.125, s * 0.25], [w - s * 0.125, h], [0, h]]) };
    case 'homePlate': case 'flowChartOffpageConnector': {
      if (name !== 'homePlate') return { d: poly([[0, 0], [w, 0], [w, h * 0.8], [w / 2, h], [0, h * 0.8]]), text: [0, 0, 0, 0.2] };
      const x = w - Math.min(w, s * part('adj', 50000));
      return { d: poly([[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]]), text: [0, 0, (w - x) / w / 2, 0] };
    }
    case 'chevron': {
      const x = Math.min(w, s * part('adj', 50000));
      return { d: poly([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]), text: [x / w, 0, x / w, 0] };
    }
    case 'heart':
      return { d: `M${f(w / 2)} ${f(h / 4)} C${f(w * 0.7083)} ${f(-h / 3)} ${f(w * 1.5208)} ${f(h / 4)} ${f(w / 2)} ${f(h)} C${f(-w * 0.5208)} ${f(h / 4)} ${f(w * 0.2917)} ${f(-h / 3)} ${f(w / 2)} ${f(h / 4)} Z`, text: [0.17, 0.25, 0.17, 0.33] };
    case 'lightningBolt':
      return { d: poly(([[8472, 0], [12860, 6080], [11050, 6797], [16577, 12007], [14767, 12877], [21600, 21600], [10012, 14915], [12222, 13987], [5022, 9705], [7602, 8382], [0, 3890]] as Array<[number, number]>).map(([x, y]) => [(x / 21600) * w, (y / 21600) * h])) };
    case 'sun': {
      const rays = Array.from({ length: 8 }, (_, i) => {
        const t = (i * Math.PI) / 4;
        const at = (r: number, d: number): [number, number] => [w / 2 + (w / 2) * r * Math.cos(t + d), h / 2 + (h / 2) * r * Math.sin(t + d)];
        return poly([at(1, 0), at(0.68, 0.2), at(0.68, -0.2)]);
      });
      return { d: `${ellipse(w / 2, h / 2, w / 4, h / 4)} ${rays.join(' ')}` };
    }
    case 'moon': return { d: `M${f(w)} 0 A${f(w)} ${f(h / 2)} 0 0 0 ${f(w)} ${f(h)} A${f(w * 0.62)} ${f(h * 0.56)} 0 0 1 ${f(w)} 0 Z` };
    case 'cloud': case 'cloudCallout': {
      const puffs: Array<[number, number, number, number]> = [[0.26, 0.36, 0.2, 0.22], [0.46, 0.24, 0.19, 0.22], [0.7, 0.25, 0.19, 0.22], [0.83, 0.47, 0.17, 0.22], [0.72, 0.72, 0.2, 0.22], [0.48, 0.77, 0.2, 0.21], [0.24, 0.7, 0.19, 0.2], [0.14, 0.52, 0.14, 0.18]];
      const n = 72;
      const pts: Array<[number, number]> = [];
      for (let i = 0; i < n; i++) {
        const t = (2 * Math.PI * i) / n;
        let far = 0;
        for (let r = 0.2; r < 0.75; r += 0.005) {
          const [x, y] = [0.5 + r * Math.cos(t), 0.5 + r * Math.sin(t)];
          if (puffs.some(([cx, cy, rx, ry]) => ((x - cx) / rx) ** 2 + ((y - cy) / ry) ** 2 <= 1)) far = r;
        }
        pts.push([w * Math.max(0, Math.min(1, 0.5 + far * Math.cos(t))), h * Math.max(0, Math.min(1, 0.5 + far * Math.sin(t)))]);
      }
      const tail = name === 'cloudCallout' ? ` ${ellipse(w / 2 + w * part('adj1', -20833), h / 2 + h * part('adj2', 62500), s * 0.04, s * 0.04)}` : '';
      return { d: poly(pts) + tail, text: [0.15, 0.18, 0.15, 0.2] };
    }
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': {
      const tx = w / 2 + w * part('adj1', -20833);
      const ty = h / 2 + h * part('adj2', 62500);
      if (name === 'wedgeEllipseCallout') {
        const t = Math.atan2((ty - h / 2) * w, (tx - w / 2) * h);
        const at = (d: number): [number, number] => [w / 2 + (w / 2) * Math.cos(t + d), h / 2 + (h / 2) * Math.sin(t + d)];
        const [p, q] = [at(0.19), at(-0.19)];
        return { d: `M${f(p[0])} ${f(p[1])} A${f(w / 2)} ${f(h / 2)} 0 1 1 ${f(q[0])} ${f(q[1])} L${f(tx)} ${f(ty)} Z`, text: [0.1464, 0.1464, 0.1464, 0.1464] };
      }
      const [dx, dy] = [tx - w / 2, ty - h / 2];
      const r = name === 'wedgeRoundRectCallout' ? s * part('adj3', 16667) : 0;
      const vertical = Math.abs(dy) * w > Math.abs(dx) * h;
      const inside = tx >= 0 && tx <= w && ty >= 0 && ty <= h;
      const [x1, x2] = dx > 0 ? [w * 0.5833, w * 0.8333] : [w * 0.1667, w * 0.4167];
      const [y1, y2] = dy > 0 ? [h * 0.5833, h * 0.8333] : [h * 0.1667, h * 0.4167];
      const c = (x: number, y: number) => (r > 0 ? ` A${f(r)} ${f(r)} 0 0 1 ${f(x)} ${f(y)}` : '');
      const tip = `L${f(tx)} ${f(ty)}`;
      const up = vertical && !inside && dy < 0 ? ` L${f(x1)} 0 ${tip} L${f(x2)} 0` : '';
      const rt = !vertical && !inside && dx > 0 ? ` L${f(w)} ${f(y1)} ${tip} L${f(w)} ${f(y2)}` : '';
      const dn = vertical && !inside && dy > 0 ? ` L${f(x2)} ${f(h)} ${tip} L${f(x1)} ${f(h)}` : '';
      const lf = !vertical && !inside && dx <= 0 ? ` L0 ${f(y2)} ${tip} L0 ${f(y1)}` : '';
      return { d: `M${f(r)} 0${up} L${f(w - r)} 0${c(w, r)}${rt} L${f(w)} ${f(h - r)}${c(w - r, h)}${dn} L${f(r)} ${f(h)}${c(0, h - r)}${lf} L0 ${f(r)}${c(r, 0)} Z` };
    }
    case 'donut': {
      const r = s * Math.min(0.5, part('adj', 25000));
      const [rx, ry] = [w / 2 - r, h / 2 - r];
      return { d: `${ellipse(w / 2, h / 2, w / 2, h / 2)} M${f(w / 2 - rx)} ${f(h / 2)} A${f(rx)} ${f(ry)} 0 1 0 ${f(w / 2 + rx)} ${f(h / 2)} A${f(rx)} ${f(ry)} 0 1 0 ${f(w / 2 - rx)} ${f(h / 2)} Z`, text: [0.1464, 0.1464, 0.1464, 0.1464] };
    }
    case 'frame': {
      const t = s * part('adj1', 12500);
      return { d: `${box.d} M${f(t)} ${f(t)} L${f(t)} ${f(h - t)} L${f(w - t)} ${f(h - t)} L${f(w - t)} ${f(t)} Z`, text: [t / w, t / h, t / w, t / h] };
    }
    case 'halfFrame': {
      const [x, y] = [s * part('adj2', 33333), s * part('adj1', 33333)];
      return { d: poly([[0, 0], [w, 0], [w - (y * w) / h, y], [x, y], [x, h - (x * h) / w], [0, h]]) };
    }
    case 'corner': {
      const [y, x] = [s * part('adj1', 50000), s * part('adj2', 50000)];
      return { d: poly([[0, 0], [x, 0], [x, h - y], [w, h - y], [w, h], [0, h]]) };
    }
    case 'can': case 'flowChartMagneticDisk': {
      const r = name === 'can' ? (s * part('adj', 25000)) / 2 : h / 6;
      return {
        d: `M0 ${f(r)} A${f(w / 2)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} L${f(w)} ${f(h - r)} A${f(w / 2)} ${f(r)} 0 0 1 0 ${f(h - r)} Z`,
        lines: `M${f(w)} ${f(r)} A${f(w / 2)} ${f(r)} 0 0 1 0 ${f(r)}`,
        text: [0, (2 * r) / h, 0, r / h],
      };
    }
    case 'cube': {
      const t = s * part('adj', 25000);
      return {
        d: poly([[0, t], [t, 0], [w, 0], [w, h - t], [w - t, h], [0, h]]),
        lines: `M0 ${f(t)} L${f(w - t)} ${f(t)} L${f(w)} 0 M${f(w - t)} ${f(t)} L${f(w - t)} ${f(h)}`,
        text: [0, t / h, t / w, 0],
      };
    }
    case 'bevel': {
      const t = s * part('adj', 12500);
      return { d: box.d, lines: `M${f(t)} ${f(t)} H${f(w - t)} V${f(h - t)} H${f(t)} Z M0 0 L${f(t)} ${f(t)} M${f(w)} 0 L${f(w - t)} ${f(t)} M${f(w)} ${f(h)} L${f(w - t)} ${f(h - t)} M0 ${f(h)} L${f(t)} ${f(h - t)}`, text: [t / w, t / h, t / w, t / h] };
    }
    case 'foldedCorner': {
      const t = s * part('adj', 16667);
      return { d: poly([[0, 0], [w, 0], [w, h - t], [w - t, h], [0, h]]), lines: `M${f(w - t)} ${f(h)} L${f(w - t * 0.8)} ${f(h - t * 0.8)} L${f(w)} ${f(h - t)}`, text: [0, 0, 0, t / h] };
    }
    case 'arc': case 'pie': case 'chord': case 'blockArc': {
      const from = a('adj1', name === 'arc' ? 16200000 : name === 'blockArc' ? 10800000 : 0) / 60000;
      const to = a('adj2', name === 'arc' ? 0 : name === 'blockArc' ? 0 : 16200000) / 60000;
      const sweep = (((to - from) % 360) + 360) % 360 || 360;
      const [p, q] = [arcPoint(w, h, from), arcPoint(w, h, to)];
      const large = sweep > 180 ? 1 : 0;
      const d = `M${f(p[0])} ${f(p[1])} A${f(w / 2)} ${f(h / 2)} 0 ${large} 1 ${f(q[0])} ${f(q[1])}`;
      if (name === 'arc') return { d, open: true };
      if (name === 'chord') return { d: `${d} Z` };
      if (name === 'pie') return { d: `${d} L${f(w / 2)} ${f(h / 2)} Z` };
      const t = s * part('adj3', 25000);
      const k = [(w - 2 * t) / w, (h - 2 * t) / h];
      const inner = (z: [number, number]): [number, number] => [w / 2 + (z[0] - w / 2) * k[0], h / 2 + (z[1] - h / 2) * k[1]];
      const [p2, q2] = [inner(p), inner(q)];
      return { d: `${d} L${f(q2[0])} ${f(q2[1])} A${f((w / 2) * k[0])} ${f((h / 2) * k[1])} 0 ${large} 0 ${f(p2[0])} ${f(p2[1])} Z` };
    }
    case 'leftBrace': case 'rightBrace': {
      const r = Math.min(h / 4, s * part('adj1', 8333));
      const m = h * part('adj2', 50000);
      const x = w / 2;
      const d = `M${f(w)} ${f(h)} A${f(x)} ${f(r)} 0 0 1 ${f(x)} ${f(h - r)} L${f(x)} ${f(m + r)} A${f(x)} ${f(r)} 0 0 0 0 ${f(m)} A${f(x)} ${f(r)} 0 0 0 ${f(x)} ${f(m - r)} L${f(x)} ${f(r)} A${f(x)} ${f(r)} 0 0 1 ${f(w)} 0`;
      const e = `M0 0 A${f(x)} ${f(r)} 0 0 1 ${f(x)} ${f(r)} L${f(x)} ${f(m - r)} A${f(x)} ${f(r)} 0 0 0 ${f(w)} ${f(m)} A${f(x)} ${f(r)} 0 0 0 ${f(x)} ${f(m + r)} L${f(x)} ${f(h - r)} A${f(x)} ${f(r)} 0 0 1 0 ${f(h)}`;
      return { d: name === 'leftBrace' ? d : e, open: true };
    }
    case 'leftBracket': case 'rightBracket': {
      const r = Math.min(h / 2, s * part('adj', 8333));
      return {
        d: name === 'leftBracket'
          ? `M${f(w)} 0 A${f(w)} ${f(r)} 0 0 0 0 ${f(r)} L0 ${f(h - r)} A${f(w)} ${f(r)} 0 0 0 ${f(w)} ${f(h)}`
          : `M0 0 A${f(w)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} L${f(w)} ${f(h - r)} A${f(w)} ${f(r)} 0 0 1 0 ${f(h)}`,
        open: true,
      };
    }
    case 'bracketPair': case 'bracePair': {
      const r = s * part('adj', name === 'bracketPair' ? 16667 : 8333);
      return { d: `M${f(r)} 0 A${f(r)} ${f(r)} 0 0 0 0 ${f(r)} L0 ${f(h - r)} A${f(r)} ${f(r)} 0 0 0 ${f(r)} ${f(h)} M${f(w - r)} 0 A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)} L${f(w)} ${f(h - r)} A${f(r)} ${f(r)} 0 0 1 ${f(w - r)} ${f(h)}`, open: true };
    }
    case 'smileyFace': {
      const eye = (x: number) => ellipse(x, h * 0.36, w * 0.052, h * 0.052);
      return { d: ellipse(w / 2, h / 2, w / 2, h / 2), lines: `${eye(w * 0.36)} ${eye(w * 0.64)} M${f(w * 0.23)} ${f(h * 0.72)} Q${f(w / 2)} ${f(h * 0.98)} ${f(w * 0.77)} ${f(h * 0.72)}` };
    }
    case 'noSmoking': {
      const t = s * part('adj', 18750);
      return { d: `${ellipse(w / 2, h / 2, w / 2, h / 2)}`, lines: `${ellipse(w / 2, h / 2, w / 2 - t, h / 2 - t)} M${f(w * 0.2)} ${f(h * 0.2)} L${f(w * 0.8)} ${f(h * 0.8)}` };
    }
    case 'teardrop': return { d: `M0 ${f(h / 2)} A${f(w / 2)} ${f(h / 2)} 0 0 1 ${f(w / 2)} 0 L${f(w)} 0 L${f(w)} ${f(h / 2)} A${f(w / 2)} ${f(h / 2)} 0 0 1 0 ${f(h / 2)} Z` };
    case 'diagStripe': return { d: poly([[0, h * part('adj', 50000)], [w * part('adj', 50000), 0], [w, 0], [0, h]]) };
    case 'ribbon2': case 'ribbon': {
      const t = h * 0.16667;
      const up = name === 'ribbon2';
      const y = (v: number) => (up ? h - v : v);
      return {
        d: poly([[0, y(t)], [w * 0.25, y(t)], [w * 0.25, y(0)], [w * 0.75, y(0)], [w * 0.75, y(t)], [w, y(t)], [w * 0.875, y(t + (h - t) / 2)], [w, y(h)], [w * 0.625, y(h)], [w * 0.625, y(h - t)], [w * 0.375, y(h - t)], [w * 0.375, y(h)], [0, y(h)], [w * 0.125, y(t + (h - t) / 2)]]),
        text: [0.25, up ? 0.167 : 0, 0.25, up ? 0 : 0.167],
      };
    }
    case 'wave': case 'flowChartPunchedTape': case 'doubleWave': {
      const t = h * (name === 'flowChartPunchedTape' ? 0.1 : part('adj1', name === 'wave' ? 12500 : 6250));
      return { d: `M0 ${f(t)} C${f(w / 3)} ${f(-t * 2.33)} ${f((2 * w) / 3)} ${f(t * 4.33)} ${f(w)} ${f(t)} L${f(w)} ${f(h - t)} C${f((2 * w) / 3)} ${f(h + t * 2.33)} ${f(w / 3)} ${f(h - t * 4.33)} 0 ${f(h - t)} Z`, text: [0, (2 * t) / h, 0, (2 * t) / h] };
    }
    case 'flowChartTerminator': return { d: cornered(w, h, Array.from({ length: 4 }, () => s / 2)), text: [0.05, 0.1, 0.05, 0.1] };
    case 'flowChartDocument': return { d: `M0 0 L${f(w)} 0 L${f(w)} ${f(h * 0.8)} C${f(w / 2)} ${f(h * 0.8)} ${f(w / 2)} ${f(h * 1.1)} 0 ${f(h * 0.93)} Z`, text: [0, 0, 0, 0.2] };
    case 'flowChartMultidocument':
      return { d: `M0 ${f(h * 0.17)} H${f(w * 0.07)} V${f(h * 0.085)} H${f(w * 0.137)} V0 H${f(w)} V${f(h * 0.76)} H${f(w * 0.93)} V${f(h * 0.84)} H${f(w * 0.86)} V${f(h * 0.93)} C${f(w * 0.43)} ${f(h * 0.93)} ${f(w * 0.43)} ${f(h * 1.08)} 0 ${f(h * 0.95)} Z`, lines: `M${f(w * 0.07)} ${f(h * 0.17)} H${f(w * 0.86)} V${f(h * 0.84)} M${f(w * 0.137)} ${f(h * 0.085)} H${f(w * 0.93)} V${f(h * 0.76)}`, text: [0, 0.17, 0.14, 0.2] };
    case 'flowChartPredefinedProcess': return { d: box.d, lines: `M${f(w / 8)} 0 V${f(h)} M${f((w * 7) / 8)} 0 V${f(h)}`, text: [0.125, 0, 0.125, 0] };
    case 'flowChartInternalStorage': return { d: box.d, lines: `M${f(w / 8)} 0 V${f(h)} M0 ${f(h / 8)} H${f(w)}`, text: [0.125, 0.125, 0, 0] };
    case 'flowChartDelay': return { d: `M0 0 L${f(w / 2)} 0 A${f(w / 2)} ${f(h / 2)} 0 0 1 ${f(w / 2)} ${f(h)} L0 ${f(h)} Z` };
    case 'flowChartDisplay': return { d: `M0 ${f(h / 2)} L${f(w / 6)} 0 L${f((w * 5) / 6)} 0 A${f(w / 6)} ${f(h / 2)} 0 0 1 ${f((w * 5) / 6)} ${f(h)} L${f(w / 6)} ${f(h)} Z`, text: [0.1667, 0, 0.1667, 0] };
    case 'flowChartOnlineStorage': return { d: `M${f(w / 6)} 0 L${f(w)} 0 A${f(w / 6)} ${f(h / 2)} 0 0 0 ${f(w)} ${f(h)} L${f(w / 6)} ${f(h)} A${f(w / 6)} ${f(h / 2)} 0 0 1 ${f(w / 6)} 0 Z`, text: [0.1667, 0, 0.1667, 0] };
    case 'flowChartSort': return { d: poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]), lines: `M0 ${f(h / 2)} H${f(w)}` };
    case 'flowChartCollate': return { d: poly([[0, 0], [w, 0], [0, h], [w, h]]) };
    case 'flowChartSummingJunction': return { d: ellipse(w / 2, h / 2, w / 2, h / 2), lines: `M${f(w * 0.1464)} ${f(h * 0.1464)} L${f(w * 0.8536)} ${f(h * 0.8536)} M${f(w * 0.8536)} ${f(h * 0.1464)} L${f(w * 0.1464)} ${f(h * 0.8536)}` };
    case 'flowChartOr': return { d: ellipse(w / 2, h / 2, w / 2, h / 2), lines: `M${f(w / 2)} 0 V${f(h)} M0 ${f(h / 2)} H${f(w)}` };
    case 'rightArrowCallout': return { d: poly([[0, 0], [w * 0.65, 0], [w * 0.65, h * 0.375], [w - s * 0.25, h * 0.375], [w - s * 0.25, h * 0.25], [w, h / 2], [w - s * 0.25, h * 0.75], [w - s * 0.25, h * 0.625], [w * 0.65, h * 0.625], [w * 0.65, h], [0, h]]), text: [0, 0, 0.35, 0] };
    case 'downArrowCallout': return { d: poly([[0, 0], [w, 0], [w, h * 0.65], [w * 0.625, h * 0.65], [w * 0.625, h - s * 0.25], [w * 0.75, h - s * 0.25], [w / 2, h], [w * 0.25, h - s * 0.25], [w * 0.375, h - s * 0.25], [w * 0.375, h * 0.65], [0, h * 0.65]]), text: [0, 0, 0, 0.35] };
    case 'borderCallout1': case 'accentBorderCallout1': case 'callout1': {
      const at = (n: string, d: number, size: number) => size * part(n, d);
      return { d: box.d, lines: `M${f(at('adj2', -8333, w))} ${f(at('adj1', 18750, h))} L${f(at('adj4', -38333, w))} ${f(at('adj3', 112500, h))}` };
    }
    default:
      return box;
  }
}

/** Outline drawn point by point (custGeom), including its formulas. */
export function customOutline(geom: Element, w: number, h: number): Outline[] {
  const vars: Record<string, number> = {
    w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, wd2: w / 2, hd2: h / 2, wd4: w / 4, hd4: h / 4, wd3: w / 3, hd3: h / 3, wd8: w / 8, hd8: h / 8,
    ss: Math.min(w, h), ls: Math.max(w, h), ssd2: Math.min(w, h) / 2, ssd4: Math.min(w, h) / 4, ssd8: Math.min(w, h) / 8,
    cd4: 5400000, cd2: 10800000, '3cd4': 16200000, cd8: 2700000,
  };
  const EMU = 12700;
  // Formulas count in EMU, so the box is given in EMU too
  for (const k of Object.keys(vars)) if (!/cd/.test(k)) vars[k] *= EMU;
  const val = (t: string | undefined) => (t === undefined ? 0 : vars[t] ?? (Number(t) || 0));
  const rad = (v: number) => (v / 60000) * (Math.PI / 180);
  for (const list of ['avLst', 'gdLst']) {
    for (const g of kids(kid(geom, list), 'gd')) {
      const [op, x, y, z] = attr(g, 'fmla').trim().split(/\s+/);
      const [a, b, c] = [val(x), val(y), val(z)];
      const out: Record<string, () => number> = {
        val: () => a, '*/': () => (a * b) / (c || 1), '+-': () => a + b - c, '+/': () => (a + b) / (c || 1), '?:': () => (a > 0 ? b : c),
        abs: () => Math.abs(a), sqrt: () => Math.sqrt(Math.max(0, a)), max: () => Math.max(a, b), min: () => Math.min(a, b),
        pin: () => (b < a ? a : b > c ? c : b), mod: () => Math.sqrt(a * a + b * b + c * c),
        sin: () => a * Math.sin(rad(b)), cos: () => a * Math.cos(rad(b)), tan: () => a * Math.tan(rad(b)),
        at2: () => (Math.atan2(b, a) * 180 * 60000) / Math.PI,
        cat2: () => a * Math.cos(Math.atan2(c, b)), sat2: () => a * Math.sin(Math.atan2(c, b)),
      };
      vars[attr(g, 'name')] = out[op]?.() ?? 0;
    }
  }
  return kids(kid(geom, 'pathLst'), 'path').map((path): Outline => {
    const [pw, ph] = [Number(attr(path, 'w')) || 0, Number(attr(path, 'h')) || 0];
    const sx = pw ? w / pw : 1 / EMU;
    const sy = ph ? h / ph : 1 / EMU;
    let d = '';
    let [cx, cy] = [0, 0];
    let closed = false;
    for (const cmd of kids(path)) {
      const pts = kids(cmd, 'pt').map((p): [number, number] => [val(attr(p, 'x')) * sx, val(attr(p, 'y')) * sy]);
      const all = pts.map((p) => `${f(p[0])} ${f(p[1])}`).join(' ');
      if (cmd.localName === 'close') {
        d += ' Z';
        closed = true;
        continue;
      }
      if (cmd.localName === 'arcTo') {
        const [rx, ry] = [val(attr(cmd, 'wR')) * sx, val(attr(cmd, 'hR')) * sy];
        const start = rad(val(attr(cmd, 'stAng')));
        const sweep = rad(val(attr(cmd, 'swAng')));
        const at = (t: number): [number, number] => {
          const k = Math.atan2(rx * Math.sin(t), ry * Math.cos(t));
          return [rx * Math.cos(k), ry * Math.sin(k)];
        };
        const p = at(start);
        const steps = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2)));
        const [ox, oy] = [cx - p[0], cy - p[1]];
        for (let i = 1; i <= steps; i++) {
          const q = at(start + (sweep * i) / steps);
          [cx, cy] = [ox + q[0], oy + q[1]];
          d += ` A${f(rx)} ${f(ry)} 0 0 ${sweep > 0 ? 1 : 0} ${f(cx)} ${f(cy)}`;
        }
        continue;
      }
      const letter: Record<string, string> = { moveTo: 'M', lnTo: 'L', cubicBezTo: 'C', quadBezTo: 'Q' };
      if (!letter[cmd.localName] || pts.length === 0) continue;
      d += ` ${letter[cmd.localName]}${all}`;
      [cx, cy] = pts[pts.length - 1];
    }
    const noFill = attr(path, 'fill') === 'none';
    return { d: d.trim(), open: noFill || !closed };
  }).filter((o) => o.d.startsWith('M'));
}
