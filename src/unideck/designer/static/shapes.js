/* Preview geometry for DrawingML preset shapes (approximations of PowerPoint's defaults).
 * shapePath(type, w, h) -> {d, evenodd} in pixel space.
 */
'use strict';

const Shapes = (() => {
  const poly = (pts) => 'M' + pts.map((p) => p[0].toFixed(2) + ' ' + p[1].toFixed(2)).join(' L') + ' Z';

  function roundRectPath(w, h, r, corners = [1, 1, 1, 1]) {
    // corners: tl, tr, br, bl
    const [tl, tr, br, bl] = corners.map((c) => (c ? r : 0));
    return `M${tl} 0 H${w - tr} ${tr ? `A${tr} ${tr} 0 0 1 ${w} ${tr}` : ''} V${h - br} ` +
      `${br ? `A${br} ${br} 0 0 1 ${w - br} ${h}` : ''} H${bl} ${bl ? `A${bl} ${bl} 0 0 1 0 ${h - bl}` : ''} ` +
      `V${tl} ${tl ? `A${tl} ${tl} 0 0 1 ${tl} 0` : ''} Z`;
  }

  function ellipsePath(cx, cy, rx, ry) {
    return `M${cx - rx} ${cy} A${rx} ${ry} 0 1 0 ${cx + rx} ${cy} A${rx} ${ry} 0 1 0 ${cx - rx} ${cy} Z`;
  }

  // right arrow in a (w,h) box, then mapped by `map`
  function arrowPts(w, h) {
    const head = Math.min(w, h * 0.5 * 2) * 0.5;
    const t = h * 0.25;
    return [[0, t], [w - head, t], [w - head, 0], [w, h / 2], [w - head, h], [w - head, h - t], [0, h - t]];
  }

  function shapePath(type, w, h) {
    w = Math.max(w, 0.01);
    h = Math.max(h, 0.01);
    const m = Math.min(w, h);
    switch (type) {
      case 'roundRect': return { d: roundRectPath(w, h, m * 0.16667) };
      case 'round2SameRect': return { d: roundRectPath(w, h, m * 0.16667, [1, 1, 0, 0]) };
      case 'flowChartTerminator': return { d: roundRectPath(w, h, m / 2) };
      case 'snip1Rect': { const s = m * 0.16667; return { d: poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]]) }; }
      case 'ellipse': return { d: ellipsePath(w / 2, h / 2, w / 2, h / 2) };
      case 'triangle': return { d: poly([[w / 2, 0], [w, h], [0, h]]) };
      case 'rtTriangle': return { d: poly([[0, 0], [w, h], [0, h]]) };
      case 'diamond': return { d: poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]) };
      case 'parallelogram': { const a = m * 0.25; return { d: poly([[a, 0], [w, 0], [w - a, h], [0, h]]) }; }
      case 'trapezoid': { const a = m * 0.25; return { d: poly([[a, 0], [w - a, 0], [w, h], [0, h]]) }; }
      case 'pentagon': return { d: poly([[w / 2, 0], [w, h * 0.382], [w * 0.809, h], [w * 0.191, h], [0, h * 0.382]]) };
      case 'hexagon': { const a = m * 0.25; return { d: poly([[a, 0], [w - a, 0], [w, h / 2], [w - a, h], [a, h], [0, h / 2]]) }; }
      case 'octagon': {
        const a = m * 0.29289;
        return { d: poly([[a, 0], [w - a, 0], [w, a], [w, h - a], [w - a, h], [a, h], [0, h - a], [0, a]]) };
      }
      case 'homePlate': { const a = Math.min(w, m * 0.5); return { d: poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h]]) }; }
      case 'chevron': { const a = Math.min(w / 2, m * 0.5); return { d: poly([[0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h], [a, h / 2]]) }; }
      case 'rightArrow': return { d: poly(arrowPts(w, h)) };
      case 'leftArrow': return { d: poly(arrowPts(w, h).map(([x, y]) => [w - x, y])) };
      case 'downArrow': return { d: poly(arrowPts(h, w).map(([x, y]) => [y, x])) };
      case 'upArrow': return { d: poly(arrowPts(h, w).map(([x, y]) => [y, h - x])) };
      case 'leftRightArrow': {
        const head = Math.min(w / 2, m * 0.5), t = h * 0.25;
        return { d: poly([[0, h / 2], [head, 0], [head, t], [w - head, t], [w - head, 0], [w, h / 2],
          [w - head, h], [w - head, h - t], [head, h - t], [head, h]]) };
      }
      case 'star5': {
        const pts = [];
        for (let i = 0; i < 10; i++) {
          const r = i % 2 ? 0.382 : 1;
          const a = -Math.PI / 2 + (i * Math.PI) / 5;
          pts.push([w / 2 + (w / 2) * r * Math.cos(a), h * 0.525 + (h * 0.525) * r * Math.sin(a)]);
        }
        return { d: poly(pts) };
      }
      case 'plus': {
        const a = m * 0.25;
        return { d: poly([[a, 0], [w - a, 0], [w - a, a], [w, a], [w, h - a], [w - a, h - a], [w - a, h], [a, h], [a, h - a],
          [0, h - a], [0, a], [a, a]]) };
      }
      case 'donut': {
        const a = m * 0.25;
        return { d: ellipsePath(w / 2, h / 2, w / 2, h / 2) + ' ' + ellipsePath(w / 2, h / 2, w / 2 - a, h / 2 - a), evenodd: true };
      }
      case 'frame': {
        const a = m * 0.125;
        return { d: poly([[0, 0], [w, 0], [w, h], [0, h]]) + ' ' + poly([[a, a], [w - a, a], [w - a, h - a], [a, h - a]]), evenodd: true };
      }
      case 'wedgeRectCallout':
        return { d: poly([[0, 0], [w, 0], [w, h], [w * 0.4167, h], [w * 0.2917, h * 1.125], [w * 0.1667, h], [0, h]]) };
      case 'wedgeRoundRectCallout': {
        const r = m * 0.16667;
        return { d: `M${r} 0 H${w - r} A${r} ${r} 0 0 1 ${w} ${r} V${h - r} A${r} ${r} 0 0 1 ${w - r} ${h} ` +
          `H${w * 0.4167} L${w * 0.2917} ${h * 1.125} L${w * 0.1667} ${h} H${r} A${r} ${r} 0 0 1 0 ${h - r} V${r} A${r} ${r} 0 0 1 ${r} 0 Z` };
      }
      case 'heart':
        return { d: `M${w * 0.5} ${h * 0.25} C${w * 0.5} ${h * -0.05} 0 ${h * -0.05} 0 ${h * 0.3} ` +
          `C0 ${h * 0.6} ${w * 0.5} ${h * 0.8} ${w * 0.5} ${h} C${w * 0.5} ${h * 0.8} ${w} ${h * 0.6} ${w} ${h * 0.3} ` +
          `C${w} ${h * -0.05} ${w * 0.5} ${h * -0.05} ${w * 0.5} ${h * 0.25} Z` };
      case 'rect':
      default:
        return { d: poly([[0, 0], [w, 0], [w, h], [0, h]]) };
    }
  }

  // stroke-dasharray as multiples of the stroke width
  const DASH = {
    solid: null, sysDot: [1, 1], sysDash: [3, 1], dash: [4, 3], dashDot: [4, 3, 1, 3],
    lgDash: [8, 3], lgDashDot: [8, 3, 1, 3],
  };
  function dashArray(dash, widthPx) {
    const d = DASH[dash];
    if (!d) return '';
    return d.map((v) => (v * Math.max(widthPx, 1)).toFixed(2)).join(' ');
  }

  // arrow marker content in a 10x10 box, ref point at the tip (10,5)
  const MARKERS = {
    triangle: '<path d="M0 0 L10 5 L0 10 Z"/>',
    stealth: '<path d="M0 0 L10 5 L0 10 L3 5 Z"/>',
    arrow: '<path d="M1 1 L9 5 L1 9" fill="none" stroke-width="1.6" stroke="currentColor"/>',
    diamond: '<path d="M0 5 L5 0 L10 5 L5 10 Z"/>',
    oval: '<circle cx="5" cy="5" r="4.5"/>',
  };
  function markerDef(id, type, color) {
    if (!MARKERS[type]) return '';
    const refX = type === 'diamond' || type === 'oval' ? 5 : 9;
    return `<marker id="${id}" viewBox="0 0 10 10" refX="${refX}" refY="5" markerWidth="3.5" markerHeight="3.5" ` +
      `orient="auto-start-reverse" markerUnits="strokeWidth" style="color:${color}" fill="${color}">${MARKERS[type]}</marker>`;
  }

  return { shapePath, dashArray, markerDef };
})();
