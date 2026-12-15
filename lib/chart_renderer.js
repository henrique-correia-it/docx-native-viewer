'use strict';

/**
 * Native DrawingML chart renderer (c:chartSpace -> SVG).
 * Covers the chart families that make up the vast majority of real decks: column/bar (clustered,
 * stacked, 100%), line, area, pie/doughnut and scatter, including combos and a secondary value axis.
 * Values come from the cached data (c:numCache / c:strCache) that PowerPoint always stores in the part.
 *
 * Built through a factory so the shared colour/text helpers are injected by pptx_renderer.js.
 */
function createChartRenderer(h) {
  const { fmt, escapeHtml, cssString, resolveColorNode, colorToCss, mapFontSpec } = h;

  const BAR_TYPES = new Set(['barChart', 'bar3DChart']);
  const LINE_TYPES = new Set(['lineChart', 'line3DChart', 'stockChart']);
  const AREA_TYPES = new Set(['areaChart', 'area3DChart']);
  const PIE_TYPES = new Set(['pieChart', 'pie3DChart', 'doughnutChart', 'ofPieChart']);
  const SCATTER_TYPES = new Set(['scatterChart', 'bubbleChart']);
  const ALL_TYPES = new Set([...BAR_TYPES, ...LINE_TYPES, ...AREA_TYPES, ...PIE_TYPES, ...SCATTER_TYPES, 'radarChart']);

  const valAttr = (node, name, fallback) => {
    const n = node?.child(name);
    const v = n?.attr('val');
    return v === undefined ? fallback : v;
  };
  const boolVal = (node, name, fallback) => {
    const n = node?.child(name);
    if (!n) return fallback;
    const v = n.attr('val', '1');
    return v === '1' || v === 'true';
  };

  // ---------- Data caches ----------

  function readCache(ref) {
    if (!ref) return { values: [], formatCode: null };
    const cache =
      ref.child('numCache') || ref.child('strCache') || ref.child('multiLvlStrCache') || ref.find('numCache') || ref.find('strCache') || ref;
    let ptNodes = cache.childrenOf('pt');
    if (!ptNodes.length) {
      const lvl = cache.childrenOf('lvl');
      // Multi-level categories: the innermost level (last) holds the leaf labels
      if (lvl.length) ptNodes = lvl[lvl.length - 1].childrenOf('pt');
    }
    const count = Number(cache.child('ptCount')?.attr('val', ptNodes.length)) || ptNodes.length;
    const values = new Array(count).fill(null);
    for (const pt of ptNodes) {
      const idx = Number(pt.attr('idx', 0));
      if (idx >= 0 && idx < count) values[idx] = pt.child('v')?.text ?? null;
    }
    return { values, formatCode: cache.child('formatCode')?.text || null };
  }

  function readRefNode(node) {
    if (!node) return null;
    return node.child('numRef') || node.child('strRef') || node.child('multiLvlStrRef') || node.child('numLit') || node.child('strLit') || null;
  }

  function seriesName(ser) {
    const tx = ser.child('tx');
    if (!tx) return null;
    const v = tx.child('v')?.text;
    if (v) return v;
    const c = readCache(readRefNode(tx));
    return c.values.find((s) => s !== null) ?? null;
  }

  // ---------- Colours ----------

  function mixHex(hex, target, f) {
    const n = parseInt(hex.slice(1), 16);
    const t = parseInt(target.slice(1), 16);
    const ch = (sh) => Math.round(((n >> sh) & 255) * (1 - f) + ((t >> sh) & 255) * f);
    return `#${((1 << 24) | (ch(16) << 16) | (ch(8) << 8) | ch(0)).toString(16).slice(1).toUpperCase()}`;
  }

  function paletteColor(i, ctx) {
    const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map(
      (k) => `#${(ctx.themeColors?.[k] || '4F81BD').toUpperCase()}`
    );
    const base = accents[i % 6];
    const cycle = Math.floor(i / 6);
    if (cycle === 0) return { hex: base, alpha: 1 };
    return { hex: cycle % 2 === 1 ? mixHex(base, '#000000', 0.4) : mixHex(base, '#FFFFFF', 0.4), alpha: 1 };
  }

  function spPrFill(spPr, ctx) {
    if (!spPr) return undefined;
    if (spPr.child('noFill')) return null;
    const solid = spPr.child('solidFill');
    if (solid) return resolveColorNode(solid, ctx);
    const grad = spPr.child('gradFill');
    if (grad) {
      const first = grad.child('gsLst')?.child('gs');
      if (first) return resolveColorNode(first, ctx);
    }
    return undefined;
  }

  function spPrLine(spPr, ctx) {
    const ln = spPr?.child('ln');
    if (!ln) return undefined;
    if (ln.child('noFill')) return null;
    const color = ln.child('solidFill') ? resolveColorNode(ln.child('solidFill'), ctx) : undefined;
    const w = ln.attr('w') !== undefined ? Number(ln.attr('w')) / 12700 : undefined;
    const dash = ln.child('prstDash')?.attr('val');
    return { color, width: w, dash };
  }

  // ---------- Text ----------

  function textProps(txPr, ctx, fallback) {
    const defRPr = txPr?.find('defRPr');
    const sz = defRPr?.attr('sz');
    const latin = defRPr?.child('latin')?.attr('typeface');
    const color = defRPr?.child('solidFill') ? resolveColorNode(defRPr.child('solidFill'), ctx) : null;
    const b = defRPr?.attr('b');
    return {
      size: sz ? Number(sz) / 100 : fallback.size,
      family: latin ? mapFontSpec(latin, ctx).family : fallback.family,
      color: color || fallback.color,
      bold: b !== undefined ? b === '1' || b === 'true' : fallback.bold,
    };
  }

  function svgText(x, y, str, tp, opts = {}) {
    const anchor = opts.anchor || 'middle';
    const baseline = opts.baseline || 'central';
    const rot = opts.rotate ? ` transform="rotate(${fmt(opts.rotate)} ${fmt(x)} ${fmt(y)})"` : '';
    const weight = (opts.bold ?? tp.bold) ? ' font-weight="700"' : '';
    return `<text x="${fmt(x)}" y="${fmt(y)}" font-family="'${cssString(tp.family)}', 'IBM Plex Sans', sans-serif" font-size="${fmt(opts.size || tp.size)}" fill="${colorToCss(tp.color)}" text-anchor="${anchor}" dominant-baseline="${baseline}"${weight}${rot}>${escapeHtml(str)}</text>`;
  }

  // Per-character advance (em) for typical proportional UI fonts (Calibri/Aptos-like), slightly generous
  const charEm = (ch) => {
    if (/[ilj.,:;'!|\s]/.test(ch)) return 0.27;
    if (/[ftr()\[\]\-]/.test(ch)) return 0.36;
    if (/[mwMW@%]/.test(ch)) return 0.85;
    if (/[A-Z]/.test(ch)) return 0.6;
    if (/[0-9]/.test(ch)) return 0.51;
    return ch.charCodeAt(0) > 0x2e80 ? 1 : 0.5;
  };
  const approxWidth = (str, size) => {
    let em = 0;
    for (const ch of String(str)) em += charEm(ch);
    return em * size;
  };

  function wrapWords(str, maxW, size) {
    const words = String(str).split(/\s+/).filter(Boolean);
    const lines = [];
    let cur = '';
    for (const w of words) {
      const next = cur ? `${cur} ${w}` : w;
      if (cur && approxWidth(next, size) > maxW) {
        lines.push(cur);
        cur = w;
      } else {
        cur = next;
      }
    }
    if (cur) lines.push(cur);
    return lines.length ? lines : [''];
  }

  // ---------- Number formatting ----------

  const nfCache = new Map();
  function formatNumber(v, code) {
    if (v === null || v === undefined || v === '') return '';
    const num = Number(v);
    if (!Number.isFinite(num)) return String(v);
    const c = code && code !== 'General' ? code.split(';')[0] : '';
    const pct = c.includes('%');
    const decM = /\.([0#]+)/.exec(c);
    let decimals = decM ? decM[1].replace(/#/g, '').length : 0;
    const maxDec = decM ? decM[1].length : 0;
    const grouping = c.includes(',');
    const value = pct ? num * 100 : num;
    if (!c) {
      const abs = Math.abs(value);
      decimals = 0;
      const maxGeneral = abs >= 1000 ? 0 : abs >= 1 ? 2 : 4;
      const key = `g${maxGeneral}`;
      if (!nfCache.has(key)) nfCache.set(key, new Intl.NumberFormat(undefined, { maximumFractionDigits: maxGeneral, useGrouping: false }));
      return nfCache.get(key).format(value);
    }
    const key = `${decimals}|${maxDec}|${grouping}`;
    if (!nfCache.has(key)) {
      nfCache.set(key, new Intl.NumberFormat(undefined, { minimumFractionDigits: decimals, maximumFractionDigits: Math.max(decimals, maxDec), useGrouping: grouping }));
    }
    const prefix = /^[^0#.,%]*/.exec(c.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1'))?.[0] || '';
    const suffix = /[^0#.,%]*$/.exec(c.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/%/g, ''))?.[0] || '';
    const clean = (s) => s.replace(/[\[\]_*]|@/g, '').replace(/\$-[0-9A-F]+/gi, '');
    return `${clean(prefix)}${nfCache.get(key).format(value)}${pct ? '%' : ''}${clean(suffix)}`;
  }

  // ---------- Axis scaling ----------

  function niceScale(min, max, opts) {
    let lo = opts.min !== undefined ? opts.min : Math.min(0, min);
    let hi = opts.max !== undefined ? opts.max : max;
    if (!Number.isFinite(lo) || !Number.isFinite(hi)) {
      lo = 0;
      hi = 1;
    }
    if (hi === lo) hi = lo + (lo === 0 ? 1 : Math.abs(lo) * 0.1);
    const range = hi - lo;
    let step = opts.majorUnit;
    if (!step || step <= 0) {
      const rough = range / 5;
      const mag = Math.pow(10, Math.floor(Math.log10(rough)));
      const norm = rough / mag;
      step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
    }
    if (opts.min === undefined) lo = Math.floor(lo / step + 1e-9) * step;
    if (opts.max === undefined) hi = Math.ceil(hi / step - 1e-9) * step;
    if (hi <= lo) hi = lo + step;
    const ticks = [];
    for (let v = lo, guard = 0; v <= hi + step * 1e-6 && guard < 200; v += step, guard++) {
      ticks.push(Math.abs(v) < step * 1e-9 ? 0 : v);
    }
    return { min: lo, max: hi, ticks };
  }

  // ---------- Model ----------

  function parseSeries(ser, ctx, type, serialIndex) {
    const idx = Number(valAttr(ser, 'idx', serialIndex));
    const spPr = ser.child('spPr');
    const isScatter = SCATTER_TYPES.has(type);
    const catRef = readRefNode(ser.child(isScatter ? 'xVal' : 'cat'));
    const valRef = readRefNode(ser.child(isScatter ? 'yVal' : 'val'));
    const cats = readCache(catRef);
    const vals = readCache(valRef);
    const dPts = new Map();
    for (const dPt of ser.childrenOf('dPt')) {
      const pIdx = Number(valAttr(dPt, 'idx', -1));
      const c = spPrFill(dPt.child('spPr'), ctx);
      if (pIdx >= 0 && c) dPts.set(pIdx, c);
    }
    const marker = ser.child('marker');
    return {
      idx,
      order: Number(valAttr(ser, 'order', idx)),
      name: seriesName(ser) ?? `Série ${idx + 1}`,
      cats: cats.values,
      vals: vals.values.map((v) => (v === null || v === '' ? null : Number(v))),
      formatCode: vals.formatCode,
      fill: spPrFill(spPr, ctx),
      line: spPrLine(spPr, ctx),
      markerSymbol: valAttr(marker, 'symbol', null),
      markerSize: Number(valAttr(marker, 'size', 5)),
      markerFill: spPrFill(marker?.child('spPr'), ctx),
      smooth: boolVal(ser, 'smooth', false),
      dLbls: ser.child('dLbls'),
      dPts,
    };
  }

  function labelOptions(dLbls, groupDLbls) {
    const pick = (name) => {
      for (const src of [dLbls, groupDLbls]) {
        if (!src) continue;
        if (boolVal(src, 'delete', false)) return false;
        const n = src.child(name);
        if (n) return boolVal(src, name, false);
      }
      return false;
    };
    const src = dLbls || groupDLbls;
    return {
      showVal: pick('showVal'),
      showPercent: pick('showPercent'),
      showCatName: pick('showCatName'),
      showSerName: pick('showSerName'),
      formatCode: src?.child('numFmt')?.attr('formatCode') || null,
      pos: valAttr(src, 'dLblPos', null),
      txPr: src?.child('txPr') || null,
    };
  }

  // ---------- Main ----------

  function renderChart(chartSpace, x, y, w, hgt, ctx, defs, idPrefix) {
    const chart = chartSpace.child('chart');
    const plotArea = chart?.child('plotArea');
    if (!plotArea || w <= 2 || hgt <= 2) return '';

    const baseText = textProps(chartSpace.child('txPr'), ctx, {
      size: 10,
      family: ctx.minorFont || 'Calibri',
      color: { hex: '#595959', alpha: 1 },
      bold: false,
    });

    const groups = plotArea.children
      .filter((c) => ALL_TYPES.has(c.local))
      .map((g) => ({
        node: g,
        type: g.local,
        axIds: g.childrenOf('axId').map((a) => a.attr('val')),
        series: g.childrenOf('ser').map((s, i) => parseSeries(s, ctx, g.local, i)).sort((a, b) => a.order - b.order),
        dLbls: g.child('dLbls'),
      }))
      .filter((g) => g.series.length);
    if (!groups.length) return '';

    let out = '';
    const clipId = `${idPrefix}_clip`;
    defs.push(`<clipPath id="${clipId}"><rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(hgt)}"/></clipPath>`);

    // Chart area background & border
    const csSpPr = chartSpace.child('spPr');
    const bgFill = spPrFill(csSpPr, ctx);
    const bgLine = spPrLine(csSpPr, ctx);
    if (bgFill || bgLine?.color) {
      out += `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(hgt)}" fill="${bgFill ? colorToCss(bgFill) : 'none'}"${bgLine?.color ? ` stroke="${colorToCss(bgLine.color)}" stroke-width="${fmt(bgLine.width || 0.75)}"` : ''}/>`;
    }

    const pad = Math.max(4, Math.min(w, hgt) * 0.03);
    let area = { x: x + pad, y: y + pad, w: w - pad * 2, h: hgt - pad * 2 };

    // Title
    const titleNode = chart.child('title');
    if (titleNode && !boolVal(chart, 'autoTitleDeleted', false)) {
      const rich = titleNode.child('tx')?.child('rich');
      let text = rich
        ? rich.childrenOf('p').map((p) => p.findAll('t').map((t) => t.text).join('')).join(' ')
        : readCache(readRefNode(titleNode.child('tx'))).values.find((v) => v !== null) || '';
      if (!text && groups.length === 1 && groups[0].series.length === 1) text = groups[0].series[0].name;
      if (text) {
        const tp = textProps(rich || titleNode.child('txPr'), ctx, { ...baseText, size: Math.round(baseText.size * 1.4), bold: false });
        out += svgText(x + w / 2, area.y + tp.size * 0.7, text, tp);
        area = { ...area, y: area.y + tp.size * 1.6, h: area.h - tp.size * 1.6 };
      }
    }

    // Legend
    const legendNode = chart.child('legend');
    const pieOnly = groups.every((g) => PIE_TYPES.has(g.type));
    const legendEntries = [];
    if (legendNode) {
      if (pieOnly || (groups.length === 1 && boolVal(groups[0].node, 'varyColors', false) && groups[0].series.length === 1 && !BAR_TYPES.has(groups[0].type))) {
        const s = groups[0].series[0];
        s.cats.forEach((cat, i) => legendEntries.push({ label: cat ?? String(i + 1), color: s.dPts.get(i) || paletteColor(i, ctx), kind: 'box' }));
      } else {
        for (const g of groups) {
          g.series.forEach((s, i) => {
            const isLine = LINE_TYPES.has(g.type) || SCATTER_TYPES.has(g.type);
            const color = isLine ? s.line?.color || s.fill || paletteColor(s.idx, ctx) : s.fill || paletteColor(s.idx, ctx);
            legendEntries.push({ label: s.name, color, kind: isLine ? 'line' : 'box' });
          });
        }
      }
      for (const le of legendNode.childrenOf('legendEntry')) {
        if (boolVal(le, 'delete', false)) {
          const i = Number(valAttr(le, 'idx', -1));
          if (legendEntries[i]) legendEntries[i].deleted = true;
        }
      }
    }
    const shownLegend = legendEntries.filter((e) => !e.deleted);
    if (shownLegend.length) {
      const pos = valAttr(legendNode, 'legendPos', 'r');
      const tp = textProps(legendNode.child('txPr'), ctx, baseText);
      const key = tp.size * 0.9;
      const itemH = tp.size * 1.5;
      let legendSvg = '';
      if (pos === 'r' || pos === 'l' || pos === 'tr') {
        const maxLabel = Math.max(...shownLegend.map((e) => approxWidth(e.label, tp.size)));
        const lw = Math.min(area.w * 0.4, key + 6 + maxLabel + 4);
        const totalH = shownLegend.length * itemH;
        const lx = pos === 'l' ? area.x : area.x + area.w - lw;
        let ly = pos === 'tr' ? area.y : area.y + Math.max(0, (area.h - totalH) / 2);
        for (const e of shownLegend) {
          legendSvg += legendKey(lx, ly + itemH / 2, key, e) + svgText(lx + key + 5, ly + itemH / 2, e.label, tp, { anchor: 'start' });
          ly += itemH;
        }
        area = pos === 'l' ? { ...area, x: area.x + lw + 6, w: area.w - lw - 6 } : { ...area, w: area.w - lw - 6 };
      } else {
        const widths = shownLegend.map((e) => key + 5 + approxWidth(e.label, tp.size) + 12);
        const total = widths.reduce((a, b) => a + b, 0);
        let lx = area.x + Math.max(0, (area.w - total) / 2);
        const ly = pos === 't' ? area.y + itemH / 2 : area.y + area.h - itemH / 2;
        shownLegend.forEach((e, i) => {
          legendSvg += legendKey(lx, ly, key, e) + svgText(lx + key + 5, ly, e.label, tp, { anchor: 'start' });
          lx += widths[i];
        });
        area = pos === 't' ? { ...area, y: area.y + itemH + 4, h: area.h - itemH - 4 } : { ...area, h: area.h - itemH - 4 };
      }
      out += legendSvg;
    }

    // Plot area background
    const paSpPr = plotArea.child('spPr');
    const paFill = spPrFill(paSpPr, ctx);
    if (paFill) out += `<rect x="${fmt(area.x)}" y="${fmt(area.y)}" width="${fmt(area.w)}" height="${fmt(area.h)}" fill="${colorToCss(paFill)}"/>`;

    if (pieOnly) {
      out += renderPie(groups[0], area, ctx, baseText);
    } else {
      out += renderCartesian(groups, plotArea, area, ctx, baseText);
    }
    return `<g clip-path="url(#${clipId})">${out}</g>`;
  }

  function legendKey(lx, cy, key, e) {
    if (e.kind === 'line') {
      return `<line x1="${fmt(lx)}" y1="${fmt(cy)}" x2="${fmt(lx + key)}" y2="${fmt(cy)}" stroke="${colorToCss(e.color)}" stroke-width="2"/>`;
    }
    return `<rect x="${fmt(lx)}" y="${fmt(cy - key / 2)}" width="${fmt(key)}" height="${fmt(key)}" fill="${colorToCss(e.color)}"/>`;
  }

  // ---------- Pie / doughnut ----------

  function renderPie(group, area, ctx, baseText) {
    const s = group.series[0];
    const vals = s.vals.map((v) => (v && v > 0 ? v : 0));
    const total = vals.reduce((a, b) => a + b, 0);
    if (total <= 0) return '';
    const cx = area.x + area.w / 2;
    const cy = area.y + area.h / 2;
    const r = Math.max(4, Math.min(area.w, area.h) / 2 - 4);
    const isDoughnut = group.type === 'doughnutChart';
    const hole = isDoughnut ? r * (Number(valAttr(group.node, 'holeSize', 50)) / 100) : 0;
    const vary = boolVal(group.node, 'varyColors', true);
    let ang = ((Number(valAttr(group.node, 'firstSliceAng', 0)) - 90) * Math.PI) / 180;
    const lbl = labelOptions(s.dLbls, group.dLbls);
    const tp = textProps(lbl.txPr, ctx, baseText);
    let out = '';
    let labels = '';
    vals.forEach((v, i) => {
      if (v <= 0) return;
      const sweep = (v / total) * Math.PI * 2;
      const a2 = ang + sweep;
      const color = s.dPts.get(i) || (vary ? paletteColor(i, ctx) : s.fill || paletteColor(0, ctx));
      const large = sweep > Math.PI ? 1 : 0;
      const p = (rad, a) => `${fmt(cx + rad * Math.cos(a))} ${fmt(cy + rad * Math.sin(a))}`;
      let d;
      if (sweep >= Math.PI * 2 - 1e-6) {
        d = `M ${p(r, ang)} A ${fmt(r)} ${fmt(r)} 0 1 1 ${p(r, ang + Math.PI)} A ${fmt(r)} ${fmt(r)} 0 1 1 ${p(r, ang)} Z`;
        if (hole) d += ` M ${p(hole, ang)} A ${fmt(hole)} ${fmt(hole)} 0 1 0 ${p(hole, ang + Math.PI)} A ${fmt(hole)} ${fmt(hole)} 0 1 0 ${p(hole, ang)} Z`;
      } else if (hole) {
        d = `M ${p(r, ang)} A ${fmt(r)} ${fmt(r)} 0 ${large} 1 ${p(r, a2)} L ${p(hole, a2)} A ${fmt(hole)} ${fmt(hole)} 0 ${large} 0 ${p(hole, ang)} Z`;
      } else {
        d = `M ${fmt(cx)} ${fmt(cy)} L ${p(r, ang)} A ${fmt(r)} ${fmt(r)} 0 ${large} 1 ${p(r, a2)} Z`;
      }
      out += `<path d="${d}" fill="${colorToCss(color)}" fill-rule="evenodd" stroke="#FFFFFF" stroke-width="${fmt(Math.max(0.5, r * 0.01))}"/>`;

      const parts = [];
      if (lbl.showCatName && s.cats[i] !== null) parts.push(s.cats[i]);
      if (lbl.showVal) parts.push(formatNumber(v, lbl.formatCode || s.formatCode));
      if (lbl.showPercent) parts.push(formatNumber(v / total, '0%'));
      if (parts.length) {
        const mid = ang + sweep / 2;
        const outside = lbl.pos === 'outEnd';
        const lr = outside ? r + tp.size * 1.1 : hole ? (r + hole) / 2 : r * 0.64;
        const lx = cx + lr * Math.cos(mid);
        const ly = cy + lr * Math.sin(mid);
        const anchor = outside ? (Math.cos(mid) >= 0 ? 'start' : 'end') : 'middle';
        labels += svgText(lx, ly, parts.join('; '), tp, { anchor });
      }
      ang = a2;
    });
    return out + labels;
  }

  // ---------- Cartesian (bar / line / area / scatter) ----------

  function renderCartesian(groups, plotArea, area, ctx, baseText) {
    const axes = new Map();
    for (const ax of plotArea.children) {
      if (!['catAx', 'valAx', 'dateAx', 'serAx'].includes(ax.local)) continue;
      const id = valAttr(ax, 'axId', null);
      const scaling = ax.child('scaling');
      axes.set(id, {
        node: ax,
        kind: ax.local,
        id,
        deleted: boolVal(ax, 'delete', false),
        pos: valAttr(ax, 'axPos', null),
        reversed: valAttr(scaling, 'orientation', 'minMax') === 'maxMin',
        min: scaling?.child('min') ? Number(valAttr(scaling, 'min')) : undefined,
        max: scaling?.child('max') ? Number(valAttr(scaling, 'max')) : undefined,
        majorUnit: ax.child('majorUnit') ? Number(valAttr(ax, 'majorUnit')) : undefined,
        gridlines: !!ax.child('majorGridlines'),
        gridLine: spPrLine(ax.child('majorGridlines')?.child('spPr'), ctx),
        axisLine: spPrLine(ax.child('spPr'), ctx),
        formatCode: ax.child('numFmt')?.attr('formatCode') || null,
        sourceLinked: ax.child('numFmt')?.attr('sourceLinked') === '1',
        tickLblPos: valAttr(ax, 'tickLblPos', 'nextTo'),
        crossBetween: valAttr(ax, 'crossBetween', null),
        text: textProps(ax.child('txPr'), ctx, baseText),
        values: [],
      });
    }

    const horizontal = groups.some((g) => BAR_TYPES.has(g.type) && valAttr(g.node, 'barDir', 'col') === 'bar');
    const isScatter = groups.every((g) => SCATTER_TYPES.has(g.type));

    // Determine which value axis each group uses (and the shared category axis)
    let catAxis = null;
    const valAxesUsed = [];
    for (const g of groups) {
      const gAxes = g.axIds.map((id) => axes.get(id)).filter(Boolean);
      const vAxes = gAxes.filter((a) => a.kind === 'valAx');
      g.valAxis = isScatter ? vAxes.find((a) => a.pos === 'l' || a.pos === 'r') || vAxes[1] || vAxes[0] : vAxes[0];
      g.catAxis = isScatter ? vAxes.find((a) => a !== g.valAxis) : gAxes.find((a) => a.kind !== 'valAx');
      if (!catAxis && g.catAxis) catAxis = g.catAxis;
      if (g.valAxis && !valAxesUsed.includes(g.valAxis)) valAxesUsed.push(g.valAxis);
    }
    if (!valAxesUsed.length) {
      const fake = { id: '_v', kind: 'valAx', deleted: false, gridlines: true, text: baseText, values: [], tickLblPos: 'nextTo' };
      valAxesUsed.push(fake);
      groups.forEach((g) => (g.valAxis = fake));
    }
    const primaryVal = valAxesUsed[0];
    const secondaryVal = valAxesUsed[1] || null;

    // Categories
    const nCats = Math.max(1, ...groups.flatMap((g) => g.series.map((s) => Math.max(s.cats.length, s.vals.length))));
    const catLabels = [];
    for (let i = 0; i < nCats; i++) {
      let label = null;
      for (const g of groups) for (const s of g.series) if (label === null && s.cats[i] !== null && s.cats[i] !== undefined) label = s.cats[i];
      catLabels.push(label !== null ? label : String(i + 1));
    }
    const catFormat = catAxis?.formatCode && !catAxis.sourceLinked ? catAxis.formatCode : null;

    // Value ranges (account for stacking)
    for (const g of groups) {
      const grouping = valAttr(g.node, 'grouping', 'clustered');
      g.grouping = grouping;
      g.stacked = grouping === 'stacked' || grouping === 'percentStacked';
      g.percent = grouping === 'percentStacked';
      if (g.stacked && !SCATTER_TYPES.has(g.type)) {
        for (let i = 0; i < nCats; i++) {
          let pos = 0;
          let neg = 0;
          for (const s of g.series) {
            const v = s.vals[i] || 0;
            if (v >= 0) pos += v;
            else neg += v;
          }
          if (g.percent) {
            g.valAxis.values.push(pos > 0 ? 1 : 0, neg < 0 ? -1 : 0);
          } else {
            g.valAxis.values.push(pos, neg);
          }
        }
      } else {
        for (const s of g.series) for (const v of s.vals) if (v !== null && Number.isFinite(v)) g.valAxis.values.push(v);
      }
      if (SCATTER_TYPES.has(g.type) && g.catAxis) {
        for (const s of g.series) for (const c of s.cats) if (c !== null && Number.isFinite(Number(c))) g.catAxis.values.push(Number(c));
      }
    }
    const scaleFor = (ax) => {
      const vals = ax.values.length ? ax.values : [0, 1];
      return niceScale(Math.min(...vals), Math.max(...vals), ax);
    };
    for (const ax of valAxesUsed) ax.scale = scaleFor(ax);
    if (isScatter && catAxis) catAxis.scale = scaleFor(catAxis);

    // Reserve room for tick labels
    const percentFmt = (ax) => groups.some((g) => g.valAxis === ax && g.percent);
    const valLabel = (ax, v) => formatNumber(v, percentFmt(ax) ? '0%' : ax.formatCode || groups.find((g) => g.valAxis === ax)?.series[0]?.formatCode);
    const showLabels = (ax) => ax && !ax.deleted && ax.tickLblPos !== 'none';
    const plot = { ...area };
    let catWrap = null;
    const lblW = (ax) => Math.max(...ax.scale.ticks.map((t) => approxWidth(valLabel(ax, t), ax.text.size))) + 6;
    const catTextSize = catAxis?.text?.size || baseText.size;
    if (!horizontal) {
      if (showLabels(primaryVal)) plot.x += lblW(primaryVal), (plot.w -= lblW(primaryVal));
      if (secondaryVal && showLabels(secondaryVal)) plot.w -= lblW(secondaryVal);
      if (showLabels(catAxis) || (!catAxis && !isScatter)) {
        // Long category names wrap onto up to 3 lines (like PowerPoint) when every word fits the band
        const bandW = (plot.w / nCats) * 0.96;
        const wrapped = catLabels.map((c) => wrapWords(catFormat ? formatNumber(c, catFormat) : c, bandW, catTextSize));
        catWrap = wrapped.every((lines) => lines.length <= 3 && lines.every((ln) => approxWidth(ln, catTextSize) <= bandW)) ? wrapped : null;
        const lines = catWrap ? Math.max(1, ...catWrap.map((l) => l.length)) : 1;
        plot.h -= catTextSize * (0.6 + 1.2 * lines);
      }
    } else {
      const catW = Math.min(area.w * 0.35, Math.max(...catLabels.map((c) => approxWidth(c, catTextSize))) + 8);
      if (showLabels(catAxis)) plot.x += catW, (plot.w -= catW);
      if (showLabels(primaryVal)) plot.h -= primaryVal.text.size * 1.8;
    }
    if (plot.w < 4 || plot.h < 4) return '';

    // Mapping helpers
    const valToPx = (ax, v) => {
      const { min, max } = ax.scale;
      const t = (v - min) / (max - min || 1);
      const tt = ax.reversed ? 1 - t : t;
      return horizontal ? plot.x + tt * plot.w : plot.y + plot.h - tt * plot.h;
    };
    const band = (horizontal ? plot.h : plot.w) / nCats;
    const catReversed = catAxis?.reversed || false;
    const catCenter = (i) => {
      const k = catReversed ? nCats - 1 - i : i;
      return horizontal ? plot.y + plot.h - (k + 0.5) * band : plot.x + (k + 0.5) * band;
    };
    const xNumToPx = (v) => {
      const sc = catAxis.scale;
      const t = (v - sc.min) / (sc.max - sc.min || 1);
      return plot.x + (catAxis.reversed ? 1 - t : t) * plot.w;
    };

    let grid = '';
    let axesSvg = '';
    // Gridlines + value labels
    valAxesUsed.forEach((ax, axIdx) => {
      const gridColor = ax.gridLine?.color ? colorToCss(ax.gridLine.color) : '#D9D9D9';
      const gridW = ax.gridLine?.width || 0.75;
      for (const t of ax.scale.ticks) {
        const p = valToPx(ax, t);
        if (ax.gridlines && axIdx === 0) {
          grid += horizontal
            ? `<line x1="${fmt(p)}" y1="${fmt(plot.y)}" x2="${fmt(p)}" y2="${fmt(plot.y + plot.h)}" stroke="${gridColor}" stroke-width="${fmt(gridW)}"/>`
            : `<line x1="${fmt(plot.x)}" y1="${fmt(p)}" x2="${fmt(plot.x + plot.w)}" y2="${fmt(p)}" stroke="${gridColor}" stroke-width="${fmt(gridW)}"/>`;
        }
        if (showLabels(ax)) {
          const label = valLabel(ax, t);
          if (horizontal) axesSvg += svgText(p, plot.y + plot.h + ax.text.size * 0.9, label, ax.text);
          else if (axIdx === 0) axesSvg += svgText(plot.x - 4, p, label, ax.text, { anchor: 'end' });
          else axesSvg += svgText(plot.x + plot.w + 4, p, label, ax.text, { anchor: 'start' });
        }
      }
    });

    // Category axis line + labels
    if (catAxis || !isScatter) {
      const ax = catAxis || { text: baseText, deleted: false, tickLblPos: 'nextTo' };
      const lineColor = ax.axisLine === null ? null : ax.axisLine?.color ? colorToCss(ax.axisLine.color) : '#BFBFBF';
      if (isScatter && catAxis) {
        for (const t of catAxis.scale.ticks) {
          const px = xNumToPx(t);
          if (catAxis.gridlines) grid += `<line x1="${fmt(px)}" y1="${fmt(plot.y)}" x2="${fmt(px)}" y2="${fmt(plot.y + plot.h)}" stroke="#D9D9D9" stroke-width="0.75"/>`;
          if (showLabels(catAxis)) axesSvg += svgText(px, plot.y + plot.h + catAxis.text.size * 0.9, formatNumber(t, catAxis.formatCode), catAxis.text);
        }
      } else if (showLabels(ax) && catWrap && !horizontal) {
        catWrap.forEach((lines, i) => {
          lines.forEach((ln, k) => {
            axesSvg += svgText(catCenter(i), plot.y + plot.h + ax.text.size * (0.9 + 1.2 * k), ln, ax.text);
          });
        });
      } else if (showLabels(ax)) {
        const maxLabelW = Math.max(...catLabels.map((c) => approxWidth(c, ax.text.size)));
        const stride = horizontal ? Math.max(1, Math.ceil((ax.text.size * 1.2) / band)) : Math.max(1, Math.ceil((maxLabelW + 4) / band));
        catLabels.forEach((c, i) => {
          if (i % stride !== 0) return;
          const label = catFormat ? formatNumber(c, catFormat) : c;
          axesSvg += horizontal
            ? svgText(plot.x - 4, catCenter(i), label, ax.text, { anchor: 'end' })
            : svgText(catCenter(i), plot.y + plot.h + ax.text.size * 0.9, label, ax.text);
        });
      }
      if (lineColor) {
        const zero = valToPx(primaryVal, Math.max(primaryVal.scale.min, Math.min(primaryVal.scale.max, 0)));
        axesSvg += horizontal
          ? `<line x1="${fmt(zero)}" y1="${fmt(plot.y)}" x2="${fmt(zero)}" y2="${fmt(plot.y + plot.h)}" stroke="${lineColor}" stroke-width="0.75"/>`
          : `<line x1="${fmt(plot.x)}" y1="${fmt(zero)}" x2="${fmt(plot.x + plot.w)}" y2="${fmt(zero)}" stroke="${lineColor}" stroke-width="0.75"/>`;
      }
    }

    // Series
    let seriesSvg = '';
    let labelsSvg = '';
    for (const g of groups) {
      const ax = g.valAxis;
      const lbl = (s) => labelOptions(s.dLbls, g.dLbls);
      const baseVal = Math.max(ax.scale.min, Math.min(ax.scale.max, 0));
      const totals = [];
      if (g.percent) {
        for (let i = 0; i < nCats; i++) totals.push(g.series.reduce((a, s) => a + Math.abs(s.vals[i] || 0), 0) || 1);
      }
      const norm = (v, i) => (g.percent ? v / totals[i] : v);

      if (BAR_TYPES.has(g.type)) {
        const gap = Number(valAttr(g.node, 'gapWidth', 150)) / 100;
        const overlap = g.stacked ? 1 : Number(valAttr(g.node, 'overlap', 0)) / 100;
        const nSer = g.stacked ? 1 : g.series.length;
        const groupW = band / (1 + gap);
        const barW = nSer > 1 ? groupW / (nSer - (nSer - 1) * overlap) : groupW;
        const step = barW * (1 - overlap);
        const vary = boolVal(g.node, 'varyColors', false) && g.series.length === 1;
        const posAcc = new Array(nCats).fill(0);
        const negAcc = new Array(nCats).fill(0);
        g.series.forEach((s, si) => {
          const l = lbl(s);
          const tp = textProps(l.txPr, ctx, baseText);
          for (let i = 0; i < nCats; i++) {
            const raw = s.vals[i];
            if (raw === null || raw === undefined || !Number.isFinite(raw)) continue;
            const v = norm(raw, i);
            let v0 = baseVal;
            let v1 = v;
            if (g.stacked) {
              if (v >= 0) {
                v0 = posAcc[i];
                v1 = posAcc[i] += v;
              } else {
                v0 = negAcc[i];
                v1 = negAcc[i] += v;
              }
            }
            const offset = g.stacked ? -barW / 2 : -groupW / 2 + si * step;
            const c = catCenter(i);
            const p0 = valToPx(ax, v0);
            const p1 = valToPx(ax, v1);
            const color = s.dPts.get(i) || (vary ? paletteColor(i, ctx) : s.fill || paletteColor(s.idx, ctx));
            const stroke = s.line?.color ? ` stroke="${colorToCss(s.line.color)}" stroke-width="${fmt(s.line.width || 0.75)}"` : '';
            let rx;
            let ry;
            let rw;
            let rh;
            if (horizontal) {
              // In horizontal bars the first series sits at the bottom of each band
              rx = Math.min(p0, p1);
              rw = Math.abs(p1 - p0);
              ry = c + (g.stacked ? -barW / 2 : groupW / 2 - si * step - barW);
              rh = barW;
            } else {
              rx = c + offset;
              rw = barW;
              ry = Math.min(p0, p1);
              rh = Math.abs(p1 - p0);
            }
            seriesSvg += `<rect x="${fmt(rx)}" y="${fmt(ry)}" width="${fmt(Math.max(0, rw))}" height="${fmt(Math.max(0, rh))}" fill="${color ? colorToCss(color) : 'none'}"${stroke}/>`;
            if (l.showVal || l.showCatName || l.showSerName) {
              const parts = [];
              if (l.showSerName) parts.push(s.name);
              if (l.showCatName) parts.push(catLabels[i]);
              if (l.showVal) parts.push(formatNumber(raw, l.formatCode || s.formatCode));
              const text = parts.join('; ');
              const inside = g.stacked || l.pos === 'ctr' || l.pos === 'inEnd' || l.pos === 'inBase';
              if (horizontal) {
                const lx = inside ? rx + rw / 2 : (v >= 0 ? rx + rw + 3 : rx - 3);
                labelsSvg += svgText(lx, ry + rh / 2, text, tp, { anchor: inside ? 'middle' : v >= 0 ? 'start' : 'end' });
              } else {
                const ly = inside ? ry + rh / 2 : v >= 0 ? ry - tp.size * 0.7 : ry + rh + tp.size * 0.7;
                labelsSvg += svgText(rx + rw / 2, ly, text, tp);
              }
            }
          }
        });
      } else if (LINE_TYPES.has(g.type) || AREA_TYPES.has(g.type) || g.type === 'radarChart') {
        const isArea = AREA_TYPES.has(g.type);
        const groupMarkers = !isArea && boolVal(g.node, 'marker', false);
        const acc = new Array(nCats).fill(0);
        const areaLayers = [];
        g.series.forEach((s) => {
          const color = s.line?.color || s.fill || paletteColor(s.idx, ctx);
          const pts = [];
          const basePts = [];
          for (let i = 0; i < nCats; i++) {
            const raw = s.vals[i];
            if (raw === null || raw === undefined || !Number.isFinite(raw)) {
              pts.push(null);
              basePts.push(null);
              continue;
            }
            const v = norm(raw, i);
            const b = g.stacked ? acc[i] : baseVal;
            const top = g.stacked ? (acc[i] += v) : v;
            const c = isArea && catAxis?.crossBetween === 'midCat' ? (horizontal ? plot.y + plot.h - (i / Math.max(1, nCats - 1)) * plot.h : plot.x + (i / Math.max(1, nCats - 1)) * plot.w) : catCenter(i);
            pts.push(horizontal ? [valToPx(ax, top), c, raw] : [c, valToPx(ax, top), raw]);
            basePts.push(horizontal ? [valToPx(ax, b), c] : [c, valToPx(ax, b)]);
          }
          if (isArea) {
            const fill = s.fill || paletteColor(s.idx, ctx);
            const valid = pts.map((p, i) => (p ? i : -1)).filter((i) => i >= 0);
            if (valid.length) {
              const top = valid.map((i) => `${fmt(pts[i][0])} ${fmt(pts[i][1])}`);
              const bottom = valid.slice().reverse().map((i) => `${fmt(basePts[i][0])} ${fmt(basePts[i][1])}`);
              areaLayers.push(`<path d="M ${top.join(' L ')} L ${bottom.join(' L ')} Z" fill="${colorToCss(fill)}"${s.line?.color ? ` stroke="${colorToCss(s.line.color)}" stroke-width="${fmt(s.line.width || 0.75)}"` : ''}/>`);
            }
          } else {
            if (s.line !== null) {
              const width = s.line?.width || 2.25;
              seriesSvg += polylineSvg(pts, s.smooth, colorToCss(color), width, s.line?.dash);
            }
            // Explicit symbol wins; with no symbol, PowerPoint draws automatic markers when the group enables them
            const sym = s.markerSymbol || (groupMarkers ? 'circle' : 'none');
            if (sym !== 'none') {
              const r = Math.max(1.5, s.markerSize / 2);
              for (const p of pts) if (p) seriesSvg += markerSvg(sym, p[0], p[1], r, colorToCss(s.markerFill || color));
            }
          }
          const l = lbl(s);
          if (l.showVal || l.showCatName || l.showSerName) {
            const tp = textProps(l.txPr, ctx, baseText);
            pts.forEach((p, i) => {
              if (!p) return;
              const parts = [];
              if (l.showSerName) parts.push(s.name);
              if (l.showCatName) parts.push(catLabels[i]);
              if (l.showVal) parts.push(formatNumber(p[2], l.formatCode || s.formatCode));
              labelsSvg += svgText(p[0], p[1] - tp.size * 0.9, parts.join('; '), tp);
            });
          }
        });
        // Stacked areas must be painted top-down so lower layers stay visible
        seriesSvg += (g.stacked ? areaLayers.reverse() : areaLayers).join('');
      } else if (SCATTER_TYPES.has(g.type) && catAxis?.scale) {
        const style = valAttr(g.node, 'scatterStyle', 'lineMarker');
        g.series.forEach((s) => {
          const color = s.line?.color || s.fill || paletteColor(s.idx, ctx);
          const pts = s.vals.map((v, i) => {
            const xv = Number(s.cats[i] ?? i + 1);
            if (v === null || !Number.isFinite(v) || !Number.isFinite(xv)) return null;
            return [xNumToPx(xv), valToPx(ax, v), v];
          });
          const drawLine = s.line !== null && style !== 'marker' && (s.line?.color || style.startsWith('line') || style.startsWith('smooth'));
          if (drawLine) seriesSvg += polylineSvg(pts, s.smooth || style.startsWith('smooth'), colorToCss(color), s.line?.width || 2.25, s.line?.dash);
          const sym = s.markerSymbol ?? 'circle';
          if (sym !== 'none' && style !== 'line' && style !== 'smooth') {
            const r = Math.max(1.5, s.markerSize / 2);
            for (const p of pts) if (p) seriesSvg += markerSvg(sym, p[0], p[1], r, colorToCss(s.markerFill || color));
          }
        });
      }
    }

    return `${grid}${seriesSvg}${axesSvg}${labelsSvg}`;
  }

  function polylineSvg(pts, smooth, color, width, dash) {
    let d = '';
    let run = [];
    const flush = () => {
      if (run.length >= 2) {
        if (smooth && run.length > 2) {
          d += `M ${fmt(run[0][0])} ${fmt(run[0][1])}`;
          for (let i = 0; i < run.length - 1; i++) {
            const p0 = run[i - 1] || run[i];
            const p1 = run[i];
            const p2 = run[i + 1];
            const p3 = run[i + 2] || p2;
            const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6];
            const c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6];
            d += ` C ${fmt(c1[0])} ${fmt(c1[1])} ${fmt(c2[0])} ${fmt(c2[1])} ${fmt(p2[0])} ${fmt(p2[1])}`;
          }
        } else {
          d += `M ${run.map((p) => `${fmt(p[0])} ${fmt(p[1])}`).join(' L ')}`;
        }
      }
      run = [];
    };
    for (const p of pts) {
      if (p) run.push(p);
      else flush();
    }
    flush();
    if (!d) return '';
    const dashAttr = dash && dash !== 'solid' ? ` stroke-dasharray="${fmt(width * 3)},${fmt(width * 2)}"` : '';
    return `<path d="${d}" fill="none" stroke="${color}" stroke-width="${fmt(width)}" stroke-linejoin="round" stroke-linecap="round"${dashAttr}/>`;
  }

  function markerSvg(sym, x, y, r, color) {
    switch (sym) {
      case 'square':
        return `<rect x="${fmt(x - r)}" y="${fmt(y - r)}" width="${fmt(r * 2)}" height="${fmt(r * 2)}" fill="${color}"/>`;
      case 'diamond':
        return `<path d="M ${fmt(x)} ${fmt(y - r)} L ${fmt(x + r)} ${fmt(y)} L ${fmt(x)} ${fmt(y + r)} L ${fmt(x - r)} ${fmt(y)} Z" fill="${color}"/>`;
      case 'triangle':
        return `<path d="M ${fmt(x)} ${fmt(y - r)} L ${fmt(x + r)} ${fmt(y + r)} L ${fmt(x - r)} ${fmt(y + r)} Z" fill="${color}"/>`;
      default:
        return `<circle cx="${fmt(x)}" cy="${fmt(y)}" r="${fmt(r)}" fill="${color}"/>`;
    }
  }

  return renderChart;
}

module.exports = { createChartRenderer };
