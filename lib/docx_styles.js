'use strict';

// Word styles, list numbering and property resolution (WordprocessingML).
// Properties are kept as flat partial objects so a cascade is a series of shallow merges:
// docDefaults -> (table style) -> paragraph style chain -> numbering level -> direct formatting.

const THEME_COLOR_KEYS = {
  dark1: 'dk1',
  light1: 'lt1',
  dark2: 'dk2',
  light2: 'lt2',
  text1: 'dk1',
  background1: 'lt1',
  text2: 'dk2',
  background2: 'lt2',
  hyperlink: 'hlink',
  followedHyperlink: 'folHlink',
};

/** Universal measure -> points. Bare numbers are in `div` units per point (20 = twips, 2 = half-points, 12700 = EMU). */
function measure(v, div = 20) {
  if (v === undefined || v === null || v === '') return undefined;
  const m = /^\s*(-?[\d.]+)\s*(mm|cm|in|pt|pc|pi)?\s*$/.exec(String(v));
  if (!m) return undefined;
  const n = parseFloat(m[1]);
  if (!Number.isFinite(n)) return undefined;
  switch (m[2]) {
    case 'mm':
      return (n * 72) / 25.4;
    case 'cm':
      return (n * 72) / 2.54;
    case 'in':
      return n * 72;
    case 'pt':
      return n;
    case 'pc':
    case 'pi':
      return n * 12;
    default:
      return n / div;
  }
}
const twPt = (v) => measure(v, 20);
const hpPt = (v) => measure(v, 2);
const emuPt = (v) => measure(v, 12700);

function onOff(node, attr = 'val') {
  if (!node) return undefined;
  const v = node.attr(attr);
  if (v === undefined) return true;
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
}

function clamp255(n) {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function hexOf(r, g, b) {
  return `#${[r, g, b].map((x) => clamp255(x).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

/** Theme colour with Word's themeTint / themeShade (0-255 hex bytes). */
function themeColor(name, tint, shade, th) {
  const key = THEME_COLOR_KEYS[name] || name;
  const base = th && th.colors ? th.colors[key] : null;
  if (!base || !/^[0-9a-f]{6}$/i.test(base)) return undefined;
  let r = parseInt(base.slice(0, 2), 16);
  let g = parseInt(base.slice(2, 4), 16);
  let b = parseInt(base.slice(4, 6), 16);
  if (tint) {
    const t = parseInt(tint, 16) / 255;
    r = 255 - (255 - r) * t;
    g = 255 - (255 - g) * t;
    b = 255 - (255 - b) * t;
  }
  if (shade) {
    const s = parseInt(shade, 16) / 255;
    r *= s;
    g *= s;
    b *= s;
  }
  return hexOf(r, g, b);
}

/** w:color-like element -> '#RRGGBB' | 'auto' | undefined. */
function wordColor(node, th, attr = 'val', themeAttr = 'themeColor', tintAttr = 'themeTint', shadeAttr = 'themeShade') {
  if (!node) return undefined;
  const v = node.attr(attr);
  if (v && /^[0-9a-f]{6}$/i.test(v)) return `#${v.toUpperCase()}`;
  const tc = node.attr(themeAttr);
  if (tc) {
    const c = themeColor(tc, node.attr(tintAttr), node.attr(shadeAttr), th);
    if (c) return c;
  }
  if (v === 'auto') return 'auto';
  if (v && NAMED_COLORS[v]) return NAMED_COLORS[v];
  return undefined;
}

const NAMED_COLORS = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  yellow: '#FFFF00',
  white: '#FFFFFF',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
};

function mixHex(a, b, t) {
  const pa = [1, 3, 5].map((i) => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map((i) => parseInt(b.slice(i, i + 2), 16));
  return hexOf(...pa.map((x, i) => x * (1 - t) + pb[i] * t));
}

/** Effective background of a w:shd: fill, pattern colour or a percentage mix of both. null = no shading. */
function shading(node, th) {
  if (!node) return undefined;
  const val = node.attr('val', 'clear');
  if (val === 'nil') return null;
  const fill = wordColor(node, th, 'fill', 'themeFill', 'themeFillTint', 'themeFillShade');
  const color = wordColor(node, th, 'color', 'themeColor', 'themeTint', 'themeShade');
  const fillHex = fill && fill !== 'auto' ? fill : null;
  const colorHex = color && color !== 'auto' ? color : '#000000';
  if (val === 'clear' || val === 'none') return fillHex;
  if (val === 'solid') return colorHex;
  const pct = /^pct(\d+)$/.exec(val);
  if (pct) return mixHex(fillHex || '#FFFFFF', colorHex, Number(pct[1]) / 100);
  return fillHex;
}

function parseBorder(c, th) {
  if (!c) return undefined;
  const val = c.attr('val', 'none');
  if (val === 'none' || val === 'nil') return { none: true };
  const sz = Number(c.attr('sz', 4));
  const color = wordColor(c, th, 'color');
  return {
    style: val,
    w: Math.max(0.25, (Number.isFinite(sz) ? sz : 4) / 8),
    color: color && color !== 'auto' ? color : '#000000',
    space: Number(c.attr('space', 0)) || 0,
  };
}

function borderCss(b) {
  if (!b || b.none) return 'none';
  let style = 'solid';
  let w = b.w;
  const s = b.style;
  if (/^(double|triple)$|^thinThick|^thickThin|^thinThickThin|^thickThinThick|doubleWave/.test(s)) {
    style = 'double';
    w = Math.max(w * 3, 1.5);
  } else if (s === 'dotted') style = 'dotted';
  else if (/dash|dot/i.test(s)) style = 'dashed';
  else if (s === 'thick') w = Math.max(w, 1.5);
  else if (s === 'inset' || s === 'threeDEngrave') style = 'inset';
  else if (s === 'outset' || s === 'threeDEmboss') style = 'outset';
  return `${+w.toFixed(2)}pt ${style} ${b.color}`;
}

function parseBorders(node, th) {
  if (!node) return undefined;
  const o = {};
  for (const c of node.children) {
    let side = c.local;
    if (side === 'start') side = 'left';
    else if (side === 'end') side = 'right';
    o[side] = parseBorder(c, th);
  }
  return o;
}

// ---------- Fonts ----------

function themeFontName(name, th) {
  if (!name || !th) return undefined;
  const major = /^major/.test(name);
  const f = major ? th.fonts.major : th.fonts.minor;
  if (/EastAsia$/.test(name)) return f.ea || undefined;
  if (/Bidi$/.test(name)) return f.cs || undefined;
  return f.latin || undefined;
}

function fontAttr(c, key, th) {
  const themeKey = key === 'cs' ? 'cstheme' : `${key}Theme`;
  const t = c.attr(themeKey);
  if (t) {
    const f = themeFontName(t, th);
    if (f) return f;
  }
  return c.attr(key) || undefined;
}

// ---------- Run properties ----------

const RUN_TOGGLES = new Set(['b', 'i', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'webHidden', 'emboss', 'imprint', 'outline', 'shadow', 'rtl', 'cs', 'specVanish', 'noProof']);

function parseRPr(node, th) {
  const o = {};
  if (!node) return o;
  for (const c of node.children) {
    const k = c.local;
    if (RUN_TOGGLES.has(k)) {
      o[k] = onOff(c);
      continue;
    }
    switch (k) {
      case 'rStyle':
        o.rStyle = c.attr('val');
        break;
      case 'rFonts': {
        const f = fontAttr(c, 'ascii', th) || fontAttr(c, 'hAnsi', th);
        if (f) o.font = f;
        const ea = fontAttr(c, 'eastAsia', th);
        if (ea) o.fontEA = ea;
        const cs = fontAttr(c, 'cs', th);
        if (cs) o.fontCS = cs;
        break;
      }
      case 'u': {
        o.u = c.attr('val', 'single');
        const uc = wordColor(c, th, 'color');
        if (uc && uc !== 'auto') o.uColor = uc;
        break;
      }
      case 'color': {
        const col = wordColor(c, th);
        if (col) o.color = col;
        break;
      }
      case 'sz':
        o.sz = hpPt(c.attr('val'));
        break;
      case 'szCs':
        o.szCs = hpPt(c.attr('val'));
        break;
      case 'highlight': {
        const v = c.attr('val');
        o.hl = v && v !== 'none' ? NAMED_COLORS[v] || null : null;
        break;
      }
      case 'shd':
        o.shd = shading(c, th);
        break;
      case 'vertAlign':
        o.va = c.attr('val');
        break;
      case 'position':
        o.pos = hpPt(c.attr('val'));
        break;
      case 'spacing':
        o.sp = twPt(c.attr('val'));
        break;
      case 'w':
        o.w = Number(c.attr('val')) || 100;
        break;
      case 'kern':
        o.kern = hpPt(c.attr('val'));
        break;
      case 'bdr':
        o.bdr = parseBorder(c, th);
        break;
      default:
        break;
    }
  }
  return o;
}

function mergeInto(target, layer) {
  if (!layer) return target;
  for (const k of Object.keys(layer)) if (layer[k] !== undefined) target[k] = layer[k];
  return target;
}

// ---------- Paragraph properties ----------

const JC_MAP = { start: 'left', end: 'right', left: 'left', right: 'right', center: 'center', both: 'both', distribute: 'distribute', lowKashida: 'both', mediumKashida: 'both', highKashida: 'both', thaiDistribute: 'distribute' };

function parsePPr(node, th) {
  const o = {};
  if (!node) return o;
  for (const c of node.children) {
    switch (c.local) {
      case 'pStyle':
        o.pStyle = c.attr('val');
        break;
      case 'keepNext':
      case 'keepLines':
      case 'pageBreakBefore':
      case 'widowControl':
      case 'contextualSpacing':
      case 'bidi':
      case 'suppressAutoHyphens':
      case 'mirrorIndents':
        o[c.local] = onOff(c);
        break;
      case 'outlineLvl': {
        const n = Number(c.attr('val'));
        o.outlineLvl = Number.isFinite(n) && n < 9 ? n : null;
        break;
      }
      case 'jc':
        o.jc = JC_MAP[c.attr('val')] || 'left';
        break;
      case 'numPr': {
        const ilvl = c.child('ilvl');
        const numId = c.child('numId');
        if (ilvl) o.ilvl = Number(ilvl.attr('val')) || 0;
        if (numId) o.numId = numId.attr('val');
        break;
      }
      case 'spacing': {
        const b = twPt(c.attr('before'));
        const a = twPt(c.attr('after'));
        if (b !== undefined) o.before = b;
        if (a !== undefined) o.after = a;
        if (c.attr('beforeAutospacing') !== undefined) o.beforeAuto = onOff(c, 'beforeAutospacing');
        if (c.attr('afterAutospacing') !== undefined) o.afterAuto = onOff(c, 'afterAutospacing');
        const line = c.attr('line');
        if (line !== undefined) {
          o.line = Number(line);
          o.lineRule = c.attr('lineRule', 'auto');
        }
        break;
      }
      case 'ind': {
        const l = twPt(c.attr('left') ?? c.attr('start'));
        const r = twPt(c.attr('right') ?? c.attr('end'));
        const f = twPt(c.attr('firstLine'));
        const h = twPt(c.attr('hanging'));
        if (l !== undefined) o.indL = l;
        if (r !== undefined) o.indR = r;
        if (h !== undefined) o.indFirst = -h;
        else if (f !== undefined) o.indFirst = f;
        break;
      }
      case 'tabs':
        o.tabs = c.childrenOf('tab').map((t) => ({ val: t.attr('val', 'left'), pos: twPt(t.attr('pos')) || 0, leader: t.attr('leader', 'none') }));
        break;
      case 'pBdr':
        o.pBdr = parseBorders(c, th);
        break;
      case 'shd':
        o.shd = shading(c, th);
        break;
      case 'framePr':
        o.framePr = { dropCap: c.attr('dropCap'), lines: Number(c.attr('lines', 1)) || 1, hSpace: twPt(c.attr('hSpace')) || 0, w: twPt(c.attr('w')), h: twPt(c.attr('h')), xAlign: c.attr('xAlign'), x: twPt(c.attr('x')), y: twPt(c.attr('y')), wrap: c.attr('wrap'), hRule: c.attr('hRule') };
        break;
      case 'textAlignment':
        o.textAlignment = c.attr('val');
        break;
      default:
        break;
    }
  }
  return o;
}

function mergeP(target, layer) {
  if (!layer) return target;
  for (const k of Object.keys(layer)) {
    const v = layer[k];
    if (v === undefined) continue;
    if (k === 'tabs') {
      const map = new Map((target.tabs || []).map((t) => [Math.round(t.pos * 20), t]));
      for (const t of v) {
        const key = Math.round(t.pos * 20);
        if (t.val === 'clear') map.delete(key);
        else map.set(key, t);
      }
      target.tabs = [...map.values()].sort((a, b) => a.pos - b.pos);
    } else if (k === 'pBdr') {
      target.pBdr = { ...(target.pBdr || {}), ...v };
    } else target[k] = v;
  }
  return target;
}

// ---------- Tables ----------

function parseCellMar(node) {
  if (!node) return undefined;
  const o = {};
  for (const c of node.children) {
    let side = c.local;
    if (side === 'start') side = 'left';
    else if (side === 'end') side = 'right';
    const type = c.attr('type', 'dxa');
    if (type === 'dxa' || type === 'auto' || !type) o[side] = twPt(c.attr('w')) || 0;
  }
  return o;
}

function parseWidth(c) {
  if (!c) return undefined;
  const type = c.attr('type', 'dxa');
  const w = c.attr('w');
  if (type === 'pct') {
    const s = String(w || '0');
    return { type: 'pct', v: s.endsWith('%') ? parseFloat(s) : Number(s) / 50 };
  }
  if (type === 'auto' || type === 'nil') return { type: 'auto', v: 0 };
  return { type: 'dxa', v: twPt(w) || 0 };
}

function parseTblLook(c) {
  if (!c) return undefined;
  const hex = parseInt(c.attr('val', '0'), 16) || 0;
  const flag = (name, bit) => {
    const v = c.attr(name);
    if (v !== undefined) return v === '1' || v === 'true';
    return (hex & bit) !== 0;
  };
  return {
    firstRow: flag('firstRow', 0x20),
    lastRow: flag('lastRow', 0x40),
    firstCol: flag('firstColumn', 0x80),
    lastCol: flag('lastColumn', 0x100),
    noHBand: flag('noHBand', 0x200),
    noVBand: flag('noVBand', 0x400),
  };
}

function parseTblPr(node, th) {
  const o = {};
  if (!node) return o;
  for (const c of node.children) {
    switch (c.local) {
      case 'tblStyle':
        o.style = c.attr('val');
        break;
      case 'tblW':
        o.w = parseWidth(c);
        break;
      case 'jc':
        o.jc = JC_MAP[c.attr('val')] || c.attr('val');
        break;
      case 'tblInd':
        o.ind = twPt(c.attr('w')) || 0;
        break;
      case 'tblBorders':
        o.borders = parseBorders(c, th);
        break;
      case 'tblCellMar':
        o.cellMar = parseCellMar(c);
        break;
      case 'tblLayout':
        o.layout = c.attr('type');
        break;
      case 'tblLook':
        o.look = parseTblLook(c);
        break;
      case 'shd':
        o.shd = shading(c, th);
        break;
      case 'tblCellSpacing':
        o.cellSpacing = twPt(c.attr('w')) || 0;
        break;
      case 'tblStyleRowBandSize':
        o.rowBand = Number(c.attr('val')) || 1;
        break;
      case 'tblStyleColBandSize':
        o.colBand = Number(c.attr('val')) || 1;
        break;
      case 'bidiVisual':
        o.bidi = onOff(c);
        break;
      default:
        break;
    }
  }
  return o;
}

function parseTrPr(node) {
  const o = {};
  if (!node) return o;
  for (const c of node.children) {
    switch (c.local) {
      case 'trHeight':
        o.h = twPt(c.attr('val')) || 0;
        o.hRule = c.attr('hRule', 'atLeast');
        break;
      case 'tblHeader':
        o.header = onOff(c);
        break;
      case 'cantSplit':
        o.cantSplit = onOff(c);
        break;
      case 'gridBefore':
        o.gridBefore = Number(c.attr('val')) || 0;
        break;
      case 'gridAfter':
        o.gridAfter = Number(c.attr('val')) || 0;
        break;
      case 'jc':
        o.jc = JC_MAP[c.attr('val')] || c.attr('val');
        break;
      case 'hidden':
        o.hidden = onOff(c);
        break;
      default:
        break;
    }
  }
  return o;
}

function parseTcPr(node, th) {
  const o = {};
  if (!node) return o;
  for (const c of node.children) {
    switch (c.local) {
      case 'tcW':
        o.w = parseWidth(c);
        break;
      case 'gridSpan':
        o.span = Number(c.attr('val')) || 1;
        break;
      case 'hMerge':
        o.hMerge = c.attr('val', 'continue');
        break;
      case 'vMerge':
        o.vMerge = c.attr('val', 'continue');
        break;
      case 'tcBorders':
        o.borders = parseBorders(c, th);
        break;
      case 'shd':
        o.shd = shading(c, th);
        break;
      case 'vAlign':
        o.vAlign = c.attr('val');
        break;
      case 'tcMar':
        o.mar = parseCellMar(c);
        break;
      case 'noWrap':
        o.noWrap = onOff(c);
        break;
      case 'textDirection':
        o.textDir = c.attr('val');
        break;
      case 'hideMark':
        o.hideMark = onOff(c);
        break;
      default:
        break;
    }
  }
  return o;
}

function mergeTbl(target, layer) {
  if (!layer) return target;
  for (const k of Object.keys(layer)) {
    const v = layer[k];
    if (v === undefined) continue;
    if ((k === 'borders' || k === 'cellMar' || k === 'mar') && v && typeof v === 'object') target[k] = { ...(target[k] || {}), ...v };
    else target[k] = v;
  }
  return target;
}

// ---------- Style sheet ----------

class StyleSheet {
  constructor(stylesXml, th) {
    this.th = th;
    this.styles = new Map();
    this.docPPr = {};
    this.docRPr = {};
    this.defaultPara = null;
    this.defaultChar = null;
    this.defaultTable = null;
    this.cache = new Map();
    if (!stylesXml) return;
    const dd = stylesXml.child('docDefaults');
    if (dd) {
      this.docRPr = parseRPr(dd.child('rPrDefault')?.child('rPr'), th);
      this.docPPr = parsePPr(dd.child('pPrDefault')?.child('pPr'), th);
    }
    for (const s of stylesXml.childrenOf('style')) {
      const id = s.attr('styleId');
      if (!id) continue;
      const type = s.attr('type', 'paragraph');
      const rec = {
        id,
        type,
        name: s.child('name')?.attr('val') || id,
        basedOn: s.child('basedOn')?.attr('val') || null,
        link: s.child('link')?.attr('val') || null,
        pPr: parsePPr(s.child('pPr'), th),
        rPr: parseRPr(s.child('rPr'), th),
        tblPr: parseTblPr(s.child('tblPr'), th),
        trPr: parseTrPr(s.child('trPr')),
        tcPr: parseTcPr(s.child('tcPr'), th),
        cond: {},
      };
      for (const sp of s.childrenOf('tblStylePr')) {
        rec.cond[sp.attr('type')] = {
          pPr: parsePPr(sp.child('pPr'), th),
          rPr: parseRPr(sp.child('rPr'), th),
          tblPr: parseTblPr(sp.child('tblPr'), th),
          trPr: parseTrPr(sp.child('trPr')),
          tcPr: parseTcPr(sp.child('tcPr'), th),
        };
      }
      this.styles.set(id, rec);
      if (onOff(s, 'default') && s.attr('default') !== undefined) {
        if (type === 'paragraph' && !this.defaultPara) this.defaultPara = id;
        else if (type === 'character' && !this.defaultChar) this.defaultChar = id;
        else if (type === 'table' && !this.defaultTable) this.defaultTable = id;
      }
    }
  }

  chain(id, type) {
    const out = [];
    const seen = new Set();
    let cur = id && this.styles.get(id);
    if (cur && type && cur.type !== type) cur = null;
    while (cur && !seen.has(cur.id) && out.length < 30) {
      seen.add(cur.id);
      out.unshift(cur);
      cur = cur.basedOn ? this.styles.get(cur.basedOn) : null;
    }
    return out;
  }

  /** Resolved paragraph style (pPr + rPr) along its basedOn chain. Unknown ids fall back to the default style. */
  para(id) {
    const key = `p|${id}`;
    if (this.cache.has(key)) return this.cache.get(key);
    let chain = this.chain(id, 'paragraph');
    if (!chain.length && this.defaultPara) chain = this.chain(this.defaultPara, 'paragraph');
    const pPr = {};
    const rPr = {};
    for (const s of chain) {
      mergeP(pPr, s.pPr);
      mergeInto(rPr, s.rPr);
    }
    const out = { id: chain.length ? chain[chain.length - 1].id : null, pPr, rPr };
    this.cache.set(key, out);
    return out;
  }

  /** Resolved character style rPr. */
  char(id) {
    const key = `c|${id}`;
    if (this.cache.has(key)) return this.cache.get(key);
    const rPr = {};
    for (const s of this.chain(id, 'character')) mergeInto(rPr, s.rPr);
    this.cache.set(key, rPr);
    return rPr;
  }

  /** Resolved table style, including its conditional formats. */
  table(id) {
    const key = `t|${id}`;
    if (this.cache.has(key)) return this.cache.get(key);
    let chain = this.chain(id, 'table');
    if (!chain.length && this.defaultTable) chain = this.chain(this.defaultTable, 'table');
    const out = { pPr: {}, rPr: {}, tblPr: {}, trPr: {}, tcPr: {}, cond: {} };
    for (const s of chain) {
      mergeP(out.pPr, s.pPr);
      mergeInto(out.rPr, s.rPr);
      mergeTbl(out.tblPr, s.tblPr);
      mergeTbl(out.trPr, s.trPr);
      mergeTbl(out.tcPr, s.tcPr);
      for (const [type, c] of Object.entries(s.cond)) {
        const t = out.cond[type] || (out.cond[type] = { pPr: {}, rPr: {}, tblPr: {}, trPr: {}, tcPr: {} });
        mergeP(t.pPr, c.pPr);
        mergeInto(t.rPr, c.rPr);
        mergeTbl(t.tblPr, c.tblPr);
        mergeTbl(t.trPr, c.trPr);
        mergeTbl(t.tcPr, c.tcPr);
      }
    }
    this.cache.set(key, out);
    return out;
  }

  isDefaultPara(id) {
    return !id || id === this.defaultPara || !this.styles.has(id);
  }
}

// ---------- Numbering ----------

const SYMBOL_MAP = {
  symbol: { 0xb7: '•', 0xa8: '♣', 0xa7: '♦', 0xd8: '¬', 0x2d: '−', 0xae: '→', 0xde: '⇒', 0xb0: '°', 0xd7: '⋅' },
  wingdings: { 0xa7: '▪', 0xd8: '➢', 0xfc: '✓', 0xfb: '✗', 0xfd: '☒', 0xfe: '☑', 0x76: '❖', 0xa8: '◻', 0x6f: '□', 0x6e: '■', 0x71: '❑', 0x75: '◆', 0x77: '⬥', 0xe0: '➔', 0xe8: '➔', 0xf0: '⇨', 0x9f: '•', 0xa1: '○', 0x6c: '●', 0x70: '□', 0x4a: '☺', 0x46: '☞', 0x3e: '✆' },
};

/** Maps a symbol-font character (Symbol / Wingdings private-use code points) to a portable Unicode glyph. */
function mapSymbolChar(ch, font) {
  if (!ch) return { text: ch, font };
  const fam = String(font || '').toLowerCase();
  const table = fam.startsWith('wingdings') ? SYMBOL_MAP.wingdings : fam === 'symbol' ? SYMBOL_MAP.symbol : null;
  let out = '';
  let mapped = false;
  for (const c of ch) {
    let cp = c.codePointAt(0);
    if (cp >= 0xf000 && cp <= 0xf0ff) cp -= 0xf000;
    if (table && table[cp]) {
      out += table[cp];
      mapped = true;
    } else out += c;
  }
  return { text: out, mapped };
}

function roman(n) {
  if (n <= 0 || n >= 4000) return String(n);
  const map = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let out = '';
  for (const [v, s] of map) {
    while (n >= v) {
      out += s;
      n -= v;
    }
  }
  return out;
}

function letters(n) {
  if (n <= 0) return '';
  const ch = String.fromCharCode(65 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}

const CHICAGO = ['*', '†', '‡', '§'];

function formatNumber(n, fmt) {
  switch (fmt) {
    case 'decimalZero':
      return n < 10 ? `0${n}` : String(n);
    case 'upperRoman':
      return roman(n);
    case 'lowerRoman':
      return roman(n).toLowerCase();
    case 'upperLetter':
      return letters(n);
    case 'lowerLetter':
      return letters(n).toLowerCase();
    case 'ordinal': {
      const s = n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th';
      return `${n}${s}`;
    }
    case 'decimalEnclosedCircle':
    case 'decimalEnclosedCircleChinese':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedParen':
      return `(${n})`;
    case 'chicago':
      return CHICAGO[(n - 1) % 4].repeat(Math.floor((n - 1) / 4) + 1);
    case 'hex':
      return n.toString(16).toUpperCase();
    case 'none':
    case 'bullet':
      return '';
    default:
      return String(n);
  }
}

class Numbering {
  constructor(numXml, styles, th) {
    this.styles = styles;
    this.abstracts = new Map();
    this.nums = new Map();
    this.counters = new Map();
    this.used = new Set();
    if (!numXml) return;
    for (const a of numXml.childrenOf('abstractNum')) {
      const id = a.attr('abstractNumId');
      const levels = [];
      for (const l of a.childrenOf('lvl')) levels[Number(l.attr('ilvl')) || 0] = this.parseLvl(l, th);
      this.abstracts.set(id, {
        id,
        levels,
        numStyleLink: a.child('numStyleLink')?.attr('val') || null,
        styleLink: a.child('styleLink')?.attr('val') || null,
      });
    }
    for (const n of numXml.childrenOf('num')) {
      const id = n.attr('numId');
      const overrides = {};
      for (const o of n.childrenOf('lvlOverride')) {
        const ilvl = Number(o.attr('ilvl')) || 0;
        const so = o.child('startOverride');
        const lvl = o.child('lvl');
        overrides[ilvl] = { start: so ? Number(so.attr('val')) : undefined, lvl: lvl ? this.parseLvl(lvl, th) : null };
      }
      this.nums.set(id, { id, abstractId: n.child('abstractNumId')?.attr('val'), overrides });
    }
  }

  parseLvl(l, th) {
    const start = l.child('start');
    return {
      start: start ? Number(start.attr('val')) : 1,
      fmt: l.child('numFmt')?.attr('val') || 'decimal',
      text: l.child('lvlText')?.attr('val') ?? '',
      jc: l.child('lvlJc')?.attr('val') || 'left',
      suff: l.child('suff')?.attr('val') || 'tab',
      isLgl: !!l.child('isLgl'),
      restart: l.child('lvlRestart') ? Number(l.child('lvlRestart').attr('val')) : undefined,
      pStyle: l.child('pStyle')?.attr('val') || null,
      pPr: parsePPr(l.child('pPr'), th),
      rPr: parseRPr(l.child('rPr'), th),
    };
  }

  abstractFor(numId, depth = 0) {
    const num = this.nums.get(String(numId));
    if (!num) return null;
    let abs = this.abstracts.get(num.abstractId);
    // numStyleLink: the definition lives in the abstract linked through a numbering style
    if (abs && abs.numStyleLink && depth < 4) {
      const st = this.styles.styles.get(abs.numStyleLink);
      const linkedNumId = st && st.pPr && st.pPr.numId;
      if (linkedNumId && linkedNumId !== String(numId)) {
        const linked = this.abstractFor(linkedNumId, depth + 1);
        if (linked) abs = linked.abs;
      }
    }
    return abs ? { num, abs } : null;
  }

  level(numId, ilvl) {
    const r = this.abstractFor(numId);
    if (!r) return null;
    const ov = r.num.overrides[ilvl];
    const lvl = (ov && ov.lvl) || r.abs.levels[ilvl] || null;
    return lvl;
  }

  /** Advances the list counter of (numId, ilvl) and returns the label text and level definition. */
  next(numId, ilvl) {
    const r = this.abstractFor(numId);
    if (!r) return null;
    ilvl = Math.max(0, Math.min(8, ilvl || 0));
    const lvls = [];
    for (let i = 0; i < 9; i++) {
      const ov = r.num.overrides[i];
      lvls[i] = (ov && ov.lvl) || r.abs.levels[i] || null;
    }
    const lvl = lvls[ilvl];
    if (!lvl) return null;
    const hasOverride = Object.values(r.num.overrides).some((o) => o.start !== undefined || o.lvl);
    const key = hasOverride ? `n${r.num.id}` : `a${r.abs.id}`;
    let c = this.counters.get(key);
    if (!c) {
      c = new Array(9).fill(undefined);
      this.counters.set(key, c);
    }
    const startOf = (i) => {
      const ov = r.num.overrides[i];
      if (ov && ov.start !== undefined && !this.used.has(`${r.num.id}|${i}`)) return ov.start;
      return lvls[i] ? lvls[i].start : 1;
    };
    if (c[ilvl] === undefined) c[ilvl] = startOf(ilvl);
    else c[ilvl]++;
    this.used.add(`${r.num.id}|${ilvl}`);
    for (let k = ilvl + 1; k < 9; k++) {
      const rs = lvls[k] ? lvls[k].restart : undefined;
      if (rs === 0) continue;
      if (rs === undefined || rs - 1 >= ilvl) c[k] = undefined;
    }
    let text = lvl.text || '';
    if (lvl.fmt !== 'bullet') {
      text = text.replace(/%([1-9])/g, (m, d) => {
        const i = Number(d) - 1;
        const v = c[i] !== undefined ? c[i] : startOf(i);
        const fmt = lvl.isLgl && i < ilvl ? 'decimal' : lvls[i] ? lvls[i].fmt : 'decimal';
        return formatNumber(v, fmt);
      });
    }
    return { text, lvl };
  }
}

module.exports = {
  measure,
  twPt,
  hpPt,
  emuPt,
  onOff,
  wordColor,
  shading,
  parseBorder,
  parseBorders,
  borderCss,
  parseRPr,
  parsePPr,
  parseTblPr,
  parseTrPr,
  parseTcPr,
  mergeInto,
  mergeP,
  mergeTbl,
  StyleSheet,
  Numbering,
  formatNumber,
  mapSymbolChar,
  NAMED_COLORS,
};
