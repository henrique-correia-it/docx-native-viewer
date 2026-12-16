'use strict';

// Word document (.docx) -> page-independent model: sections, flow blocks (paragraphs and tables as HTML),
// headers/footers, footnotes, comments and floating objects. Pagination happens in the webview, where
// text can be measured with the real fonts.

const { parseZip, XmlNode } = require('./zip_xml');
const { createPartContext, renderDrawingObject, readRels, getXmlPart, findRelByType, parseTheme, getMediaRef } = require('./drawingml');
const S = require('./docx_styles');
const { ommlToMathml, ommlText } = require('./docx_math');

const { twPt, hpPt, emuPt, onOff, parsePPr, parseRPr, parseTblPr, parseTrPr, parseTcPr, mergeInto, mergeP, mergeTbl, borderCss, mapSymbolChar, formatNumber } = S;

const SUPPORTED_MC = new Set(['wps', 'wpg', 'wp14', 'w14', 'w15', 'w16se', 'w16du', 'w16cid', 'w16', 'a14', 'v', 'o', 'm', 'w10', 'aink', 'am3d']);

const FONT_SUBST = {
  calibri: ['Carlito'],
  'calibri light': ['Calibri', 'Carlito'],
  cambria: ['Caladea'],
  arial: ['Arimo', 'Liberation Sans', 'Helvetica'],
  'times new roman': ['Tinos', 'Liberation Serif', 'Times'],
  'courier new': ['Cousine', 'Liberation Mono', 'Courier'],
  aptos: ['Calibri', 'Carlito'],
  'aptos display': ['Aptos', 'Calibri Light', 'Calibri', 'Carlito'],
  'aptos narrow': ['Arial Narrow', 'Aptos'],
  helvetica: ['Arial', 'Arimo'],
  'segoe ui': ['Selawik', 'Arial'],
  georgia: ['Gelasio'],
  garamond: ['EB Garamond'],
};
const SERIF_RE = /times|serif|georgia|garamond|cambria|book|roman|minion|palatino|caslon|baskerville|didot|bodoni|caladea|tinos/i;
const MONO_RE = /courier|mono|consolas|menlo|code|typewriter|cousine/i;

function esc(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
}

/** Compact number for CSS (pt). */
function n(v) {
  return Number.isFinite(v) ? +v.toFixed(2) : 0;
}

function fnv(str) {
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(36);
}

function safeId(name) {
  return String(name).replace(/[^\w-]/g, '_');
}

function luminance(hex) {
  if (!hex || hex[0] !== '#') return 1;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
}

/** Children of `node` with local name `name`, looking through content controls and custom XML wrappers. */
function flatten(node, name, out = []) {
  for (const c of node.children) {
    if (c.local === name) out.push(c);
    else if (c.local === 'sdt') {
      const content = c.child('sdtContent');
      if (content) flatten(content, name, out);
    } else if (c.local === 'customXml' || c.local === 'smartTag') flatten(c, name, out);
  }
  return out;
}

function resolveAC(ac) {
  for (const choice of ac.childrenOf('Choice')) {
    const req = String(choice.attr('Requires', '')).split(/\s+/).filter(Boolean);
    if (req.every((r) => SUPPORTED_MC.has(r))) return choice.children;
  }
  const fb = ac.child('Fallback');
  return fb ? fb.children : [];
}

function parseXfrm(x) {
  if (!x) return null;
  const off = x.child('off');
  const ext = x.child('ext');
  const chOff = x.child('chOff');
  const chExt = x.child('chExt');
  return {
    x: emuPt(off?.attr('x')) || 0,
    y: emuPt(off?.attr('y')) || 0,
    w: emuPt(ext?.attr('cx')) || 0,
    h: emuPt(ext?.attr('cy')) || 0,
    chX: emuPt(chOff?.attr('x')) || 0,
    chY: emuPt(chOff?.attr('y')) || 0,
    chW: emuPt(chExt?.attr('cx')) || 0,
    chH: emuPt(chExt?.attr('cy')) || 0,
    rot: (Number(x.attr('rot', 0)) || 0) / 60000,
  };
}

/** CSS length in VML style attributes -> pt. Bare numbers are pixels. */
function cssLen(v) {
  if (v === undefined || v === null || v === '') return undefined;
  const m = /^\s*(-?[\d.]+)\s*(pt|in|cm|mm|px|pc|em)?\s*$/i.exec(String(v));
  if (!m) return undefined;
  const x = parseFloat(m[1]);
  switch ((m[2] || 'px').toLowerCase()) {
    case 'pt':
      return x;
    case 'in':
      return x * 72;
    case 'cm':
      return (x * 72) / 2.54;
    case 'mm':
      return (x * 72) / 25.4;
    case 'pc':
      return x * 12;
    case 'em':
      return x * 12;
    default:
      return x * 0.75;
  }
}

function parseStyleAttr(s) {
  const o = {};
  for (const part of String(s || '').split(';')) {
    const i = part.indexOf(':');
    if (i > 0) o[part.slice(0, i).trim().toLowerCase()] = part.slice(i + 1).trim();
  }
  return o;
}

const VML_COLORS = { black: '#000000', white: '#FFFFFF', silver: '#C0C0C0', gray: '#808080', grey: '#808080', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', navy: '#000080', maroon: '#800000', purple: '#800080', teal: '#008080', olive: '#808000', lime: '#00FF00', aqua: '#00FFFF', fuchsia: '#FF00FF', window: '#FFFFFF', windowText: '#000000' };

function vmlColor(v, fallback) {
  if (!v) return fallback;
  const s = String(v).trim().split(/\s+/)[0];
  if (/^#[0-9a-f]{6}$/i.test(s)) return s.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(s)) return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
  return VML_COLORS[s] || VML_COLORS[s.toLowerCase()] || fallback;
}

const LEADERS = { dot: 'd', hyphen: 'h', underscore: 'u', middleDot: 'm', heavy: 'u' };

// ---------------------------------------------------------------------------

class DocxRenderSession {
  constructor() {
    this.parseCache = new Map();
  }

  /** @param {Buffer} buf */
  render(buf) {
    const files = parseZip(buf);
    files.parseCache = this.parseCache;
    const rootRels = readRels(files, '');
    const docPath = findRelByType(rootRels, '/officeDocument') || 'word/document.xml';
    const docXml = getXmlPart(files, docPath);
    const body = docXml && docXml.child('body');
    if (!body) {
      const err = new Error('This file has no Word document part (word/document.xml).');
      err.code = 'NODOCUMENT';
      throw err;
    }
    const r = new DocRenderer(files, docPath, docXml);
    return r.run();
  }
}

class DocRenderer {
  constructor(files, docPath, docXml) {
    this.files = files;
    this.docPath = docPath;
    this.docXml = docXml;
    this.docRels = readRels(files, docPath);
    const part = (suffix) => findRelByType(this.docRels, suffix);
    this.themePath = part('/theme');
    this.themeXml = this.themePath ? getXmlPart(files, this.themePath) : null;
    const theme = parseTheme(this.themeXml);
    this.th = { colors: theme.themeColors, fonts: this.themeFonts(theme) };
    this.st = new S.StyleSheet(getXmlPart(files, part('/styles')), this.th);
    this.num = new S.Numbering(getXmlPart(files, part('/numbering')), this.st, this.th);
    this.settings = this.readSettings(getXmlPart(files, part('/settings')));
    this.fontTable = this.readFontTable(getXmlPart(files, part('/fontTable')));
    this.footnotesPath = part('/footnotes');
    this.endnotesPath = part('/endnotes');
    this.commentsPath = part('/comments');
    this.notes = { footnote: this.indexNotes(this.footnotesPath, 'footnote'), endnote: this.indexNotes(this.endnotesPath, 'endnote') };

    this.warnings = [];
    this.mediaIndex = new Map();
    this.mediaUsed = new Set();
    this.dctxCache = new Map();
    this.fonts = new Map();
    this.classes = new Map();
    this.anchors = [];
    this.footnotes = {};
    this.fnSeq = 0;
    this.endnotes = [];
    this.enSeq = 0;
    this.comments = [];
    this.activeComments = [];
    this.fld = [];
    this.idSeq = 0;
    this.words = 0;
    this.countWords = true;
    this.pendingDropCap = null;
    this.parts = {};
    this.part = this.partCtx(docPath);
    this.defaultFont = this.st.docRPr.font || this.th.fonts.minor.latin || 'Times New Roman';
  }

  themeFonts(theme) {
    const out = { major: { latin: theme.majorFont }, minor: { latin: theme.minorFont } };
    const fs = this.themeXml?.child('themeElements')?.child('fontScheme');
    for (const k of ['major', 'minor']) {
      const f = fs?.child(`${k}Font`);
      if (!f) continue;
      out[k].ea = f.child('ea')?.attr('typeface') || undefined;
      out[k].cs = f.child('cs')?.attr('typeface') || undefined;
    }
    return out;
  }

  readSettings(x) {
    const o = { tabStop: 36, evenOdd: false, fnFmt: 'decimal', enFmt: 'lowerRoman', mirror: false };
    if (!x) return o;
    const dts = x.child('defaultTabStop');
    if (dts) o.tabStop = twPt(dts.attr('val')) || 36;
    o.evenOdd = !!x.child('evenAndOddHeaders') && onOff(x.child('evenAndOddHeaders'));
    o.mirror = !!x.child('mirrorMargins') && onOff(x.child('mirrorMargins'));
    o.fnFmt = x.child('footnotePr')?.child('numFmt')?.attr('val') || 'decimal';
    o.enFmt = x.child('endnotePr')?.child('numFmt')?.attr('val') || 'lowerRoman';
    return o;
  }

  readFontTable(x) {
    const map = new Map();
    for (const f of x ? x.childrenOf('font') : []) {
      map.set(String(f.attr('name', '')).toLowerCase(), { family: f.child('family')?.attr('val'), alt: f.child('altName')?.attr('val') });
    }
    return map;
  }

  indexNotes(path, tag) {
    const map = new Map();
    const xml = path ? getXmlPart(this.files, path) : null;
    for (const nnode of xml ? xml.childrenOf(tag) : []) {
      const type = nnode.attr('type');
      if (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice') continue;
      map.set(nnode.attr('id'), nnode);
    }
    return { path, map };
  }

  partCtx(path) {
    if (this.dctxCache.has(path)) return this.dctxCache.get(path);
    const p = {
      path,
      rels: readRels(this.files, path),
      dctx: createPartContext({ files: this.files, partPath: path, themeXml: this.themeXml, mediaIndex: this.mediaIndex, partMedia: this.mediaUsed, warnings: this.warnings }),
    };
    this.dctxCache.set(path, p);
    return p;
  }

  /** Runs `fn` with another part (header, footnotes, comments) as the source of relationships. */
  withPart(path, fn) {
    const saved = { part: this.part, fld: this.fld, active: this.activeComments, count: this.countWords };
    this.part = this.partCtx(path);
    this.fld = [];
    this.activeComments = [];
    this.countWords = false;
    try {
      return fn();
    } finally {
      this.part = saved.part;
      this.fld = saved.fld;
      this.activeComments = saved.active;
      this.countWords = saved.count;
    }
  }

  /** Nested content (text boxes, footnotes) inside a paragraph: own field/comment state. */
  nested(fn) {
    const saved = { fld: this.fld, active: this.activeComments, count: this.countWords };
    this.fld = [];
    this.activeComments = [];
    this.countWords = false;
    try {
      return fn();
    } finally {
      this.fld = saved.fld;
      this.activeComments = saved.active;
      this.countWords = saved.count;
    }
  }

  // ---------- CSS classes ----------

  fontCls(name, ea) {
    const fam = name || this.defaultFont;
    const key = `${fam}|${ea || ''}`;
    let f = this.fonts.get(key);
    if (!f) {
      const list = [fam];
      if (ea && ea !== fam) list.push(ea);
      const lower = fam.toLowerCase();
      const ft = this.fontTable.get(lower);
      if (ft && ft.alt) list.push(ft.alt);
      for (const s of FONT_SUBST[lower] || []) list.push(s);
      let generic = 'sans-serif';
      const famType = ft && ft.family;
      if (famType === 'roman' || SERIF_RE.test(fam)) generic = 'serif';
      else if (famType === 'modern' || MONO_RE.test(fam)) generic = 'monospace';
      const stack = [...new Set(list)].map((x) => `'${String(x).replace(/['\\<>]/g, '')}'`).join(',') + `,${generic}`;
      f = { cls: `f${this.fonts.size}`, family: fam, stack };
      this.fonts.set(key, f);
    }
    return f.cls;
  }

  cls(css) {
    let c = this.classes.get(css);
    if (!c) {
      c = `k${this.classes.size}`;
      this.classes.set(css, c);
    }
    return c;
  }

  // ---------- Properties ----------

  /** Effective paragraph properties + base run properties of a paragraph. */
  paraProps(pPrNode, env) {
    const direct = parsePPr(pPrNode, this.th);
    const style = this.st.para(direct.pStyle);
    const isDefault = this.st.isDefaultPara(direct.pStyle);
    const pPr = mergeP({}, this.st.docPPr);
    const rPr = mergeInto({}, this.st.docRPr);
    if (env.tbl && !isDefault) {
      mergeP(pPr, env.tbl.pPr);
      mergeInto(rPr, env.tbl.rPr);
    }
    mergeP(pPr, style.pPr);
    mergeInto(rPr, style.rPr);
    if (env.tbl && isDefault) {
      mergeP(pPr, env.tbl.pPr);
      mergeInto(rPr, env.tbl.rPr);
    }
    // Numbering: from direct formatting or the style; its level indents sit between style and direct
    let numId = direct.numId !== undefined ? direct.numId : style.pPr.numId;
    let ilvl = direct.ilvl !== undefined ? direct.ilvl : style.pPr.ilvl || 0;
    let lvl = null;
    if (numId && numId !== '0') {
      lvl = this.num.level(numId, ilvl);
      if (lvl) mergeP(pPr, lvl.pPr);
    } else numId = null;
    const d = { ...direct };
    delete d.pStyle;
    mergeP(pPr, d);
    pPr.styleId = style.id || direct.pStyle || null;
    return { pPr, rPr, numId, ilvl, lvl, markRPr: pPrNode ? pPrNode.child('rPr') : null };
  }

  runProps(base, rPrNode) {
    const direct = parseRPr(rPrNode, this.th);
    const out = { ...base };
    if (direct.rStyle) mergeInto(out, this.st.char(direct.rStyle));
    mergeInto(out, direct);
    return out;
  }

  runCss(rp, env) {
    const p = [];
    const sz = rp.sz || 10;
    let size = sz;
    const va = rp.va;
    if (va === 'superscript' || va === 'subscript') size = sz * 0.65;
    p.push(`font-size:${n(size)}pt`);
    if (rp.b) p.push('font-weight:700');
    if (rp.i) p.push('font-style:italic');
    let color = rp.color && rp.color !== 'auto' ? rp.color : null;
    if (!color && env.autoColor) color = env.autoColor;
    const bg = rp.hl || (rp.shd && rp.shd !== 'auto' ? rp.shd : null);
    if (!color && bg && luminance(bg) < 0.45) color = '#FFFFFF';
    if (color) p.push(`color:${color}`);
    if (bg) p.push(`background-color:${bg}`);
    const lines = [];
    let style = '';
    if (rp.u && rp.u !== 'none') {
      lines.push('underline');
      const u = rp.u;
      if (/^double/.test(u)) style = 'double';
      else if (/^dotted/.test(u)) style = 'dotted';
      else if (/dash|dotDash/i.test(u)) style = 'dashed';
      else if (/wav/i.test(u)) style = 'wavy';
    }
    if (rp.strike || rp.dstrike) {
      lines.push('line-through');
      if (rp.dstrike && !style) style = 'double';
    }
    if (lines.length) {
      p.push(`text-decoration:${lines.join(' ')}${style ? ` ${style}` : ''}${rp.uColor ? ` ${rp.uColor}` : ''}`);
      if (rp.u === 'thick' || /Heavy$/.test(rp.u || '')) p.push('text-decoration-thickness:2px');
      if (rp.u === 'words') p.push('text-decoration-skip-ink:auto');
    }
    let top = 0;
    if (va === 'superscript') top -= sz * 0.35;
    else if (va === 'subscript') top += sz * 0.14;
    if (rp.pos) top -= rp.pos;
    if (top) p.push(`position:relative;top:${n(top)}pt`);
    if (rp.sp) p.push(`letter-spacing:${n(rp.sp)}pt`);
    if (rp.caps) p.push('text-transform:uppercase');
    else if (rp.smallCaps) p.push('font-variant:small-caps');
    if (rp.kern && sz >= rp.kern) p.push('font-kerning:normal');
    if (rp.emboss) p.push('text-shadow:-0.5px -0.5px 0 rgba(255,255,255,.7),0.5px 0.5px 0 rgba(0,0,0,.35)');
    else if (rp.imprint) p.push('text-shadow:0.5px 0.5px 0 rgba(255,255,255,.7),-0.5px -0.5px 0 rgba(0,0,0,.35)');
    else if (rp.shadow) p.push('text-shadow:1px 1px 1px rgba(0,0,0,.35)');
    if (rp.outline) p.push('-webkit-text-stroke:0.6px currentColor;-webkit-text-fill-color:#FFFFFF');
    if (rp.rtl) p.push('direction:rtl;unicode-bidi:embed');
    if (rp.bdr && !rp.bdr.none) p.push(`border:${borderCss(rp.bdr)};padding:0 1pt`);
    return p.join(';');
  }

  runOpen(rp, env, extraCls = '') {
    const f = this.fontCls(rp.font, rp.fontEA);
    const k = this.cls(this.runCss(rp, env));
    return `<span class="r ${f} ${k}${extraCls}"`;
  }

  // ---------- Body ----------

  run() {
    const body = this.docXml.child('body');
    // Section geometry is needed while rendering (floating objects are positioned against the column)
    this.sections = this.collectSections(body);
    this.secIndex = 0;
    const items = this.blockItems(body.children, { container: 'body', colW: this.sections[0].colW });
    const blocks = [];
    const outline = [];
    let prev = null;
    for (const it of items) {
      if (it.type === 'sect') {
        if (blocks.length) blocks[blocks.length - 1].endSec = it.index;
        continue;
      }
      // Paragraph spacing: contextual spacing between paragraphs of the same style
      if (prev && prev.type === 'p' && it.type === 'p' && prev.styleId === it.styleId) {
        if (it.contextual) it.before = 0;
        if (prev.contextual) prev.blockRef.sa = 0;
      }
      const html = it.type === 'p' ? this.finishP(it, false) : it.html;
      const b = {
        k: it.type === 'p' ? 'p' : 't',
        h: html,
        sb: it.type === 'p' ? it.before : 0,
        sa: it.type === 'p' ? it.after : 0,
        sec: it.sec,
      };
      if (it.keepNext) b.kn = 1;
      if (it.keepLines) b.kl = 1;
      if (it.pageBreakBefore) b.pb = 1;
      if (it.columnBreakBefore) b.cb = 1;
      if (it.widow === false) b.nw = 1;
      if (it.anchors && it.anchors.length) b.a = it.anchors;
      if (it.fns && it.fns.length) b.fn = it.fns;
      if (it.outline !== null && it.outline !== undefined && it.text && it.text.trim()) {
        b.ol = it.outline;
        outline.push({ lvl: it.outline, text: it.text.trim().slice(0, 200), b: blocks.length });
      }
      it.blockRef = b;
      blocks.push(b);
      prev = it;
    }
    for (const b of blocks) b.x = fnv(`${b.h}|${b.sb}|${b.sa}`);

    // Endnotes are shown after the last block
    const sections = this.sections.map((s) => this.publicSection(s));
    const css = [];
    for (const [rule, c] of this.classes) css.push(`.${c}{${rule}}`);
    const fonts = [...this.fonts.values()];
    for (const f of fonts) css.push(`.${f.cls}{font-family:${f.stack};--nlh:var(--nlh-${f.cls},1.2)}`);

    const bg = this.docXml.child('background')?.attr('color');
    const model = {
      kind: 'document',
      sections,
      blocks,
      parts: this.parts,
      footnotes: this.footnotes,
      endnotes: this.endnotes,
      anchors: this.anchors,
      comments: this.comments,
      fonts: fonts.map((f) => ({ cls: f.cls, family: f.family })),
      css: css.join('\n'),
      tabStop: this.settings.tabStop,
      evenOdd: this.settings.evenOdd,
      bg: bg && /^[0-9a-f]{6}$/i.test(bg) ? `#${bg}` : null,
      outline,
      words: this.words,
      title: this.readTitle(),
    };
    return { model, media: this.mediaIndex, mediaUsed: this.mediaUsed, warnings: this.warnings, files: this.files };
  }

  readTitle() {
    const core = getXmlPart(this.files, 'docProps/core.xml');
    return core?.child('title')?.text?.trim() || null;
  }

  collectSections(body) {
    const sects = [];
    const walk = (nodes) => {
      for (const c of nodes) {
        if (c.local === 'p') {
          const sp = c.child('pPr')?.child('sectPr');
          if (sp) sects.push(sp);
        } else if (c.local === 'sdt') walk(c.child('sdtContent')?.children || []);
        else if (c.local === 'customXml') walk(c.children);
      }
    };
    walk(body.children);
    const last = body.child('sectPr');
    sects.push(last || null);
    const out = [];
    let prev = null;
    for (const sp of sects) {
      const s = this.parseSection(sp, prev);
      out.push(s);
      prev = s;
    }
    return out;
  }

  parseSection(sp, prev) {
    const pg = sp?.child('pgSz');
    const mar = sp?.child('pgMar');
    const pgW = twPt(pg?.attr('w')) || 612;
    const pgH = twPt(pg?.attr('h')) || 792;
    const m = {
      t: twPt(mar?.attr('top')) ?? 72,
      r: twPt(mar?.attr('right') ?? mar?.attr('end')) ?? 72,
      b: twPt(mar?.attr('bottom')) ?? 72,
      l: twPt(mar?.attr('left') ?? mar?.attr('start')) ?? 72,
      h: twPt(mar?.attr('header')) ?? 36,
      f: twPt(mar?.attr('footer')) ?? 36,
      g: twPt(mar?.attr('gutter')) || 0,
    };
    m.l += m.g;
    const colsNode = sp?.child('cols');
    const num = Math.max(1, Number(colsNode?.attr('num', 1)) || 1);
    const space = twPt(colsNode?.attr('space')) ?? 36;
    const bodyW = pgW - m.l - m.r;
    let widths = null;
    const colList = colsNode ? colsNode.childrenOf('col') : [];
    if (colList.length && colsNode.attr('equalWidth') === '0') widths = colList.map((c) => ({ w: twPt(c.attr('w')) || 0, space: twPt(c.attr('space')) || 0 }));
    const colW = widths ? widths[0].w : (bodyW - space * (num - 1)) / num;
    const refs = (tag) => {
      const o = {};
      for (const r of sp ? sp.childrenOf(tag) : []) o[r.attr('type', 'default')] = r.attr('r:id') || r.attr('id');
      return o;
    };
    const hdrRefs = refs('headerReference');
    const ftrRefs = refs('footerReference');
    const pgNum = sp?.child('pgNumType');
    const pgB = sp?.child('pgBorders');
    const s = {
      pgW,
      pgH,
      mar: m,
      cols: { n: num, space, sep: onOff(colsNode?.child?.('sep')) || colsNode?.attr('sep') === '1', widths },
      colW,
      type: sp?.child('type')?.attr('val') || 'nextPage',
      titlePg: !!sp?.child('titlePg') && onOff(sp.child('titlePg')),
      pgNumStart: pgNum && pgNum.attr('start') !== undefined ? Number(pgNum.attr('start')) : null,
      pgNumFmt: pgNum?.attr('fmt') || 'decimal',
      vAlign: sp?.child('vAlign')?.attr('val') || 'top',
      hdrRefs,
      ftrRefs,
      prev,
      borders: pgB ? S.parseBorders(pgB, this.th) : null,
      bordersOffset: pgB?.attr('offsetFrom') || 'text',
    };
    return s;
  }

  publicSection(s) {
    const pick = (refs, prevPick, type) => {
      if (refs[type]) return this.headerPart(refs[type]);
      return prevPick ? prevPick[type] : null;
    };
    const hdr = {};
    const ftr = {};
    for (const type of ['default', 'first', 'even']) {
      hdr[type] = pick(s.hdrRefs, s.prev && s.prev._hdr, type);
      ftr[type] = pick(s.ftrRefs, s.prev && s.prev._ftr, type);
    }
    s._hdr = hdr;
    s._ftr = ftr;
    const out = {
      pgW: n(s.pgW),
      pgH: n(s.pgH),
      mar: Object.fromEntries(Object.entries(s.mar).map(([k, v]) => [k, n(v)])),
      cols: { n: s.cols.n, space: n(s.cols.space), sep: !!s.cols.sep, widths: s.cols.widths },
      type: s.type,
      titlePg: s.titlePg,
      pgNumStart: s.pgNumStart,
      pgNumFmt: s.pgNumFmt,
      vAlign: s.vAlign,
      hdr,
      ftr,
    };
    if (s.borders) {
      out.borders = {};
      for (const side of ['top', 'left', 'bottom', 'right']) {
        const b = s.borders[side];
        if (b && !b.none) out.borders[side] = { css: borderCss(b), space: b.space };
      }
      out.bordersOffset = s.bordersOffset;
    }
    return out;
  }

  headerPart(rId) {
    const rel = this.docRels.get(rId);
    if (!rel || !rel.target || rel.external) return null;
    const path = rel.target;
    if (this.parts[path] !== undefined) return path;
    const xml = getXmlPart(this.files, path);
    if (!xml) return null;
    const sec = this.sections[Math.min(this.secIndex, this.sections.length - 1)];
    this.parts[path] = this.withPart(path, () => this.flow(xml.children, { container: 'hdr', colW: sec.pgW - sec.mar.l - sec.mar.r }));
    return path;
  }

  /** Top-level body content -> items (paragraph pieces and tables), tracking the current section. */
  blockItems(nodes, env) {
    const out = [];
    for (const c of nodes) {
      switch (c.local) {
        case 'p': {
          const sec = this.secIndex;
          const res = this.paragraph(c, { ...env, colW: this.sections[sec].colW });
          for (const r of res) {
            r.sec = sec;
            out.push(r);
          }
          if (c.child('pPr')?.child('sectPr')) {
            out.push({ type: 'sect', index: sec });
            this.secIndex = Math.min(this.secIndex + 1, this.sections.length - 1);
          }
          break;
        }
        case 'tbl': {
          const sec = this.secIndex;
          out.push({ type: 'tbl', html: this.table(c, { ...env, colW: this.sections[sec].colW }), sec });
          break;
        }
        case 'sdt':
          out.push(...this.blockItems(c.child('sdtContent')?.children || [], env));
          break;
        case 'customXml':
          out.push(...this.blockItems(c.children, env));
          break;
        default:
          break;
      }
    }
    return out;
  }

  /** Content of a container (cell, header, text box, note) as HTML. Spacing adds up like Word's (flex column: no margin collapsing). */
  flow(nodes, env) {
    const items = [];
    const walk = (list) => {
      for (const c of list) {
        if (c.local === 'p') items.push(...this.paragraph(c, env));
        else if (c.local === 'tbl') items.push({ type: 'tbl', html: this.table(c, env) });
        else if (c.local === 'sdt') walk(c.child('sdtContent')?.children || []);
        else if (c.local === 'customXml') walk(c.children);
      }
    };
    walk(nodes);
    let html = '';
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.type !== 'p') {
        html += it.html;
        continue;
      }
      const prev = items[i - 1];
      const next = items[i + 1];
      if (it.contextual && prev && prev.type === 'p' && prev.styleId === it.styleId) it.before = 0;
      if (it.contextual && next && next.type === 'p' && next.styleId === it.styleId) it.after = 0;
      if (env.container === 'cell') {
        // Auto spacing ("HTML spacing") is dropped at the edges of table cells
        if (!prev && it.beforeAuto) it.before = 0;
        if (!next && it.afterAuto) it.after = 0;
      }
      html += this.finishP(it, true);
    }
    return `<div class="fl">${html}</div>`;
  }

  // ---------- Paragraphs ----------

  paragraph(p, env) {
    const pPrNode = p.child('pPr');
    const pp = this.paraProps(pPrNode, env);
    const pPr = pp.pPr;
    const markRp = this.runProps(pp.rPr, pp.markRPr);
    const P = new ParaBuilder(this, env, pp.rPr);

    // List label
    if (pp.numId) {
      const label = this.num.next(pp.numId, pp.ilvl);
      if (label && label.lvl) {
        const lrp = { ...markRp };
        mergeInto(lrp, label.lvl.rPr);
        delete lrp.u;
        let text = label.text;
        let fontOverride = null;
        if (label.lvl.fmt === 'bullet' || /^[\uf000-\uf0ff]/.test(text)) {
          const m = mapSymbolChar(text, lrp.font);
          text = m.text;
          if (m.mapped && !/^(symbol|wingdings)/i.test(lrp.font || '')) fontOverride = null;
        }
        if (fontOverride) lrp.font = fontOverride;
        const suff = label.lvl.suff;
        const jc = label.lvl.jc;
        const after = suff === 'tab' ? '<span class="tab"></span>' : suff === 'space' ? ' ' : '';
        if (text || after) P.html += `${this.runOpen(lrp, env, ' num')}${jc && jc !== 'left' && jc !== 'start' ? ` data-nj="${jc}"` : ''}>${esc(text)}${after}</span>`;
      }
    }

    if (this.pendingDropCap && env.container === 'body') {
      const dc = this.pendingDropCap;
      this.pendingDropCap = null;
      const lineH = (markRp.sz || 10) * 1.2 * (pPr.lineRule === 'auto' || !pPr.lineRule ? (pPr.line || 240) / 240 : 1);
      P.html += `<span class="dropcap" style="height:${n(lineH * dc.lines)}pt;margin-right:${n(dc.hSpace)}pt">${dc.inner}</span>`;
    }

    P.inline(p);
    P.finish();

    const vanished = markRp.vanish && !P.visible;
    if (vanished) return [];

    // Drop cap frames float into the next paragraph
    if (pPr.framePr && (pPr.framePr.dropCap === 'drop' || pPr.framePr.dropCap === 'margin')) {
      this.pendingDropCap = { inner: P.segs.map((s) => s.html).join(''), lines: pPr.framePr.lines || 3, hSpace: pPr.framePr.hSpace || 0 };
      return [];
    }

    const base = this.paraBase(pPr, markRp, env, P);
    const results = [];
    P.segs.forEach((seg, i) => {
      const first = i === 0;
      const last = i === P.segs.length - 1;
      const markSpan = last ? `${this.runOpen(markRp, env, ' mk')}>\u200b</span>` : '';
      const r = {
        type: 'p',
        ...base,
        inner: seg.html + markSpan,
        before: first ? base.before : 0,
        after: last ? base.after : 0,
        pageBreakBefore: first ? !!pPr.pageBreakBefore : seg.brk === 'page',
        columnBreakBefore: !first && seg.brk === 'column',
        text: seg.text,
        anchors: seg.anchors,
        fns: seg.fns,
        outline: first ? base.outline : null,
      };
      if (!first) r.style = r.style.replace(/text-indent:[^;]*;?/, '');
      // A page break ending a paragraph keeps its mark on this page; the next block starts the new page
      if (!last || !seg.html.trim() || !P.segs[i + 1]) results.push(r);
      else results.push(r);
    });
    // Breaks at the very end of the paragraph: drop the empty trailing piece but keep the break
    if (results.length > 1) {
      const lastSeg = P.segs[P.segs.length - 1];
      if (!lastSeg.visible && !lastSeg.anchors.length) {
        const brk = lastSeg.brk;
        results.pop();
        const prev = results[results.length - 1];
        // Keep what the empty piece carried (comment references, bookmarks)
        prev.inner += `${lastSeg.html}${this.runOpen(markRp, env, ' mk')}>\u200b</span>`;
        prev.after = base.after;
        prev.breakAfter = brk;
      }
    }
    for (let i = 0; i < results.length; i++) {
      if (results[i].breakAfter) {
        // Express "break after" as "break before" of whatever comes next (handled by the caller order)
        this.pendingBreak = results[i].breakAfter;
      }
    }
    if (this.pendingBreakFrom && results.length) {
      const brk = this.pendingBreakFrom;
      this.pendingBreakFrom = null;
      if (brk === 'page') results[0].pageBreakBefore = true;
      else results[0].columnBreakBefore = true;
    }
    if (this.pendingBreak) {
      this.pendingBreakFrom = this.pendingBreak;
      this.pendingBreak = null;
    }
    return results;
  }

  paraBase(pPr, markRp, env, P) {
    const cls = ['p'];
    const st = [];
    const indL = pPr.indL || 0;
    const indR = pPr.indR || 0;
    const first = pPr.indFirst || 0;
    if (indL) st.push(`margin-left:${n(indL)}pt`);
    if (indR) st.push(`margin-right:${n(indR)}pt`);
    if (first) st.push(`text-indent:${n(first)}pt`);
    const jc = pPr.jc || 'left';
    const bidi = !!pPr.bidi;
    if (jc === 'center') st.push('text-align:center');
    else if (jc === 'right') st.push(`text-align:${bidi ? 'left' : 'right'}`);
    // Word fits a justified line that overflows by a hair (it compresses spaces slightly)
    else if (jc === 'both') st.push('text-align:justify;word-spacing:-0.1pt');
    else if (jc === 'distribute') st.push('text-align:justify;text-align-last:justify');
    else if (bidi) st.push('text-align:right');
    const rule = pPr.lineRule || 'auto';
    if (pPr.line !== undefined && rule === 'exact') {
      cls.push('lx');
      st.push(`--lxe:${n(Math.abs(pPr.line) / 20)}pt`);
    } else if (pPr.line !== undefined && rule === 'atLeast') {
      cls.push('ll');
      st.push(`--lmin:${n(pPr.line / 20)}pt`);
    } else if (pPr.line !== undefined && pPr.line !== 240) {
      // Word puts the extra space of multiple line spacing below the text: .lm lifts the lines (see viewer.css)
      cls.push('lm', this.fontCls(markRp.font, markRp.fontEA));
      st.push(`--lm:${n(pPr.line / 240)};--msz:${n(markRp.sz || 10)}pt`);
    }
    // Paragraph borders and shading
    const b = pPr.pBdr;
    let hasBorder = false;
    if (b) {
      for (const side of ['top', 'left', 'bottom', 'right']) {
        const bd = b[side];
        if (bd && !bd.none) {
          hasBorder = true;
          st.push(`border-${side}:${borderCss(bd)};padding-${side}:${n(bd.space)}pt`);
        }
      }
    }
    if (pPr.shd) st.push(`background-color:${pPr.shd}`);
    if (hasBorder && (b.left || b.right)) {
      // Word draws side borders outside the text: keep the text where it would be without them
      const l = b.left && !b.left.none ? b.left.space + b.left.w : 0;
      const r = b.right && !b.right.none ? b.right.space + b.right.w : 0;
      if (l) st.push(`margin-left:${n(indL - l)}pt`);
      if (r) st.push(`margin-right:${n(indR - r)}pt`);
    }
    if (P.changed) cls.push('chg');
    let attrs = '';
    const tabs = (pPr.tabs || []).filter((t) => t.val !== 'clear');
    if (tabs.length) attrs += ` data-t="${tabs.map((t) => `${t.val[0] === 'n' ? 'l' : t.val[0]}${n(t.pos)}${LEADERS[t.leader] || ''}`).join(' ')}"`;
    if (indL || first) attrs += ` data-il="${n(indL)}"`;
    if (bidi) attrs += ' dir="rtl"';
    const before = pPr.beforeAuto ? 14 : pPr.before || 0;
    const after = pPr.afterAuto ? 14 : pPr.after || 0;
    return {
      cls: cls.join(' '),
      style: st.join(';'),
      attrs,
      before,
      after,
      beforeAuto: !!pPr.beforeAuto,
      afterAuto: !!pPr.afterAuto,
      contextual: !!pPr.contextualSpacing,
      styleId: pPr.styleId,
      keepNext: !!pPr.keepNext,
      keepLines: !!pPr.keepLines,
      widow: pPr.widowControl !== false,
      outline: pPr.outlineLvl !== undefined && pPr.outlineLvl !== null ? pPr.outlineLvl : null,
    };
  }

  finishP(r, inFlow) {
    let style = r.style || '';
    if (inFlow) {
      const m = [];
      if (r.before) m.push(`margin-top:${n(r.before)}pt`);
      if (r.after) m.push(`margin-bottom:${n(r.after)}pt`);
      if (m.length) style = style ? `${style};${m.join(';')}` : m.join(';');
    }
    return `<div class="${r.cls}"${style ? ` style="${style}"` : ''}${r.attrs}>${r.inner}</div>`;
  }

  // ---------- Notes and comments ----------

  footnoteRef(id, kind) {
    const notes = this.notes[kind];
    const node = notes.map.get(id);
    if (!node) return null;
    const num = kind === 'footnote' ? ++this.fnSeq : ++this.enSeq;
    const label = formatNumber(num, kind === 'footnote' ? this.settings.fnFmt : this.settings.enFmt);
    this.currentNoteLabel = label;
    const html = this.withPart(notes.path, () => this.flow(node.children, { container: 'fn', colW: 400 }));
    if (kind === 'footnote') this.footnotes[num] = html;
    else this.endnotes.push({ n: label, html });
    return { num, label };
  }

  commentFor(id) {
    if (this.comments.some((c) => c.id === id)) return;
    const xml = this.commentsPath ? getXmlPart(this.files, this.commentsPath) : null;
    const node = xml ? xml.childrenOf('comment').find((c) => c.attr('id') === id) : null;
    if (!node) return;
    const html = this.withPart(this.commentsPath, () => this.flow(node.children, { container: 'cmt', colW: 220 }));
    this.comments.push({ id, author: node.attr('author', ''), initials: node.attr('initials', ''), date: node.attr('date', ''), html });
  }

  // ---------- Tables ----------

  table(tbl, env) {
    const th = this.th;
    const direct = parseTblPr(tbl.child('tblPr'), th);
    const ts = this.st.table(direct.style);
    const tp = mergeTbl(mergeTbl({}, ts.tblPr), direct);
    const look = tp.look || { firstRow: true, lastRow: false, firstCol: true, lastCol: false, noHBand: false, noVBand: true };
    const grid = (tbl.child('tblGrid')?.childrenOf('gridCol') || []).map((g) => twPt(g.attr('w')) || 0);
    const rows = flatten(tbl, 'tr').map((tr) => {
      const trp = mergeTbl(mergeTbl({}, ts.trPr), parseTrPr(tr.child('trPr')));
      const exc = tr.child('tblPrEx') ? parseTblPr(tr.child('tblPrEx'), th) : null;
      let col = trp.gridBefore || 0;
      const cells = flatten(tr, 'tc').map((tc) => {
        const tcp = parseTcPr(tc.child('tcPr'), th);
        const span = Math.max(1, tcp.span || 1);
        const c = { tc, tcp, col, span, rowspan: 1, skip: false };
        col += span;
        return c;
      });
      return { tr, trp, exc, cells, endCol: col + (trp.gridAfter || 0) };
    });
    if (!rows.length) return '';
    const ncols = Math.max(grid.length, ...rows.map((r) => r.endCol));
    // Columns missing from the grid: take the cells' preferred widths, else share what is left
    for (let c = 0; c < ncols; c++) {
      if (grid[c]) continue;
      let w = 0;
      for (const r of rows) {
        const cell = r.cells.find((x) => x.col === c && x.span === 1);
        if (cell && cell.tcp.w && cell.tcp.w.type === 'dxa') w = Math.max(w, cell.tcp.w.v);
      }
      grid[c] = w || Math.max(20, (env.colW || 450) / ncols);
    }
    // Vertical merges
    for (let r = 0; r < rows.length; r++) {
      for (const cell of rows[r].cells) {
        if (cell.tcp.vMerge !== 'restart') continue;
        let k = r + 1;
        while (k < rows.length) {
          const below = rows[k].cells.find((x) => x.col === cell.col);
          if (!below || below.tcp.vMerge !== 'continue') break;
          below.skip = true;
          k++;
        }
        cell.rowspan = k - r;
      }
    }
    const nRows = rows.length;
    const rowBand = tp.rowBand || 1;
    const colBand = tp.colBand || 1;
    const baseBorders = tp.borders || {};
    const defaultMar = { top: 0, bottom: 0, left: 5.4, right: 5.4 };
    const tableMar = { ...defaultMar, ...(tp.cellMar || {}) };
    const totalW = grid.reduce((a, b) => a + b, 0);

    const PRIORITY = ['band1Vert', 'band2Vert', 'band1Horz', 'band2Horz', 'firstCol', 'lastCol', 'firstRow', 'lastRow', 'neCell', 'nwCell', 'seCell', 'swCell'];
    const ROWKIND = new Set(['band1Horz', 'band2Horz', 'firstRow', 'lastRow']);

    let html = '';
    const tStyle = [`width:${n(totalW)}pt`];
    if (tp.jc === 'center') tStyle.push('margin-left:auto;margin-right:auto');
    else if (tp.jc === 'right') tStyle.push('margin-left:auto');
    else if (tp.ind) tStyle.push(`margin-left:${n(tp.ind)}pt`);
    if (tp.cellSpacing) tStyle.push(`border-collapse:separate;border-spacing:${n(tp.cellSpacing * 2)}pt`);
    html += `<table class="tbl" style="${tStyle.join(';')}"><colgroup>${grid.map((w) => `<col style="width:${n(w)}pt">`).join('')}</colgroup>`;

    // Rows that a vertically merged cell crosses cannot be split after
    const noBreakAfter = new Array(nRows).fill(false);
    rows.forEach((row, r) => {
      for (const c of row.cells) if (!c.skip && c.rowspan > 1) for (let k = r; k < r + c.rowspan - 1; k++) noBreakAfter[k] = true;
    });

    let headerRun = true;
    rows.forEach((row, r) => {
      const isFirstRow = r === 0;
      const isLastRow = r === nRows - 1;
      const header = headerRun && !!row.trp.header;
      if (!row.trp.header) headerRun = false;
      const trCls = [];
      if (header) trCls.push('hdr');
      const trAttrs = [];
      if (row.trp.cantSplit) trAttrs.push('data-cs="1"');
      if (noBreakAfter[r]) trAttrs.push('data-nb="1"');
      const trStyle = row.trp.h ? ` style="height:${n(row.trp.h)}pt"` : '';
      html += `<tr${trCls.length ? ` class="${trCls.join(' ')}"` : ''}${trAttrs.length ? ` ${trAttrs.join(' ')}` : ''}${trStyle}>`;
      if (row.trp.gridBefore) html += `<td class="gb" colspan="${row.trp.gridBefore}"></td>`;
      const lastCellIdx = row.cells.length - 1;
      row.cells.forEach((cell, ci) => {
        if (cell.skip) return;
        const cEnd = cell.col + cell.span - 1;
        const rEnd = r + cell.rowspan - 1;
        const fRow = look.firstRow && isFirstRow;
        const lRow = look.lastRow && rEnd === nRows - 1;
        const fCol = look.firstCol && cell.col === 0;
        const lCol = look.lastCol && cEnd === ncols - 1;
        const names = new Set();
        if (!look.noVBand && !fCol && !lCol) names.add(Math.floor((cell.col - (look.firstCol ? 1 : 0)) / colBand) % 2 === 0 ? 'band1Vert' : 'band2Vert');
        if (!look.noHBand && !(look.firstRow && isFirstRow) && !(look.lastRow && isLastRow)) names.add(Math.floor((r - (look.firstRow ? 1 : 0)) / rowBand) % 2 === 0 ? 'band1Horz' : 'band2Horz');
        if (fCol) names.add('firstCol');
        if (lCol) names.add('lastCol');
        if (fRow) names.add('firstRow');
        if (lRow) names.add('lastRow');
        if (fRow && lCol) names.add('neCell');
        if (fRow && fCol) names.add('nwCell');
        if (lRow && lCol) names.add('seCell');
        if (lRow && fCol) names.add('swCell');
        const conds = PRIORITY.filter((x) => names.has(x) && ts.cond[x]).map((x) => ({ name: x, c: ts.cond[x] }));

        // Properties: whole table -> conditional formats -> row exceptions -> cell
        const tcp = mergeTbl({}, ts.tcPr);
        const pLayer = mergeP({}, ts.pPr);
        const rLayer = mergeInto({}, ts.rPr);
        let shd = tp.shd !== undefined ? tp.shd : undefined;
        if (ts.tcPr.shd !== undefined) shd = ts.tcPr.shd;
        for (const { c } of conds) {
          const t = { ...c.tcPr };
          delete t.borders;
          mergeTbl(tcp, t);
          if (c.tcPr.shd !== undefined) shd = c.tcPr.shd;
          mergeP(pLayer, c.pPr);
          mergeInto(rLayer, c.rPr);
        }
        if (row.exc && row.exc.shd !== undefined) shd = row.exc.shd;
        mergeTbl(tcp, cell.tcp);
        if (cell.tcp.shd !== undefined) shd = cell.tcp.shd;

        // Borders
        const tb = { ...baseBorders, ...((row.exc && row.exc.borders) || {}) };
        const edgeTop = r === 0;
        const edgeBottom = rEnd === nRows - 1;
        const edgeLeft = ci === 0 && !row.trp.gridBefore;
        const edgeRight = ci === lastCellIdx && !row.trp.gridAfter;
        const bd = {
          top: edgeTop ? tb.top : tb.insideH,
          bottom: edgeBottom ? tb.bottom : tb.insideH,
          left: edgeLeft ? tb.left : tb.insideV,
          right: edgeRight ? tb.right : tb.insideV,
        };
        for (const { name, c } of conds) {
          const b = c.tcPr.borders;
          if (!b) continue;
          const rowKind = ROWKIND.has(name);
          const corner = /Cell$/.test(name);
          if (rowKind || corner) {
            if (b.top) bd.top = b.top;
            else if (!edgeTop && b.insideH) bd.top = b.insideH;
            if (b.bottom) bd.bottom = b.bottom;
            else if (!edgeBottom && b.insideH) bd.bottom = b.insideH;
            if (edgeLeft || corner) {
              if (b.left) bd.left = b.left;
            } else if (b.insideV) bd.left = b.insideV;
            if (edgeRight || corner) {
              if (b.right) bd.right = b.right;
            } else if (b.insideV) bd.right = b.insideV;
          } else {
            if (b.left) bd.left = b.left;
            else if (!edgeLeft && b.insideV) bd.left = b.insideV;
            if (b.right) bd.right = b.right;
            else if (!edgeRight && b.insideV) bd.right = b.insideV;
            if (edgeTop) {
              if (b.top) bd.top = b.top;
            } else if (b.insideH) bd.top = b.insideH;
            if (edgeBottom) {
              if (b.bottom) bd.bottom = b.bottom;
            } else if (b.insideH) bd.bottom = b.insideH;
          }
        }
        if (cell.tcp.borders) {
          for (const side of ['top', 'bottom', 'left', 'right']) if (cell.tcp.borders[side]) bd[side] = cell.tcp.borders[side];
        }

        const mar = { ...tableMar, ...((row.exc && row.exc.cellMar) || {}), ...(tcp.mar || {}) };
        const st = [];
        for (const side of ['top', 'right', 'bottom', 'left']) {
          const b = bd[side];
          st.push(`border-${side}:${b && !b.none ? borderCss(b) : 'none'}`);
        }
        st.push(`padding:${n(mar.top)}pt ${n(mar.right)}pt ${n(mar.bottom)}pt ${n(mar.left)}pt`);
        if (shd) st.push(`background-color:${shd}`);
        const va = tcp.vAlign === 'center' ? 'middle' : tcp.vAlign === 'bottom' ? 'bottom' : 'top';
        if (va !== 'top') st.push(`vertical-align:${va}`);
        let cellW = 0;
        for (let k = cell.col; k <= cEnd; k++) cellW += grid[k] || 0;
        const cellEnv = {
          container: 'cell',
          tbl: { pPr: pLayer, rPr: rLayer },
          autoColor: shd && luminance(shd) < 0.45 ? '#FFFFFF' : env.autoColor,
          colW: Math.max(10, cellW - mar.left - mar.right),
        };
        let content = this.flow(cell.tc.children, cellEnv);
        if (row.trp.hRule === 'exact' && row.trp.h) content = `<div style="max-height:${n(Math.max(0, row.trp.h - mar.top - mar.bottom))}pt;overflow:hidden">${content}</div>`;
        if (tcp.textDir === 'btLr' || tcp.textDir === 'tbRl' || tcp.textDir === 'tbRlV' || tcp.textDir === 'btLrV') {
          content = `<div class="vt${/^btLr/.test(tcp.textDir) ? ' bt' : ''}">${content}</div>`;
        }
        const span = `${cell.span > 1 ? ` colspan="${cell.span}"` : ''}${cell.rowspan > 1 ? ` rowspan="${cell.rowspan}"` : ''}`;
        html += `<td${span} style="${st.join(';')}">${content}</td>`;
      });
      if (row.trp.gridAfter) html += `<td class="gb" colspan="${row.trp.gridAfter}"></td>`;
      html += '</tr>';
    });
    html += '</table>';
    return html;
  }

  // ---------- Drawings ----------

  /** DrawingML (w:drawing) -> inline HTML, or a float / page-positioned anchor. */
  drawing(node, env, P) {
    const box = node.child('inline') || node.child('anchor');
    if (!box) return;
    const docPr = box.child('docPr');
    if (docPr && onOff(docPr, 'hidden') && docPr.attr('hidden') !== undefined) return;
    const ext = box.child('extent');
    const w = emuPt(ext?.attr('cx')) || 0;
    const h = emuPt(ext?.attr('cy')) || 0;
    const ee = box.child('effectExtent');
    const eff = { l: emuPt(ee?.attr('l')) || 0, t: emuPt(ee?.attr('t')) || 0, r: emuPt(ee?.attr('r')) || 0, b: emuPt(ee?.attr('b')) || 0 };
    const gd = box.child('graphic')?.child('graphicData');
    const content = gd ? this.graphicContent(gd, w, h, env) : '';
    if (!content) return;
    const title = docPr && (docPr.attr('descr') || docPr.attr('title')) ? ` title="${esc(docPr.attr('descr') || docPr.attr('title'))}"` : '';
    const link = docPr?.child('hlinkClick');
    const linkRel = link ? this.part.rels.get(link.attr('r:id') || link.attr('id')) : null;
    const wrapLink = (h0) => (linkRel && linkRel.external ? `<a class="lnk" data-href="${esc(linkRel.target)}">${h0}</a>` : h0);
    if (box.local === 'inline') {
      const m = eff.l || eff.t || eff.r || eff.b ? `;margin:${n(eff.t)}pt ${n(eff.r)}pt ${n(eff.b)}pt ${n(eff.l)}pt` : '';
      P.addRaw(wrapLink(`<span class="drw" style="width:${n(w)}pt;height:${n(h)}pt${m}"${title}>${content}</span>`), true);
      return;
    }
    const spec = this.anchorSpec(box, w, h);
    spec.html = wrapLink(`<span class="drw" style="width:${n(w)}pt;height:${n(h)}pt"${title}>${content}</span>`);
    this.placeAnchor(spec, env, P);
  }

  anchorSpec(box, w, h) {
    const pos = (tag) => {
      const p = box.child(tag);
      if (!p) return { rel: tag === 'positionH' ? 'column' : 'paragraph', off: 0 };
      const align = p.child('align')?.text?.trim();
      const off = p.child('posOffset');
      const pct = p.child('pctPosHOffset') || p.child('pctPosVOffset');
      return { rel: p.attr('relativeFrom', 'column'), align: align || undefined, off: off ? emuPt(off.text.trim()) || 0 : 0, pct: pct ? Number(pct.text) / 1000 : undefined };
    };
    let posH = pos('positionH');
    let posV = pos('positionV');
    if (box.attr('simplePos') === '1') {
      const sp = box.child('simplePos');
      posH = { rel: 'page', off: emuPt(sp?.attr('x')) || 0 };
      posV = { rel: 'page', off: emuPt(sp?.attr('y')) || 0 };
    }
    const wrapNode = box.children.find((c) => /^wrap/.test(c.local));
    return {
      w,
      h,
      posH,
      posV,
      wrap: wrapNode ? wrapNode.local.slice(4).toLowerCase() : 'none',
      behind: box.attr('behindDoc') === '1',
      z: Number(box.attr('relativeHeight', 0)) || 0,
      dist: { t: emuPt(box.attr('distT')) || 0, b: emuPt(box.attr('distB')) || 0, l: emuPt(box.attr('distL')) || 0, r: emuPt(box.attr('distR')) || 0 },
    };
  }

  /**
   * Floating objects. Wrapped ones near their paragraph become CSS floats (text flows around them and the
   * paginator sees their height); the rest are positioned on the page by the webview.
   */
  placeAnchor(spec, env, P) {
    const { w, h, posH, posV, wrap, dist } = spec;
    const wrapping = wrap === 'square' || wrap === 'tight' || wrap === 'through' || wrap === 'topandbottom';
    const vOff = posV.rel === 'paragraph' || posV.rel === 'line' ? posV.off : null;
    const sec = this.sections[Math.min(this.secIndex, this.sections.length - 1)];
    const colW = env.colW || sec.colW;
    let x = null;
    if (posH.align) {
      if (posH.rel === 'page') x = posH.align === 'left' ? -sec.mar.l : posH.align === 'right' ? sec.pgW - sec.mar.l - w : (sec.pgW - w) / 2 - sec.mar.l;
      else x = posH.align === 'left' || posH.align === 'inside' ? 0 : posH.align === 'right' || posH.align === 'outside' ? colW - w : (colW - w) / 2;
    } else if (posH.pct === undefined) {
      if (posH.rel === 'page' || posH.rel === 'leftMargin') x = posH.off - (env.container === 'body' ? sec.mar.l : 0);
      else if (posH.rel === 'rightMargin') x = colW + posH.off;
      else x = posH.off;
    }
    if (wrapping && vOff !== null && vOff >= -1 && x !== null && env.container !== 'hdr') {
      const top = Math.max(0, vOff);
      if (wrap === 'topandbottom') {
        P.addRaw(`<span class="anc-tb" style="margin-left:${n(Math.max(0, x))}pt;margin-top:${n(top + dist.t)}pt;margin-bottom:${n(dist.b)}pt;width:${n(w)}pt;height:${n(h)}pt">${spec.html}</span>`, true);
        return;
      }
      const left = x + w / 2 <= colW / 2;
      const style = left
        ? `float:left;margin:${n(top)}pt ${n(dist.r)}pt ${n(dist.b)}pt ${n(Math.max(-60, x))}pt`
        : `float:right;margin:${n(top)}pt ${n(Math.max(-60, colW - x - w))}pt ${n(dist.b)}pt ${n(dist.l)}pt`;
      P.addRaw(`<span class="anc-fl" style="${style};width:${n(w)}pt;height:${n(h)}pt">${spec.html}</span>`, true);
      return;
    }
    const id = this.anchors.length;
    this.anchors.push({ id, html: spec.html, w: n(w), h: n(h), posH, posV, behind: spec.behind, z: spec.z });
    P.addRaw(`<span class="anc" data-a="${id}"></span>`, true);
    P.anchors.push(id);
  }

  graphicContent(gd, w, h, env) {
    const idPrefix = `g${++this.idSeq}`;
    const dctx = this.part.dctx;
    const first = gd.children.find((c) => !/Pr$/.test(c.local));
    if (!first) return '';
    try {
      switch (first.local) {
        case 'pic':
          return renderDrawingObject(first, dctx, w, h, idPrefix);
        case 'wsp': {
          const sp = this.wspToSp(first, w, h);
          const svg = renderDrawingObject(sp, dctx, w, h, idPrefix);
          return svg + this.wspText(first, { x: 0, y: 0, w, h }, env);
        }
        case 'wgp':
        case 'grpSp': {
          const grp = this.wgpToGrp(first, w, h);
          const svg = renderDrawingObject(grp, dctx, w, h, idPrefix);
          return svg + this.groupTexts(first, { x: 0, y: 0, w, h }, env);
        }
        case 'wpc': {
          // Drawing canvas: its shapes are laid out like a group filling the canvas
          const children = first.children.filter((c) => /^(wsp|pic|wgp|grpSp|graphicFrame)$/.test(c.local));
          const fake = new XmlNode('wpg:wgp', {}, [new XmlNode('wpg:grpSpPr', {}, [this.xfrmNode(0, 0, w, h, true)]), ...children], '');
          const grp = this.wgpToGrp(fake, w, h);
          return renderDrawingObject(grp, dctx, w, h, idPrefix) + this.groupTexts(fake, { x: 0, y: 0, w, h }, env);
        }
        case 'chart': {
          const frame = new XmlNode('graphicFrame', {}, [new XmlNode('a:graphic', {}, [gd], '')], '');
          return renderDrawingObject(frame, dctx, w, h, idPrefix);
        }
        default: {
          // SmartArt and other content: use a fallback picture if one is embedded
          const pic = gd.find('pic');
          return pic ? renderDrawingObject(pic, dctx, w, h, idPrefix) : '';
        }
      }
    } catch (err) {
      this.warnings.push(`drawing: ${err && err.message ? err.message : err}`);
      return '';
    }
  }

  xfrmNode(x, y, w, h, withChild) {
    const E = (v) => String(Math.round(v * 12700));
    const kids = [new XmlNode('a:off', { x: E(x), y: E(y) }, [], ''), new XmlNode('a:ext', { cx: E(w), cy: E(h) }, [], '')];
    if (withChild) kids.push(new XmlNode('a:chOff', { x: '0', y: '0' }, [], ''), new XmlNode('a:chExt', { cx: E(w), cy: E(h) }, [], ''));
    return new XmlNode('a:xfrm', {}, kids, '');
  }

  wspToSp(wsp, w, h) {
    let spPr = wsp.child('spPr');
    if (!spPr) spPr = new XmlNode('wps:spPr', {}, [], '');
    if (!spPr.child('xfrm')?.child('ext')) spPr = new XmlNode('wps:spPr', {}, [this.xfrmNode(0, 0, w, h), ...spPr.children.filter((c) => c.local !== 'xfrm')], '');
    const kids = [spPr];
    const style = wsp.child('style');
    if (style) kids.push(style);
    const isCxn = !!wsp.child('cNvCnPr');
    return new XmlNode(isCxn ? 'p:cxnSp' : 'p:sp', {}, kids, '');
  }

  wgpToGrp(wgp) {
    const kids = [];
    for (const c of wgp.children) {
      if (c.local === 'grpSpPr') kids.push(c);
      else if (c.local === 'wsp') {
        const x = parseXfrm(c.child('spPr')?.child('xfrm'));
        kids.push(this.wspToSp(c, x ? x.w : 0, x ? x.h : 0));
      } else if (c.local === 'grpSp' || c.local === 'wgp') kids.push(this.wgpToGrp(c));
      else if (c.local === 'pic' || c.local === 'graphicFrame') kids.push(c);
    }
    return new XmlNode('p:grpSp', {}, kids, '');
  }

  /** Text of a Word shape (wps:txbx) as HTML laid over the shape's rectangle (points, relative to the drawing). */
  wspText(wsp, rect, env) {
    const content = wsp.child('txbx')?.child('txbxContent');
    if (!content) return '';
    const bp = wsp.child('bodyPr');
    const ins = (a, d) => {
      const v = bp?.attr(a);
      return v === undefined ? d : emuPt(v) || 0;
    };
    const l = ins('lIns', 7.2);
    const t = ins('tIns', 3.6);
    const r = ins('rIns', 7.2);
    const b = ins('bIns', 3.6);
    const anchor = bp?.attr('anchor', 't') || 't';
    const justify = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';
    // Text colour from the shape style's font reference (e.g. white text on a filled shape)
    const fontRef = wsp.child('style')?.child('fontRef');
    let color = null;
    if (fontRef) {
      const c = fontRef.children[0];
      if (c && c.local === 'srgbClr') color = `#${c.attr('val')}`;
      else if (c && c.local === 'schemeClr') {
        const map = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
        const key = map[c.attr('val')] || c.attr('val');
        const hex = this.th.colors[key];
        if (hex) color = `#${hex}`;
      }
    }
    const x = parseXfrm(wsp.child('spPr')?.child('xfrm'));
    const rot = x && x.rot ? `;transform:rotate(${n(x.rot)}deg)` : '';
    const vert = bp?.attr('vert');
    const wm = vert === 'vert' || vert === 'eaVert' ? ';writing-mode:vertical-rl' : vert === 'vert270' ? ';writing-mode:vertical-rl;transform:rotate(180deg)' : '';
    const innerW = Math.max(4, rect.w - l - r);
    const html = this.nested(() => this.flow(content.children, { container: 'txbx', colW: innerW, autoColor: color || env.autoColor }));
    return `<div class="txbx" style="left:${n(rect.x)}pt;top:${n(rect.y)}pt;width:${n(rect.w)}pt;height:${n(rect.h)}pt;padding:${n(t)}pt ${n(r)}pt ${n(b)}pt ${n(l)}pt;justify-content:${justify}${rot}${wm}">${html}</div>`;
  }

  groupTexts(grp, rect, env) {
    const gx = parseXfrm(grp.child('grpSpPr')?.child('xfrm'));
    const chW = gx && gx.chW ? gx.chW : rect.w || 1;
    const chH = gx && gx.chH ? gx.chH : rect.h || 1;
    const sx = rect.w / chW;
    const sy = rect.h / chH;
    const map = (x) => ({ x: rect.x + (x.x - (gx ? gx.chX : 0)) * sx, y: rect.y + (x.y - (gx ? gx.chY : 0)) * sy, w: x.w * sx, h: x.h * sy });
    let out = '';
    for (const c of grp.children) {
      if (c.local === 'wsp') {
        const x = parseXfrm(c.child('spPr')?.child('xfrm'));
        if (x) out += this.wspText(c, map(x), env);
      } else if (c.local === 'grpSp' || c.local === 'wgp') {
        const x = parseXfrm(c.child('grpSpPr')?.child('xfrm'));
        if (x) out += this.groupTexts(c, map(x), env);
      }
    }
    return out;
  }

  // ---------- VML (legacy pictures, text boxes, watermarks) ----------

  vml(node, env, P) {
    for (const c of node.children) {
      if (c.local === 'shapetype' || c.local === 'OLEObject' || c.local === 'control') continue;
      if (!/^(shape|rect|roundrect|oval|line|image|group|polyline)$/.test(c.local)) continue;
      const style = parseStyleAttr(c.attr('style'));
      if (style.visibility === 'hidden') continue;
      const w = cssLen(style.width) || 0;
      const h = cssLen(style.height) || 0;
      if (!w && !h && !c.child('textbox')) continue;
      const content = this.vmlContent(c, w, h, style, env);
      if (!content) continue;
      const rot = Number(style.rotation) || 0;
      const box = `<span class="drw" style="width:${n(w)}pt;height:${n(h)}pt${rot ? `;transform:rotate(${rot}deg)` : ''}">${content}</span>`;
      if (style.position === 'absolute') {
        const relH = { text: 'column', margin: 'margin', page: 'page', char: 'character' }[style['mso-position-horizontal-relative'] || 'text'] || 'column';
        const relV = { text: 'paragraph', margin: 'margin', page: 'page', line: 'line' }[style['mso-position-vertical-relative'] || 'text'] || 'paragraph';
        const alH = style['mso-position-horizontal'];
        const alV = style['mso-position-vertical'];
        const spec = {
          w,
          h,
          posH: { rel: relH, align: alH && alH !== 'absolute' ? alH : undefined, off: cssLen(style['margin-left']) || cssLen(style.left) || 0 },
          posV: { rel: relV, align: alV && alV !== 'absolute' ? alV : undefined, off: cssLen(style['margin-top']) || cssLen(style.top) || 0 },
          wrap: c.child('wrap')?.attr('type') === 'topAndBottom' ? 'topandbottom' : c.child('wrap') ? 'square' : 'none',
          behind: Number(style['z-index']) < 0,
          z: Number(style['z-index']) || 0,
          dist: { t: 0, b: 0, l: 9, r: 9 },
          html: box,
        };
        this.placeAnchor(spec, env, P);
      } else P.addRaw(box, true);
    }
  }

  vmlContent(c, w, h, style, env) {
    const fillOn = c.attr('filled') !== 'f' && c.attr('filled') !== 'false';
    const strokeOn = c.attr('stroked') !== 'f' && c.attr('stroked') !== 'false';
    const fillNode = c.child('fill');
    const opacity = fillNode && fillNode.attr('opacity') ? parseFloat(fillNode.attr('opacity')) / (String(fillNode.attr('opacity')).endsWith('f') ? 65536 : 1) : 1;
    const fill = fillOn ? vmlColor(c.attr('fillcolor'), c.local === 'shape' && !c.attr('fillcolor') ? null : '#FFFFFF') : null;
    const stroke = strokeOn ? vmlColor(c.attr('strokecolor'), '#000000') : null;
    const sw = cssLen(c.attr('strokeweight')) || 0.75;
    let svg = '';
    const img = c.child('imagedata');
    const tp = c.child('textpath');
    if (img) {
      const rel = this.part.rels.get(img.attr('r:id') || img.attr('id') || img.attr('o:relid') || img.attr('relid'));
      const href = rel && !rel.external ? getMediaRef(this.part.dctx, rel.target) : null;
      if (href) svg = `<svg viewBox="0 0 ${n(w)} ${n(h)}" preserveAspectRatio="none" width="100%" height="100%"><image href="${href}" x="0" y="0" width="${n(w)}" height="${n(h)}" preserveAspectRatio="none"/></svg>`;
      else if (rel) svg = `<svg viewBox="0 0 ${n(w)} ${n(h)}" width="100%" height="100%"><rect width="100%" height="100%" fill="#f3f3f3" stroke="#ccc" stroke-dasharray="4 3"/></svg>`;
    } else if (tp) {
      const text = tp.attr('string') || '';
      const ts = parseStyleAttr(tp.attr('style'));
      const fam = (ts['font-family'] || 'Calibri').replace(/["&quot;]/g, '');
      const color = fill || '#C0C0C0';
      svg = `<svg viewBox="0 0 ${n(w)} ${n(h)}" preserveAspectRatio="none" width="100%" height="100%"><text x="0" y="${n(h * 0.8)}" textLength="${n(w)}" lengthAdjust="spacingAndGlyphs" font-family="'${esc(fam)}'" font-size="${n(h)}" fill="${color}" fill-opacity="${n(opacity)}"${ts['font-weight'] === 'bold' ? ' font-weight="bold"' : ''}>${esc(text)}</text></svg>`;
    } else if (fill || stroke) {
      const attrs = `fill="${fill || 'none'}"${fill && opacity < 1 ? ` fill-opacity="${n(opacity)}"` : ''} stroke="${stroke || 'none'}" stroke-width="${n(sw)}"`;
      let shape;
      if (c.local === 'oval') shape = `<ellipse cx="${n(w / 2)}" cy="${n(h / 2)}" rx="${n(w / 2)}" ry="${n(h / 2)}" ${attrs}/>`;
      else if (c.local === 'roundrect') shape = `<rect x="0" y="0" width="${n(w)}" height="${n(h)}" rx="${n(Math.min(w, h) * 0.1)}" ${attrs}/>`;
      else if (c.local === 'line') shape = `<line x1="0" y1="0" x2="${n(w)}" y2="${n(h)}" ${attrs}/>`;
      else shape = `<rect x="0" y="0" width="${n(w)}" height="${n(h)}" ${attrs}/>`;
      svg = `<svg viewBox="0 0 ${n(w)} ${n(h)}" preserveAspectRatio="none" width="100%" height="100%" overflow="visible">${shape}</svg>`;
    }
    const tb = c.child('textbox')?.child('txbxContent');
    let text = '';
    if (tb) {
      const inner = this.nested(() => this.flow(tb.children, { container: 'txbx', colW: Math.max(4, w - 14.4), autoColor: env.autoColor }));
      text = `<div class="txbx" style="left:0;top:0;width:${n(w)}pt;height:${n(h)}pt;padding:3.6pt 7.2pt">${inner}</div>`;
    }
    return svg + text;
  }
}

// ---------------------------------------------------------------------------

/** Builds one paragraph's inline HTML, split into pieces at page / column breaks. */
class ParaBuilder {
  constructor(R, env, baseRPr) {
    this.R = R;
    this.env = env;
    this.base = baseRPr;
    this.html = '';
    this.text = '';
    this.visible = false;
    this.anchors = [];
    this.fns = [];
    this.segs = [];
    this.open = []; // wrappers open across runs: { open: '<a ...>', close: '</a>' }
    this.changed = false;
    this.ins = 0;
    this.del = 0;
  }

  addRaw(html, visible) {
    this.html += html;
    if (visible) this.visible = true;
  }

  get shown() {
    return this.R.fld.every((f) => f.sep && !f.hide);
  }

  pushWrapper(open, close) {
    this.open.push({ open, close });
    this.html += open;
  }

  popWrapper() {
    const w = this.open.pop();
    if (w) this.html += w.close;
  }

  split(kind) {
    const closing = this.open
      .slice()
      .reverse()
      .map((w) => w.close)
      .join('');
    this.segs.push({ html: this.html + closing, text: this.text, visible: this.visible, anchors: this.anchors, fns: this.fns, brk: this.pendingBrk || null });
    this.pendingBrk = kind;
    this.html = this.open.map((w) => w.open).join('');
    this.text = '';
    this.visible = false;
    this.anchors = [];
    this.fns = [];
  }

  finish() {
    for (let i = this.open.length - 1; i >= 0; i--) this.html += this.open[i].close;
    this.open = [];
    this.segs.push({ html: this.html, text: this.text, visible: this.visible, anchors: this.anchors, fns: this.fns, brk: this.pendingBrk || null });
  }

  countText(t) {
    this.text += t;
    if (this.R.countWords) {
      const m = t.match(/\S+/g);
      if (m) this.R.words += m.length;
    }
  }

  inline(node) {
    const R = this.R;
    for (const c of node.children) {
      switch (c.local) {
        case 'pPr':
          break;
        case 'r':
          this.runNode(c);
          break;
        case 'hyperlink': {
          const rel = c.attr('r:id') || c.attr('id') ? R.part.rels.get(c.attr('r:id') || c.attr('id')) : null;
          const anchor = c.attr('anchor');
          const tip = c.attr('tooltip');
          let open = null;
          if (rel && rel.external) open = `<a class="lnk" data-href="${esc(rel.target)}${anchor ? `#${esc(anchor)}` : ''}"${tip ? ` title="${esc(tip)}"` : ''}>`;
          else if (anchor) open = `<a class="lnk" data-anchor="${esc(safeId(anchor))}"${tip ? ` title="${esc(tip)}"` : ''}>`;
          if (open) this.pushWrapper(open, '</a>');
          this.inline(c);
          if (open) this.popWrapper();
          break;
        }
        case 'fldSimple': {
          const instr = c.attr('instr', '');
          this.fieldBegin(null);
          R.fld[R.fld.length - 1].instr = instr;
          this.fieldSeparate();
          this.inline(c);
          this.fieldEnd();
          break;
        }
        case 'ins':
        case 'moveTo':
          this.ins++;
          this.changed = true;
          this.inline(c);
          this.ins--;
          break;
        case 'del':
        case 'moveFrom':
          this.del++;
          this.changed = true;
          this.inline(c);
          this.del--;
          break;
        case 'smartTag':
        case 'customXml':
        case 'dir':
        case 'bdo':
          this.inline(c);
          break;
        case 'sdt': {
          const content = c.child('sdtContent');
          if (content) this.inline(content);
          break;
        }
        case 'bookmarkStart': {
          const name = c.attr('name');
          if (name && name !== '_GoBack') this.html += `<a class="bm" id="bm-${esc(safeId(name))}"></a>`;
          break;
        }
        case 'commentRangeStart':
          R.activeComments.push(c.attr('id'));
          R.commentFor(c.attr('id'));
          break;
        case 'commentRangeEnd': {
          const i = R.activeComments.indexOf(c.attr('id'));
          if (i >= 0) R.activeComments.splice(i, 1);
          break;
        }
        case 'oMath':
          this.math(c, false);
          break;
        case 'oMathPara': {
          for (const m of c.childrenOf('oMath')) this.math(m, true);
          break;
        }
        case 'AlternateContent':
          this.inline({ children: resolveAC(c) });
          break;
        default:
          break;
      }
    }
  }

  math(m, display) {
    if (!this.shown) return;
    const R = this.R;
    const firstR = m.find('rPr');
    const rp = R.runProps(this.base, firstR && /^w\d*:/.test(firstR.tag) ? firstR : null);
    rp.font = 'Cambria Math';
    rp.i = false;
    const mathml = ommlToMathml(m, display);
    this.html += `${R.runOpen(rp, this.env, display ? ' omp' : ' om')}>${mathml}</span>`;
    this.visible = true;
    this.countText(` ${ommlText(m)} `);
  }

  // ---- complex fields ----

  fieldBegin(fldChar) {
    const ff = fldChar && fldChar.child('ffData');
    const frame = { instr: '', sep: false, hide: false, wrapper: false, checkbox: undefined };
    if (ff && ff.child('checkBox')) {
      const cb = ff.child('checkBox');
      const checked = cb.child('checked') || cb.child('default');
      frame.checkbox = checked ? onOff(checked) : false;
    }
    this.R.fld.push(frame);
  }

  fieldSeparate() {
    const R = this.R;
    const f = R.fld[R.fld.length - 1];
    if (!f || f.sep) return;
    const parentsShown = R.fld.slice(0, -1).every((x) => x.sep && !x.hide);
    f.sep = true;
    const instr = f.instr.trim();
    const type = (instr.split(/\s+/)[0] || '').toUpperCase();
    f.type = type;
    if (!parentsShown) return;
    if (type === 'HYPERLINK') {
      const url = /"([^"]*)"/.exec(instr);
      const loc = /\\l\s+"([^"]*)"/.exec(instr);
      if (loc) this.pushWrapper(`<a class="lnk" data-anchor="${esc(safeId(loc[1]))}">`, '</a>');
      else if (url) this.pushWrapper(`<a class="lnk" data-href="${esc(url[1])}">`, '</a>');
      else return;
      f.wrapper = true;
    } else if (type === 'PAGE' || type === 'NUMPAGES' || type === 'SECTIONPAGES' || type === 'PAGEREF') {
      const fmt = /\\\*\s*(\w+)/.exec(instr);
      const bm = type === 'PAGEREF' ? (instr.split(/\s+/)[1] || '').replace(/"/g, '') : '';
      this.pushWrapper(`<span class="fld" data-f="${type}"${fmt ? ` data-fmt="${esc(fmt[1])}"` : ''}${bm ? ` data-bm="${esc(safeId(bm))}"` : ''}>`, '</span>');
      f.wrapper = true;
    }
  }

  fieldEnd() {
    const R = this.R;
    const f = R.fld.pop();
    if (!f) return;
    if (!f.sep) {
      // No cached result: live fields still get a placeholder the webview fills in
      const type = (f.instr.trim().split(/\s+/)[0] || '').toUpperCase();
      if ((type === 'PAGE' || type === 'NUMPAGES' || type === 'SECTIONPAGES') && this.shown) {
        this.html += `${R.runOpen(this.lastRp || this.base, this.env)}><span class="fld" data-f="${type}"></span></span>`;
        this.visible = true;
      }
    }
    if (f.checkbox !== undefined && this.shown) {
      this.html += `${R.runOpen(this.lastRp || this.base, this.env)}>${f.checkbox ? '\u2612' : '\u2610'}</span>`;
      this.visible = true;
    }
    if (f.wrapper) {
      const idx = this.open.length - 1;
      if (idx >= 0) this.popWrapper();
    }
  }

  // ---- runs ----

  runNode(r) {
    const R = this.R;
    const env = this.env;
    const rp = R.runProps(this.base, r.child('rPr'));
    this.lastRp = rp;
    if (rp.vanish || rp.specVanish) {
      // Hidden text still drives fields
      for (const c of r.children) {
        if (c.local === 'fldChar') this.fldChar(c);
        else if (c.local === 'instrText' && R.fld.length && !R.fld[R.fld.length - 1].sep) R.fld[R.fld.length - 1].instr += c.text;
      }
      return;
    }
    let extra = '';
    if (this.ins) extra += ' ins';
    if (this.del) extra += ' del';
    let cmtAttr = '';
    if (R.activeComments.length) {
      extra += ' cm';
      cmtAttr = ` data-c="${esc(R.activeComments[R.activeComments.length - 1])}"`;
    }
    const open = `${R.runOpen(rp, env, extra)}${cmtAttr}>`;
    let buf = '';
    const flush = () => {
      if (buf) {
        this.html += open + buf + '</span>';
        buf = '';
      }
    };
    const shown = () => this.shown;
    for (const c of r.children) {
      switch (c.local) {
        case 't':
          if (shown() && c.text) {
            buf += esc(c.text);
            if (!this.del) {
              this.countText(c.text);
              this.visible = true;
            }
          }
          break;
        case 'delText':
          if (shown() && c.text) buf += esc(c.text);
          break;
        case 'instrText':
          if (R.fld.length && !R.fld[R.fld.length - 1].sep) R.fld[R.fld.length - 1].instr += c.text;
          break;
        case 'fldChar':
          flush();
          this.fldChar(c);
          break;
        case 'tab':
          if (shown()) {
            buf += '<span class="tab"></span>';
            this.text += '\t';
            this.visible = true;
          }
          break;
        case 'ptab':
          if (shown()) {
            buf += `<span class="tab" data-pa="${esc(c.attr('alignment', 'left'))}" data-pr="${esc(c.attr('relativeTo', 'margin'))}"${c.attr('leader') && c.attr('leader') !== 'none' ? ` data-pl="${LEADERS[c.attr('leader')] || ''}"` : ''}></span>`;
            this.visible = true;
          }
          break;
        case 'br': {
          if (!shown()) break;
          const type = c.attr('type', 'textWrapping');
          if (type === 'page' || type === 'column') {
            flush();
            if (!this.del) this.split(type);
          } else {
            const clear = c.attr('clear');
            buf += clear && clear !== 'none' ? '<br style="clear:both">' : '<br>';
            this.text += ' ';
          }
          break;
        }
        case 'cr':
          if (shown()) buf += '<br>';
          break;
        case 'noBreakHyphen':
          if (shown()) buf += '\u2011';
          break;
        case 'softHyphen':
          if (shown()) buf += '\u00ad';
          break;
        case 'sym': {
          if (!shown()) break;
          const font = c.attr('font');
          const code = parseInt(c.attr('char', '0'), 16);
          const ch = String.fromCharCode(code >= 0xf000 ? code : code + (font && /^(symbol|wingdings|webdings)/i.test(font) ? 0xf000 : 0));
          const m = mapSymbolChar(ch, font);
          buf += m.mapped ? esc(m.text) : `<span style="font-family:'${esc(font || '')}'">${esc(ch)}</span>`;
          this.visible = true;
          break;
        }
        case 'footnoteReference':
        case 'endnoteReference': {
          if (!shown()) break;
          const kind = c.local === 'footnoteReference' ? 'footnote' : 'endnote';
          if (c.attr('customMarkFollows') === '1' || c.attr('customMarkFollows') === 'true') break;
          flush();
          const ref = R.nested(() => R.footnoteRef(c.attr('id'), kind));
          if (ref) {
            this.html += `${open.replace('class="r ', `class="r ${kind === 'footnote' ? 'fnref' : 'enref'} `).replace(/>$/, ` data-fn="${ref.num}">`)}${esc(ref.label)}</span>`;
            if (kind === 'footnote') this.fns.push(ref.num);
            this.visible = true;
          }
          break;
        }
        case 'footnoteRef':
        case 'endnoteRef':
          if (shown()) buf += esc(R.currentNoteLabel || '');
          break;
        case 'commentReference': {
          flush();
          const id = c.attr('id');
          R.commentFor(id);
          this.html += `<span class="cref" data-c="${esc(id)}"></span>`;
          break;
        }
        case 'drawing':
          if (shown()) {
            flush();
            R.drawing(c, env, this);
          }
          break;
        case 'pict':
        case 'object':
          if (shown()) {
            flush();
            R.vml(c, env, this);
          }
          break;
        case 'AlternateContent': {
          if (!shown()) break;
          flush();
          const fake = { children: resolveAC(c), child: () => null };
          // Treat the chosen branch as the content of this run
          for (const alt of fake.children) {
            if (alt.local === 'drawing') R.drawing(alt, env, this);
            else if (alt.local === 'pict' || alt.local === 'object') R.vml(alt, env, this);
          }
          break;
        }
        case 'pgNum':
          if (shown()) buf += '<span class="fld" data-f="PAGE"></span>';
          break;
        case 'ruby': {
          if (!shown()) break;
          const base = c.child('rubyBase')?.findAll('t').map((t) => t.text).join('') || '';
          const rt = c.child('rt')?.findAll('t').map((t) => t.text).join('') || '';
          buf += `<ruby>${esc(base)}<rt>${esc(rt)}</rt></ruby>`;
          this.countText(base);
          this.visible = true;
          break;
        }
        default:
          break;
      }
    }
    flush();
  }

  fldChar(c) {
    const type = c.attr('fldCharType');
    if (type === 'begin') this.fieldBegin(c);
    else if (type === 'separate') this.fieldSeparate();
    else if (type === 'end') this.fieldEnd();
  }
}

module.exports = { DocxRenderSession };
