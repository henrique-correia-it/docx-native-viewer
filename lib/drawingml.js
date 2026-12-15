'use strict';

// Shared DrawingML engine (from PowerPoint Native Viewer): shapes, pictures, groups, charts, themes.

const fs = require('fs');
const path = require('path');
const { parseZip, parseXml } = require('./zip_xml');
const { createChartRenderer } = require('./chart_renderer');
const { cssString, getLocalFonts } = require('./fonts');

const EMU_PER_PT = 12700;

function emuToPt(v, fallback = 0) {
  if (v === undefined || v === null || v === '') return fallback;
  const n = Number(v);
  return Number.isFinite(n) ? n / EMU_PER_PT : fallback;
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}


function fmt(n) {
  if (!Number.isFinite(n)) return '0';
  const r = Math.round(n * 1000) / 1000;
  return String(r);
}

// ---------- Color & Modifier Helpers ----------

function hexToRgb(hex) {
  const clean = String(hex || '').replace(/^#/, '').trim();
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return { r: 0, g: 0, b: 0 };
  return {
    r: parseInt(clean.slice(0, 2), 16),
    g: parseInt(clean.slice(2, 4), 16),
    b: parseInt(clean.slice(4, 6), 16),
  };
}

function rgbToHex({ r, g, b }) {
  const clamp = (x) => Math.max(0, Math.min(255, Math.round(x)));
  return (
    '#' +
    [clamp(r), clamp(g), clamp(b)]
      .map((v) => v.toString(16).padStart(2, '0'))
      .join('')
  );
}

function rgbToHsl(r, g, b) {
  r /= 255;
  g /= 255;
  b /= 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r:
        h = (g - b) / d + (g < b ? 6 : 0);
        break;
      case g:
        h = (b - r) / d + 2;
        break;
      default:
        h = (r - g) / d + 4;
        break;
    }
    h /= 6;
  }
  return { h, s, l };
}

function hslToRgb(h, s, l) {
  const hue2rgb = (p, q, t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let r, g, b;
  if (s === 0) {
    r = g = b = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hue2rgb(p, q, h + 1 / 3);
    g = hue2rgb(p, q, h);
    b = hue2rgb(p, q, h - 1 / 3);
  }
  return { r: r * 255, g: g * 255, b: b * 255 };
}

function applyColorModifiers(baseHex, node) {
  let rgb = hexToRgb(baseHex);
  let alpha = 1;

  for (const mod of node.children) {
    const val = Number(mod.attr('val', 0)) / 100000;
    switch (mod.local) {
      case 'alpha':
        alpha = Math.max(0, Math.min(1, val));
        break;
      case 'lumMod': {
        const hsl = rgbToHsl(rgb.r, rgb.g, rgb.b);
        hsl.l = Math.max(0, Math.min(1, hsl.l * val));
        rgb = hslToRgb(hsl.h, hsl.s, hsl.l);
        break;
      }
      case 'lumOff': {
        const hsl = rgbToHsl(rgb.r, rgb.g, rgb.b);
        hsl.l = Math.max(0, Math.min(1, hsl.l + val));
        rgb = hslToRgb(hsl.h, hsl.s, hsl.l);
        break;
      }
      case 'satMod': {
        const hsl = rgbToHsl(rgb.r, rgb.g, rgb.b);
        hsl.s = Math.max(0, Math.min(1, hsl.s * val));
        rgb = hslToRgb(hsl.h, hsl.s, hsl.l);
        break;
      }
      case 'tint':
        rgb = {
          r: rgb.r * val + 255 * (1 - val),
          g: rgb.g * val + 255 * (1 - val),
          b: rgb.b * val + 255 * (1 - val),
        };
        break;
      case 'shade':
        rgb = {
          r: rgb.r * val,
          g: rgb.g * val,
          b: rgb.b * val,
        };
        break;
      default:
        break;
    }
  }

  return { hex: rgbToHex(rgb), alpha };
}

const PRST_COLORS = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  gray: '808080',
  grey: '808080',
  ltGray: 'D3D3D3',
  dkGray: 'A9A9A9',
  silver: 'C0C0C0',
};

function resolveColorNode(colorParent, ctx, phClrHex = null) {
  if (!colorParent) return null;
  for (const ch of colorParent.children) {
    let baseHex = null;
    switch (ch.local) {
      case 'srgbClr':
        baseHex = ch.attr('val');
        break;
      case 'schemeClr': {
        const key = ch.attr('val');
        if (key === 'phClr' && phClrHex) {
          baseHex = phClrHex;
        } else {
          const mapped = (ctx.clrMap && ctx.clrMap[key]) || key;
          baseHex = (ctx.themeColors && ctx.themeColors[mapped]) || '000000';
        }
        break;
      }
      case 'prstClr':
        baseHex = PRST_COLORS[ch.attr('val')] || '000000';
        break;
      case 'sysClr':
        baseHex = ch.attr('lastClr') || '000000';
        break;
      case 'scrgbClr': {
        const r = Math.round((Number(ch.attr('r', 0)) / 100000) * 255);
        const g = Math.round((Number(ch.attr('g', 0)) / 100000) * 255);
        const b = Math.round((Number(ch.attr('b', 0)) / 100000) * 255);
        baseHex = rgbToHex({ r, g, b }).slice(1);
        break;
      }
      default:
        break;
    }
    if (baseHex) {
      return applyColorModifiers(baseHex, ch);
    }
  }
  return null;
}

function colorToCss(c) {
  if (!c) return 'none';
  if (c.alpha >= 0.999) return c.hex;
  const { r, g, b } = hexToRgb(c.hex);
  return `rgba(${Math.round(r)},${Math.round(g)},${Math.round(b)},${fmt(c.alpha)})`;
}

// ---------- Path, Rel & Image Helpers ----------

function normalizeZipPath(p) {
  const parts = [];
  for (const seg of String(p || '').replace(/\\/g, '/').split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

function resolveRelTarget(partPath, target) {
  if (!target) return null;
  if (target.startsWith('/')) return normalizeZipPath(target.slice(1));
  const dir = path.posix.dirname(partPath);
  return normalizeZipPath(dir === '.' ? target : `${dir}/${target}`);
}

function getRelsPath(partPath) {
  const dir = path.posix.dirname(partPath);
  const base = path.posix.basename(partPath);
  return dir === '.' ? `_rels/${base}.rels` : `${dir}/_rels/${base}.rels`;
}

function cachedParse(files, kind, partPath, build) {
  const cache = files.parseCache;
  if (!cache || typeof files.fingerprint !== 'function') return build();
  const key = `${kind}|${partPath}|${files.fingerprint(partPath)}`;
  if (cache.has(key)) return cache.get(key);
  const value = build();
  cache.set(key, value);
  return value;
}

function readRels(files, partPath) {
  const relsPath = getRelsPath(partPath);
  return cachedParse(files, 'rels', relsPath, () => buildRels(files, partPath, relsPath));
}

function buildRels(files, partPath, relsPath) {
  const map = new Map();
  const buf = files.get(relsPath);
  if (!buf) return map;
  const xml = parseXml(buf);
  if (!xml) return map;
  for (const rel of xml.childrenOf('Relationship')) {
    const id = rel.attr('Id');
    const type = rel.attr('Type', '');
    const target = rel.attr('Target', '');
    const targetMode = rel.attr('TargetMode', '');
    map.set(id, {
      id,
      type,
      target: targetMode === 'External' ? target : resolveRelTarget(partPath, target),
      external: targetMode === 'External',
    });
  }
  return map;
}

function getXmlPart(files, partPath) {
  if (!partPath) return null;
  return cachedParse(files, 'xml', partPath, () => {
    const buf = files.get(partPath);
    return buf ? parseXml(buf) : null;
  });
}

function findRelByType(rels, typeSuffix) {
  for (const rel of rels.values()) {
    if (rel.type && rel.type.endsWith(typeSuffix)) return rel.target;
  }
  return null;
}

const MEDIA_MIME = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.jfif': 'image/jpeg',
  '.gif': 'image/gif',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml',
  '.webp': 'image/webp',
  '.tif': 'image/tiff',
  '.tiff': 'image/tiff',
  '.ico': 'image/x-icon',
};

const MEDIA_TOKEN_PREFIX = 'pptx-media:';
const MEDIA_TOKEN_RE = /pptx-media:([0-9a-f]+_[0-9]+)/g;

/**
 * Registers an image part and returns a short, content-addressed token used as the SVG href.
 * Image bytes travel once to the webview (as a Blob URL) instead of being base64-inlined
 * into every slide and thumbnail that references them.
 */
function getMediaRef(ctx, partPath) {
  if (!partPath) return null;
  const files = ctx.files;
  if (!files.has(partPath)) return null;
  const ext = path.posix.extname(partPath).toLowerCase();
  if (ext === '.emf' || ext === '.wmf') {
    return null;
  }
  const mime = MEDIA_MIME[ext] || 'image/png';
  const info = typeof files.info === 'function' ? files.info(partPath) : null;
  const id = info ? `${info.crc.toString(16)}_${info.size}` : `${(hashString(partPath) >>> 0).toString(16)}_0`;
  if (ctx.mediaIndex && !ctx.mediaIndex.has(id)) ctx.mediaIndex.set(id, { path: partPath, mime });
  if (ctx.slideMedia) ctx.slideMedia.add(id);
  return `${MEDIA_TOKEN_PREFIX}${id}`;
}

function hashString(str) {
  let h = 2166136261;
  for (let i = 0; i < str.length; i++) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return h;
}

function resolveBlipMedia(blipNode, ctx) {
  if (!blipNode) return { href: null, isMetafile: false };
  // Prefer crisp embedded SVG blip when Office/PowerPoint includes svgBlip alongside PNG
  const svgBlip = blipNode.find('svgBlip');
  if (svgBlip) {
    const svgRid = svgBlip.attr('r:embed') || svgBlip.attr('embed');
    const svgRel = svgRid ? ctx.rels.get(svgRid) : null;
    if (svgRel && svgRel.target) {
      const svgUri = getMediaRef(ctx, svgRel.target);
      if (svgUri) return { href: svgUri, isMetafile: false };
    }
  }
  const rId = blipNode.attr('r:embed') || blipNode.attr('embed');
  if (!rId) return { href: null, isMetafile: false };
  const rel = ctx.rels.get(rId);
  if (!rel || !rel.target) return { href: null, isMetafile: false };
  const ext = path.posix.extname(rel.target).toLowerCase();
  if (ext === '.emf' || ext === '.wmf') {
    return { href: null, isMetafile: true, target: rel.target };
  }
  return { href: getMediaRef(ctx, rel.target), isMetafile: false };
}

// ---------- Font Mapping, Portable Discovery & Embedded PPTX Fonts ----------

function resolveThemeFontRef(rawName, ctx) {
  if (!rawName) return ctx?.minorFont || 'Calibri';
  const s = String(rawName).trim();
  if (s === '+mj-lt' || s === '+mj-ea' || s === '+mj-cs') {
    return ctx?.majorFont || 'Calibri';
  }
  if (s === '+mn-lt' || s === '+mn-ea' || s === '+mn-cs') {
    return ctx?.minorFont || 'Calibri';
  }
  return s;
}

function mapFontSpec(rawName, ctx = null) {
  if (!rawName) return { family: ctx?.minorFont || 'IBM Plex Sans', weight: null, explicitWeight: false };
  let name = resolveThemeFontRef(rawName, ctx);
  if (/^Type3\b/i.test(name)) {
    return { family: ctx?.minorFont || 'IBM Plex Sans', weight: null, explicitWeight: false };
  }

  let weight = null;
  let explicitWeight = false;
  if (/\b(ExtraBold|UltraBold|Black|Heavy)\b/i.test(name)) {
    weight = 800;
    explicitWeight = true;
    name = name.replace(/\s*(ExtraBold|UltraBold|Black|Heavy)\b/i, '').trim();
  } else if (/\b(SemiBold|SmBld|Semibold|DemiBold)\b/i.test(name)) {
    weight = 600;
    explicitWeight = true;
    name = name.replace(/\s*(SemiBold|SmBld|Semibold|DemiBold)\b/i, '').trim();
  } else if (/\bMedium\b/i.test(name)) {
    weight = 500;
    explicitWeight = true;
    name = name.replace(/\s*Medium\b/i, '').trim();
  } else if (/\b(ExtraLight|Thin)\b/i.test(name)) {
    weight = 200;
    explicitWeight = true;
    name = name.replace(/\s*(ExtraLight|Thin)\b/i, '').trim();
  } else if (/\bLight\b/i.test(name)) {
    weight = 300;
    explicitWeight = true;
    name = name.replace(/\s*Light\b/i, '').trim();
  } else if (/\bBold\b/i.test(name)) {
    weight = 700;
    explicitWeight = true;
    name = name.replace(/\s*Bold\b/i, '').trim();
  }

  return { family: name || ctx?.minorFont || 'sans-serif', weight, explicitWeight };
}

function deobfuscateOdttf(buf, guidStr) {
  const hex = String(guidStr || '').replace(/[^0-9a-fA-F]/g, '');
  if (hex.length !== 32 || buf.length < 32) return buf;
  const key = [];
  for (let i = 0; i < 32; i += 2) {
    key.push(parseInt(hex.slice(i, i + 2), 16));
  }
  key.reverse();
  const out = Buffer.from(buf);
  for (let i = 0; i < 32; i++) {
    out[i] ^= key[i % 16];
  }
  return out;
}

/**
 * Extracts (and de-obfuscates) fonts embedded in the presentation.
 * @returns {Array<{ id: string, family: string, weight: number, style: string, data: Buffer }>}
 */
function extractEmbeddedFonts(presXml, presRels, files) {
  const list = presXml.child('embeddedFontLst');
  if (!list) return [];
  const out = [];
  for (const ef of list.childrenOf('embeddedFont')) {
    const typeface = ef.child('font')?.attr('typeface');
    if (!typeface) continue;
    const variants = [
      { tag: 'regular', weight: 400, style: 'normal' },
      { tag: 'bold', weight: 700, style: 'normal' },
      { tag: 'italic', weight: 400, style: 'italic' },
      { tag: 'boldItalic', weight: 700, style: 'italic' },
    ];
    for (const v of variants) {
      const node = ef.child(v.tag);
      if (!node) continue;
      const rId = node.attr('r:id') || node.attr('id');
      const rel = rId ? presRels.get(rId) : null;
      if (!rel || !rel.target) continue;
      const raw = files.get(rel.target);
      if (!raw) continue;
      const ext = path.posix.extname(rel.target).toLowerCase();
      const data = ext === '.odttf' ? deobfuscateOdttf(raw, node.attr('fontKey', '')) : raw;
      const fp = typeof files.fingerprint === 'function' ? files.fingerprint(rel.target) : String(data.length);
      out.push({ id: `${typeface}|${v.weight}|${v.style}|${fp}`, family: typeface, weight: v.weight, style: v.style, data });
    }
  }
  return out;
}

function embeddedFontsToCss(fonts) {
  return fonts
    .map(
      (f) =>
        `@font-face { font-family: '${cssString(f.family)}'; font-weight: ${f.weight}; font-style: ${f.style}; src: url('data:font/ttf;base64,${f.data.toString('base64')}'); }\n`
    )
    .join('');
}

// ---------- Theme, ClrMap & TableStyles Parsers ----------

function parseTheme(themeXml) {
  const themeColors = {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '1F497D',
    lt2: 'EEECE1',
    accent1: '4F81BD',
    accent2: 'C0504D',
    accent3: '9BBB59',
    accent4: '8064A2',
    accent5: '4BACC6',
    accent6: 'F79646',
    hlink: '0000FF',
    folHlink: '800080',
  };
  let majorFont = 'Calibri';
  let minorFont = 'Calibri';
  const fillStyles = [];
  const bgFillStyles = [];
  const lnStyles = [];

  if (!themeXml) {
    return { themeColors, majorFont, minorFont, fillStyles, bgFillStyles, lnStyles };
  }

  const themeElements = themeXml.child('themeElements');
  if (themeElements) {
    const clrScheme = themeElements.child('clrScheme');
    if (clrScheme) {
      for (const c of clrScheme.children) {
        const srgb = c.child('srgbClr');
        const sys = c.child('sysClr');
        if (srgb && srgb.attr('val')) themeColors[c.local] = srgb.attr('val');
        else if (sys && sys.attr('lastClr')) themeColors[c.local] = sys.attr('lastClr');
      }
    }
    const fontScheme = themeElements.child('fontScheme');
    if (fontScheme) {
      const maj = fontScheme.child('majorFont')?.child('latin')?.attr('typeface');
      const min = fontScheme.child('minorFont')?.child('latin')?.attr('typeface');
      if (maj) majorFont = maj;
      if (min) minorFont = min;
    }
    const fmtScheme = themeElements.child('fmtScheme');
    if (fmtScheme) {
      const fillStyleLst = fmtScheme.child('fillStyleLst');
      if (fillStyleLst) fillStyles.push(...fillStyleLst.children);
      const bgFillStyleLst = fmtScheme.child('bgFillStyleLst');
      if (bgFillStyleLst) bgFillStyles.push(...bgFillStyleLst.children);
      const lnStyleLst = fmtScheme.child('lnStyleLst');
      if (lnStyleLst) lnStyles.push(...lnStyleLst.children);
    }
  }

  return { themeColors, majorFont, minorFont, fillStyles, bgFillStyles, lnStyles };
}

function parseClrMap(clrMapNode) {
  const map = {
    bg1: 'lt1',
    tx1: 'dk1',
    bg2: 'lt2',
    tx2: 'dk2',
    accent1: 'accent1',
    accent2: 'accent2',
    accent3: 'accent3',
    accent4: 'accent4',
    accent5: 'accent5',
    accent6: 'accent6',
    hlink: 'hlink',
    folHlink: 'folHlink',
  };
  if (clrMapNode) {
    for (const k of Object.keys(map)) {
      const v = clrMapNode.attr(k);
      if (v) map[k] = v;
    }
  }
  return map;
}

function parseTableStyles(files) {
  const styles = new Map();
  const xml = getXmlPart(files, 'ppt/tableStyles.xml');
  if (!xml) return styles;
  for (const st of xml.childrenOf('tblStyle')) {
    const id = st.attr('styleId');
    if (id) styles.set(id.toUpperCase(), st);
  }
  return styles;
}

// ---------- Placeholder Indexing & Inheritance ----------

function normalizePhType(type) {
  if (!type) return null;
  if (type === 'ctrTitle') return 'title';
  if (type === 'subTitle') return 'body';
  return type;
}

function indexPlaceholders(spTree) {
  const byIdx = new Map();
  const byType = new Map();
  if (!spTree) return { byIdx, byType };

  for (const ch of spTree.children) {
    if (ch.local !== 'sp') continue;
    const ph = ch.child('nvSpPr')?.child('nvPr')?.child('ph');
    if (!ph) continue;
    const idx = ph.attr('idx');
    const type = ph.attr('type');
    if (idx !== undefined && !byIdx.has(idx)) byIdx.set(idx, ch);
    if (type) {
      if (!byType.has(type)) byType.set(type, ch);
      const norm = normalizePhType(type);
      if (norm && !byType.has(norm)) byType.set(norm, ch);
    }
  }
  return { byIdx, byType };
}

function findMatchingPlaceholder(phNode, index) {
  if (!phNode || !index) return null;
  const idx = phNode.attr('idx');
  const type = phNode.attr('type');
  if (idx !== undefined && index.byIdx.has(idx)) return index.byIdx.get(idx);
  if (type && index.byType.has(type)) return index.byType.get(type);
  const norm = normalizePhType(type);
  if (norm && index.byType.has(norm)) return index.byType.get(norm);
  // Slide without type/idx often defaults to body idx=1 or body type
  if (!type && idx === undefined && index.byType.has('body')) return index.byType.get('body');
  return null;
}

function resolveMasterTxStyle(phType, txStylesNode) {
  if (!txStylesNode) return null;
  const norm = normalizePhType(phType);
  if (norm === 'title') return txStylesNode.child('titleStyle');
  if (norm === 'body' || norm === 'obj') return txStylesNode.child('bodyStyle');
  return txStylesNode.child('otherStyle');
}

// ---------- Transform & Geometry Helpers ----------

function parseXfrm(xfrmNode) {
  if (!xfrmNode) return null;
  const off = xfrmNode.child('off');
  const ext = xfrmNode.child('ext');
  const chOff = xfrmNode.child('chOff');
  const chExt = xfrmNode.child('chExt');
  return {
    hasOff: !!off,
    hasExt: !!ext,
    x: off ? emuToPt(off.attr('x', 0)) : 0,
    y: off ? emuToPt(off.attr('y', 0)) : 0,
    w: ext ? emuToPt(ext.attr('cx', 0)) : 0,
    h: ext ? emuToPt(ext.attr('cy', 0)) : 0,
    chX: chOff ? emuToPt(chOff.attr('x', 0)) : 0,
    chY: chOff ? emuToPt(chOff.attr('y', 0)) : 0,
    chW: chExt ? emuToPt(chExt.attr('cx', 0)) : 0,
    chH: chExt ? emuToPt(chExt.attr('cy', 0)) : 0,
    rot: Number(xfrmNode.attr('rot', 0)) / 60000,
    flipH: xfrmNode.attr('flipH') === '1' || xfrmNode.attr('flipH') === 'true',
    flipV: xfrmNode.attr('flipV') === '1' || xfrmNode.attr('flipV') === 'true',
  };
}

function buildTransformAttr(x, y, w, h, rot, flipH, flipV) {
  const ops = [];
  if (rot) {
    ops.push(`rotate(${fmt(rot)} ${fmt(x + w / 2)} ${fmt(y + h / 2)})`);
  }
  if (flipH || flipV) {
    const sx = flipH ? -1 : 1;
    const sy = flipV ? -1 : 1;
    const cx = x + w / 2;
    const cy = y + h / 2;
    ops.push(`translate(${fmt(cx)} ${fmt(cy)}) scale(${sx} ${sy}) translate(${fmt(-cx)} ${fmt(-cy)})`);
  }
  return ops.length ? ` transform="${ops.join(' ')}"` : '';
}

function getAdjMap(geomNode) {
  const adj = {};
  const avLst = geomNode?.child('avLst');
  if (!avLst) return adj;
  for (const gd of avLst.childrenOf('gd')) {
    const name = gd.attr('name');
    const fmla = gd.attr('fmla', '');
    const m = /^val\s+(-?\d+(?:\.\d+)?)/.exec(fmla);
    if (name && m) adj[name] = Number(m[1]);
  }
  return adj;
}

function arcToSvgCommand(rx, ry, stAng60k, swAng60k, sx, sy) {
  const stRad = ((stAng60k / 60000) * Math.PI) / 180;
  const swRad = ((swAng60k / 60000) * Math.PI) / 180;
  const endRad = stRad + swRad;
  const cX = sx - rx * Math.cos(stRad);
  const cY = sy - ry * Math.sin(stRad);
  const ex = cX + rx * Math.cos(endRad);
  const ey = cY + ry * Math.sin(endRad);
  const largeArc = Math.abs(swRad) > Math.PI ? 1 : 0;
  const sweep = swRad >= 0 ? 1 : 0;
  return { cmd: `A ${fmt(rx)} ${fmt(ry)} 0 ${largeArc} ${sweep} ${fmt(ex)} ${fmt(ey)}`, ex, ey };
}

function renderCustGeomPaths(custGeom, x, y, w, h) {
  const pathLst = custGeom.child('pathLst');
  if (!pathLst) return [];
  const dList = [];

  const baseGuides = {
    w: w * EMU_PER_PT,
    h: h * EMU_PER_PT,
    wd2: (w * EMU_PER_PT) / 2,
    hd2: (h * EMU_PER_PT) / 2,
    l: 0,
    t: 0,
    r: w * EMU_PER_PT,
    b: h * EMU_PER_PT,
    hc: (w * EMU_PER_PT) / 2,
    vc: (h * EMU_PER_PT) / 2,
  };
  const avLst = custGeom.child('avLst');
  if (avLst) {
    for (const gd of avLst.childrenOf('gd')) {
      const m = /^val\s+(-?\d+(?:\.\d+)?)/.exec(gd.attr('fmla', ''));
      if (gd.attr('name') && m) baseGuides[gd.attr('name')] = Number(m[1]);
    }
  }
  const evalCoord = (val) => {
    if (val === undefined || val === null) return 0;
    const n = Number(val);
    if (Number.isFinite(n)) return n;
    return baseGuides[val] !== undefined ? baseGuides[val] : 0;
  };

  for (const pNode of pathLst.childrenOf('path')) {
    const pw = Number(pNode.attr('w', 0)) || w * EMU_PER_PT || 1;
    const ph = Number(pNode.attr('h', 0)) || h * EMU_PER_PT || 1;
    const sxScale = w / pw;
    const syScale = h / ph;
    const mapX = (px) => x + evalCoord(px) * sxScale;
    const mapY = (py) => y + evalCoord(py) * syScale;

    let d = '';
    let curX = x;
    let curY = y;

    for (const cmd of pNode.children) {
      switch (cmd.local) {
        case 'moveTo': {
          const pt = cmd.child('pt');
          if (pt) {
            curX = mapX(pt.attr('x', 0));
            curY = mapY(pt.attr('y', 0));
            d += `M ${fmt(curX)} ${fmt(curY)} `;
          }
          break;
        }
        case 'lnTo': {
          const pt = cmd.child('pt');
          if (pt) {
            curX = mapX(pt.attr('x', 0));
            curY = mapY(pt.attr('y', 0));
            d += `L ${fmt(curX)} ${fmt(curY)} `;
          }
          break;
        }
        case 'cubicBezTo': {
          const pts = cmd.childrenOf('pt');
          if (pts.length >= 3) {
            const x1 = mapX(pts[0].attr('x', 0));
            const y1 = mapY(pts[0].attr('y', 0));
            const x2 = mapX(pts[1].attr('x', 0));
            const y2 = mapY(pts[1].attr('y', 0));
            curX = mapX(pts[2].attr('x', 0));
            curY = mapY(pts[2].attr('y', 0));
            d += `C ${fmt(x1)} ${fmt(y1)} ${fmt(x2)} ${fmt(y2)} ${fmt(curX)} ${fmt(curY)} `;
          }
          break;
        }
        case 'quadBezTo': {
          const pts = cmd.childrenOf('pt');
          if (pts.length >= 2) {
            const x1 = mapX(pts[0].attr('x', 0));
            const y1 = mapY(pts[0].attr('y', 0));
            curX = mapX(pts[1].attr('x', 0));
            curY = mapY(pts[1].attr('y', 0));
            d += `Q ${fmt(x1)} ${fmt(y1)} ${fmt(curX)} ${fmt(curY)} `;
          }
          break;
        }
        case 'arcTo': {
          const wR = evalCoord(cmd.attr('wR', 0)) * sxScale;
          const hR = evalCoord(cmd.attr('hR', 0)) * syScale;
          const stAng = Number(cmd.attr('stAng', 0));
          const swAng = Number(cmd.attr('swAng', 0));
          if (wR > 0 && hR > 0) {
            const res = arcToSvgCommand(wR, hR, stAng, swAng, curX, curY);
            d += `${res.cmd} `;
            curX = res.ex;
            curY = res.ey;
          }
          break;
        }
        case 'close':
          d += 'Z ';
          break;
        default:
          break;
      }
    }
    if (d.trim()) {
      dList.push({
        d: d.trim(),
        fillMode: pNode.attr('fill', 'norm'),
        stroke: pNode.attr('stroke', '1') !== '0',
      });
    }
  }
  return dList;
}

function buildPrstGeomElement(prst, prstNode, x, y, w, h, attrsStr) {
  const adj = getAdjMap(prstNode);
  const m = Math.min(w, h);
  switch (prst) {
    case 'rect':
    case 'flowChartProcess':
      return `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}"${attrsStr}/>`;
    case 'roundRect':
    case 'flowChartAlternateProcess': {
      const a = adj.adj !== undefined ? adj.adj : 16667;
      const r = m * (a / 100000);
      return `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" rx="${fmt(r)}" ry="${fmt(r)}"${attrsStr}/>`;
    }
    case 'round1Rect': {
      const r = m * ((adj.adj !== undefined ? adj.adj : 16667) / 100000);
      const d = `M ${fmt(x)} ${fmt(y)} L ${fmt(x + w - r)} ${fmt(y)} Q ${fmt(x + w)} ${fmt(y)} ${fmt(x + w)} ${fmt(y + r)} L ${fmt(x + w)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z`;
      return `<path d="${d}"${attrsStr}/>`;
    }
    case 'round2SameRect': {
      const r1 = m * ((adj.adj1 !== undefined ? adj.adj1 : 16667) / 100000);
      const r2 = m * ((adj.adj2 !== undefined ? adj.adj2 : 0) / 100000);
      const d = `M ${fmt(x + r1)} ${fmt(y)} L ${fmt(x + w - r1)} ${fmt(y)} Q ${fmt(x + w)} ${fmt(y)} ${fmt(x + w)} ${fmt(y + r1)} L ${fmt(x + w)} ${fmt(y + h - r2)} Q ${fmt(x + w)} ${fmt(y + h)} ${fmt(x + w - r2)} ${fmt(y + h)} L ${fmt(x + r2)} ${fmt(y + h)} Q ${fmt(x)} ${fmt(y + h)} ${fmt(x)} ${fmt(y + h - r2)} L ${fmt(x)} ${fmt(y + r1)} Q ${fmt(x)} ${fmt(y)} ${fmt(x + r1)} ${fmt(y)} Z`;
      return `<path d="${d}"${attrsStr}/>`;
    }
    case 'snip1Rect':
    case 'snipSingleCorner': {
      const s = m * ((adj.adj !== undefined ? adj.adj : 16667) / 100000);
      const d = `M ${fmt(x)} ${fmt(y)} L ${fmt(x + w - s)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + s)} L ${fmt(x + w)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z`;
      return `<path d="${d}"${attrsStr}/>`;
    }
    case 'ellipse':
    case 'flowChartConnector':
      return `<ellipse cx="${fmt(x + w / 2)}" cy="${fmt(y + h / 2)}" rx="${fmt(w / 2)}" ry="${fmt(h / 2)}"${attrsStr}/>`;
    case 'donut': {
      const rFrac = (adj.adj !== undefined ? adj.adj : 25000) / 100000;
      const rx = w / 2;
      const ry = h / 2;
      const irx = Math.max(0.5, rx * (1 - 2 * rFrac));
      const iry = Math.max(0.5, ry * (1 - 2 * rFrac));
      const cx = x + rx;
      const cy = y + ry;
      const d = [
        `M ${fmt(cx - rx)} ${fmt(cy)} A ${fmt(rx)} ${fmt(ry)} 0 1 0 ${fmt(cx + rx)} ${fmt(cy)} A ${fmt(rx)} ${fmt(ry)} 0 1 0 ${fmt(cx - rx)} ${fmt(cy)} Z`,
        `M ${fmt(cx - irx)} ${fmt(cy)} A ${fmt(irx)} ${fmt(iry)} 0 1 1 ${fmt(cx + irx)} ${fmt(cy)} A ${fmt(irx)} ${fmt(iry)} 0 1 1 ${fmt(cx - irx)} ${fmt(cy)} Z`,
      ].join(' ');
      return `<path d="${d}" fill-rule="evenodd"${attrsStr}/>`;
    }
    case 'line':
    case 'straightConnector1':
      return `<line x1="${fmt(x)}" y1="${fmt(y)}" x2="${fmt(x + w)}" y2="${fmt(y + h)}"${attrsStr}/>`;
    case 'bentConnector2':
      return `<path d="M ${fmt(x)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h)}"${attrsStr}/>`;
    case 'bentConnector3': {
      const a = (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000;
      const xm = x + w * a;
      return `<path d="M ${fmt(x)} ${fmt(y)} L ${fmt(xm)} ${fmt(y)} L ${fmt(xm)} ${fmt(y + h)} L ${fmt(x + w)} ${fmt(y + h)}"${attrsStr}/>`;
    }
    case 'curvedConnector2':
      return `<path d="M ${fmt(x)} ${fmt(y)} Q ${fmt(x + w)} ${fmt(y)} ${fmt(x + w)} ${fmt(y + h)}"${attrsStr}/>`;
    case 'curvedConnector3': {
      const xm = x + w * ((adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000);
      return `<path d="M ${fmt(x)} ${fmt(y)} C ${fmt(xm)} ${fmt(y)} ${fmt(xm)} ${fmt(y + h)} ${fmt(x + w)} ${fmt(y + h)}"${attrsStr}/>`;
    }
    case 'triangle':
    case 'flowChartExtract': {
      const a = adj.adj !== undefined ? adj.adj / 100000 : 0.5;
      return `<path d="M ${fmt(x + w * a)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z"${attrsStr}/>`;
    }
    case 'rtTriangle':
      return `<path d="M ${fmt(x)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z"${attrsStr}/>`;
    case 'diamond':
    case 'flowChartDecision':
      return `<path d="M ${fmt(x + w / 2)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h / 2)} L ${fmt(x + w / 2)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h / 2)} Z"${attrsStr}/>`;
    case 'parallelogram': {
      const dx = m * ((adj.adj !== undefined ? adj.adj : 25000) / 100000);
      return `<path d="M ${fmt(x + dx)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y)} L ${fmt(x + w - dx)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z"${attrsStr}/>`;
    }
    case 'trapezoid': {
      const dx = m * ((adj.adj !== undefined ? adj.adj : 25000) / 100000);
      return `<path d="M ${fmt(x + dx)} ${fmt(y)} L ${fmt(x + w - dx)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} Z"${attrsStr}/>`;
    }
    case 'hexagon': {
      const dx = m * ((adj.adj !== undefined ? adj.adj : 25000) / 100000);
      return `<path d="M ${fmt(x + dx)} ${fmt(y)} L ${fmt(x + w - dx)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h / 2)} L ${fmt(x + w - dx)} ${fmt(y + h)} L ${fmt(x + dx)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h / 2)} Z"${attrsStr}/>`;
    }
    case 'octagon': {
      const d = m * ((adj.adj !== undefined ? adj.adj : 29289) / 100000);
      return `<path d="M ${fmt(x + d)} ${fmt(y)} L ${fmt(x + w - d)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + d)} L ${fmt(x + w)} ${fmt(y + h - d)} L ${fmt(x + w - d)} ${fmt(y + h)} L ${fmt(x + d)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h - d)} L ${fmt(x)} ${fmt(y + d)} Z"${attrsStr}/>`;
    }
    case 'plus': {
      const t = m * ((adj.adj !== undefined ? adj.adj : 25000) / 100000);
      return `<path d="M ${fmt(x + t)} ${fmt(y)} L ${fmt(x + w - t)} ${fmt(y)} L ${fmt(x + w - t)} ${fmt(y + t)} L ${fmt(x + w)} ${fmt(y + t)} L ${fmt(x + w)} ${fmt(y + h - t)} L ${fmt(x + w - t)} ${fmt(y + h - t)} L ${fmt(x + w - t)} ${fmt(y + h)} L ${fmt(x + t)} ${fmt(y + h)} L ${fmt(x + t)} ${fmt(y + h - t)} L ${fmt(x)} ${fmt(y + h - t)} L ${fmt(x)} ${fmt(y + t)} L ${fmt(x + t)} ${fmt(y + t)} Z"${attrsStr}/>`;
    }
    case 'rightArrow': {
      const headW = Math.min(w, m * ((adj.adj2 !== undefined ? adj.adj2 : 50000) / 100000));
      const shaftMargin = (h * (1 - (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000)) / 2;
      const xNeck = x + w - headW;
      return `<path d="M ${fmt(x)} ${fmt(y + shaftMargin)} L ${fmt(xNeck)} ${fmt(y + shaftMargin)} L ${fmt(xNeck)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h / 2)} L ${fmt(xNeck)} ${fmt(y + h)} L ${fmt(xNeck)} ${fmt(y + h - shaftMargin)} L ${fmt(x)} ${fmt(y + h - shaftMargin)} Z"${attrsStr}/>`;
    }
    case 'leftArrow': {
      const headW = Math.min(w, m * ((adj.adj2 !== undefined ? adj.adj2 : 50000) / 100000));
      const shaftMargin = (h * (1 - (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000)) / 2;
      const xNeck = x + headW;
      return `<path d="M ${fmt(x + w)} ${fmt(y + shaftMargin)} L ${fmt(xNeck)} ${fmt(y + shaftMargin)} L ${fmt(xNeck)} ${fmt(y)} L ${fmt(x)} ${fmt(y + h / 2)} L ${fmt(xNeck)} ${fmt(y + h)} L ${fmt(xNeck)} ${fmt(y + h - shaftMargin)} L ${fmt(x + w)} ${fmt(y + h - shaftMargin)} Z"${attrsStr}/>`;
    }
    case 'upArrow': {
      const headH = Math.min(h, m * ((adj.adj2 !== undefined ? adj.adj2 : 50000) / 100000));
      const shaftMargin = (w * (1 - (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000)) / 2;
      const yNeck = y + headH;
      return `<path d="M ${fmt(x + w / 2)} ${fmt(y)} L ${fmt(x + w)} ${fmt(yNeck)} L ${fmt(x + w - shaftMargin)} ${fmt(yNeck)} L ${fmt(x + w - shaftMargin)} ${fmt(y + h)} L ${fmt(x + shaftMargin)} ${fmt(y + h)} L ${fmt(x + shaftMargin)} ${fmt(yNeck)} L ${fmt(x)} ${fmt(yNeck)} Z"${attrsStr}/>`;
    }
    case 'downArrow': {
      const headH = Math.min(h, m * ((adj.adj2 !== undefined ? adj.adj2 : 50000) / 100000));
      const shaftMargin = (w * (1 - (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000)) / 2;
      const yNeck = y + h - headH;
      return `<path d="M ${fmt(x + shaftMargin)} ${fmt(y)} L ${fmt(x + w - shaftMargin)} ${fmt(y)} L ${fmt(x + w - shaftMargin)} ${fmt(yNeck)} L ${fmt(x + w)} ${fmt(yNeck)} L ${fmt(x + w / 2)} ${fmt(y + h)} L ${fmt(x)} ${fmt(yNeck)} L ${fmt(x + shaftMargin)} ${fmt(yNeck)} Z"${attrsStr}/>`;
    }
    case 'leftRightArrow': {
      const headW = Math.min(w / 2, m * ((adj.adj2 !== undefined ? adj.adj2 : 50000) / 100000));
      const sm = (h * (1 - (adj.adj1 !== undefined ? adj.adj1 : 50000) / 100000)) / 2;
      return `<path d="M ${fmt(x)} ${fmt(y + h / 2)} L ${fmt(x + headW)} ${fmt(y)} L ${fmt(x + headW)} ${fmt(y + sm)} L ${fmt(x + w - headW)} ${fmt(y + sm)} L ${fmt(x + w - headW)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h / 2)} L ${fmt(x + w - headW)} ${fmt(y + h)} L ${fmt(x + w - headW)} ${fmt(y + h - sm)} L ${fmt(x + headW)} ${fmt(y + h - sm)} L ${fmt(x + headW)} ${fmt(y + h)} Z"${attrsStr}/>`;
    }
    case 'chevron':
    case 'homePlate': {
      const headW = Math.min(w / 2, m * ((adj.adj !== undefined ? adj.adj : 50000) / 100000));
      const leftPart = prst === 'chevron' ? `L ${fmt(x + headW)} ${fmt(y + h / 2)}` : '';
      return `<path d="M ${fmt(x)} ${fmt(y)} L ${fmt(x + w - headW)} ${fmt(y)} L ${fmt(x + w)} ${fmt(y + h / 2)} L ${fmt(x + w - headW)} ${fmt(y + h)} L ${fmt(x)} ${fmt(y + h)} ${leftPart} Z"${attrsStr}/>`;
    }
    case 'star4':
    case 'star5': {
      const nPts = prst === 'star4' ? 4 : 5;
      const innerR = (adj.adj !== undefined ? adj.adj : prst === 'star4' ? 12500 : 19098) / 100000;
      const cx = x + w / 2;
      const cy = y + h / 2;
      const pts = [];
      for (let i = 0; i < nPts * 2; i++) {
        const ang = -Math.PI / 2 + (i * Math.PI) / nPts;
        const frac = i % 2 === 0 ? 0.5 : innerR;
        pts.push(`${i === 0 ? 'M' : 'L'} ${fmt(cx + w * frac * Math.cos(ang))} ${fmt(cy + h * frac * Math.sin(ang))}`);
      }
      return `<path d="${pts.join(' ')} Z"${attrsStr}/>`;
    }
    case 'wedgeRoundRectCallout': {
      const r = m * 0.1;
      return `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" rx="${fmt(r)}" ry="${fmt(r)}"${attrsStr}/>`;
    }
    case 'leftBrace':
    case 'rightBrace': {
      const midX = x + w / 2;
      if (prst === 'leftBrace') {
        return `<path d="M ${fmt(x + w)} ${fmt(y)} Q ${fmt(midX)} ${fmt(y)} ${fmt(midX)} ${fmt(y + h * 0.2)} L ${fmt(midX)} ${fmt(y + h * 0.4)} Q ${fmt(midX)} ${fmt(y + h * 0.5)} ${fmt(x)} ${fmt(y + h * 0.5)} Q ${fmt(midX)} ${fmt(y + h * 0.5)} ${fmt(midX)} ${fmt(y + h * 0.6)} L ${fmt(midX)} ${fmt(y + h * 0.8)} Q ${fmt(midX)} ${fmt(y + h)} ${fmt(x + w)} ${fmt(y + h)}"${attrsStr}/>`;
      }
      return `<path d="M ${fmt(x)} ${fmt(y)} Q ${fmt(midX)} ${fmt(y)} ${fmt(midX)} ${fmt(y + h * 0.2)} L ${fmt(midX)} ${fmt(y + h * 0.4)} Q ${fmt(midX)} ${fmt(y + h * 0.5)} ${fmt(x + w)} ${fmt(y + h * 0.5)} Q ${fmt(midX)} ${fmt(y + h * 0.5)} ${fmt(midX)} ${fmt(y + h * 0.6)} L ${fmt(midX)} ${fmt(y + h * 0.8)} Q ${fmt(midX)} ${fmt(y + h)} ${fmt(x)} ${fmt(y + h)}"${attrsStr}/>`;
    }
    default:
      return `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}"${attrsStr}/>`;
  }
}

// ---------- Fill, Gradient, Stroke & Shadow Extraction ----------

function parseGradientFill(gradFill, ctx, defs, idPrefix, phClrHex = null) {
  const gsLst = gradFill.child('gsLst');
  if (!gsLst) return null;
  const rawStops = gsLst.childrenOf('gs').map((gs) => ({
    pos: Number(gs.attr('pos', 0)) / 1000,
    color: resolveColorNode(gs, ctx, phClrHex),
  }));
  rawStops.sort((a, b) => a.pos - b.pos);
  const stopsHtml = rawStops
    .map((s) => {
      const hex = s.color ? s.color.hex : '#000000';
      const alpha = s.color ? s.color.alpha : 1;
      return `<stop offset="${fmt(s.pos)}%" stop-color="${hex}" stop-opacity="${fmt(alpha)}"/>`;
    })
    .join('');

  const pathNode = gradFill.child('path');
  const gid = `${idPrefix}_grad_${defs.length}`;
  if (pathNode) {
    const ftr = pathNode.child('fillToRect');
    const l = Number(ftr?.attr('l', 50000)) / 1000;
    const t = Number(ftr?.attr('t', 50000)) / 1000;
    const r = Number(ftr?.attr('r', 50000)) / 1000;
    const b = Number(ftr?.attr('b', 50000)) / 1000;
    const cx = (l + (100 - r)) / 2;
    const cy = (t + (100 - b)) / 2;
    defs.push(
      `<radialGradient id="${gid}" cx="${fmt(cx)}%" cy="${fmt(cy)}%" r="70%">${stopsHtml}</radialGradient>`
    );
    return `url(#${gid})`;
  }

  const lin = gradFill.child('lin');
  const angDeg = lin ? Number(lin.attr('ang', 0)) / 60000 : 0;
  const rad = (angDeg * Math.PI) / 180;
  const x1 = 50 - 50 * Math.cos(rad);
  const y1 = 50 - 50 * Math.sin(rad);
  const x2 = 50 + 50 * Math.cos(rad);
  const y2 = 50 + 50 * Math.sin(rad);
  defs.push(
    `<linearGradient id="${gid}" x1="${fmt(x1)}%" y1="${fmt(y1)}%" x2="${fmt(x2)}%" y2="${fmt(y2)}%">${stopsHtml}</linearGradient>`
  );
  return `url(#${gid})`;
}

function resolveBlipFillPattern(blipFill, x, y, w, h, ctx, defs, idPrefix) {
  const blip = blipFill?.child('blip');
  const media = resolveBlipMedia(blip, ctx);
  if (!media.href) return null;
  const pid = `${idPrefix}_pat_${defs.length}`;
  const amt = blip?.child('alphaModFix')?.attr('amt');
  const op = amt !== undefined ? Math.max(0, Math.min(1, Number(amt) / 100000)) : 1;
  defs.push(
    `<pattern id="${pid}" patternUnits="userSpaceOnUse" x="${fmt(x)}" y="${fmt(y)}" width="${fmt(Math.max(1, w))}" height="${fmt(Math.max(1, h))}"><image href="${media.href}" x="0" y="0" width="${fmt(Math.max(1, w))}" height="${fmt(Math.max(1, h))}" preserveAspectRatio="none" opacity="${fmt(op)}"/></pattern>`
  );
  return { fill: `url(#${pid})`, opacity: 1 };
}

function resolveShapeFill(spPr, inheritedSpPr, spStyle, ctx, defs, idPrefix, boxRect = null) {
  for (const source of [spPr, inheritedSpPr]) {
    if (!source) continue;
    if (source.child('noFill')) return { fill: 'none', opacity: 1 };
    const solid = source.child('solidFill');
    if (solid) {
      const c = resolveColorNode(solid, ctx);
      if (c) return { fill: c.hex, opacity: c.alpha };
    }
    const grad = source.child('gradFill');
    if (grad) {
      const url = parseGradientFill(grad, ctx, defs, idPrefix);
      if (url) return { fill: url, opacity: 1 };
    }
    const blipFill = source.child('blipFill');
    if (blipFill && boxRect) {
      const pat = resolveBlipFillPattern(blipFill, boxRect.x, boxRect.y, boxRect.w, boxRect.h, ctx, defs, idPrefix);
      if (pat) return pat;
    }
  }

  const fillRef = spStyle?.child('fillRef');
  if (fillRef) {
    const idx = Number(fillRef.attr('idx', 0));
    if (idx === 0) return { fill: 'none', opacity: 1 };
    const refColor = resolveColorNode(fillRef, ctx);
    const list = idx > 1000 ? ctx.bgFillStyles : ctx.fillStyles;
    const styleIdx = idx > 1000 ? idx - 1001 : idx - 1;
    if (refColor && styleIdx >= 0 && styleIdx < list.length) {
      const styleNode = list[styleIdx];
      const phHex = refColor.hex.slice(1);
      if (styleNode?.local === 'solidFill') {
        const c = resolveColorNode(styleNode, ctx, phHex);
        if (c) return { fill: c.hex, opacity: c.alpha };
      }
      if (styleNode?.local === 'gradFill') {
        const url = parseGradientFill(styleNode, ctx, defs, idPrefix, phHex);
        if (url) return { fill: url, opacity: 1 };
      }
    }
    if (refColor) return { fill: refColor.hex, opacity: refColor.alpha };
  }
  return { fill: 'none', opacity: 1 };
}

function getDashArray(prstDashVal, strokeWidth) {
  const sw = Math.max(0.75, strokeWidth);
  switch (prstDashVal) {
    case 'dot':
    case 'sysDot':
      return `${fmt(sw)},${fmt(sw * 2)}`;
    case 'dash':
    case 'sysDash':
      return `${fmt(sw * 4)},${fmt(sw * 3)}`;
    case 'lgDash':
      return `${fmt(sw * 8)},${fmt(sw * 3)}`;
    case 'dashDot':
    case 'sysDashDot':
      return `${fmt(sw * 4)},${fmt(sw * 2.5)},${fmt(sw)},${fmt(sw * 2.5)}`;
    case 'lgDashDot':
      return `${fmt(sw * 8)},${fmt(sw * 2.5)},${fmt(sw)},${fmt(sw * 2.5)}`;
    default:
      return null;
  }
}

function ensureArrowMarker(defs, idPrefix, endNode, strokeHex, strokeOpacity) {
  if (!endNode) return null;
  const type = endNode.attr('type', 'none');
  if (!type || type === 'none') return null;
  const wScale = endNode.attr('w') === 'lg' ? 1.45 : endNode.attr('w') === 'sm' ? 0.72 : 1.0;
  const lScale = endNode.attr('len') === 'lg' ? 1.45 : endNode.attr('len') === 'sm' ? 0.72 : 1.0;
  const mid = `${idPrefix}_mk_${defs.length}`;
  const mw = 5.5 * lScale;
  const mh = 4.2 * wScale;
  if (type === 'oval') {
    const r = Math.min(mw, mh) * 0.42;
    defs.push(
      `<marker id="${mid}" markerWidth="${fmt(r * 2)}" markerHeight="${fmt(r * 2)}" refX="${fmt(r)}" refY="${fmt(r)}" orient="auto" markerUnits="strokeWidth"><circle cx="${fmt(r)}" cy="${fmt(r)}" r="${fmt(r)}" fill="${strokeHex}" fill-opacity="${fmt(strokeOpacity)}"/></marker>`
    );
    return `url(#${mid})`;
  }
  const pathHtml =
    type === 'stealth'
      ? `<path d="M 0 0 L ${fmt(mw)} ${fmt(mh / 2)} L 0 ${fmt(mh)} L ${fmt(mw * 0.25)} ${fmt(mh / 2)} Z" fill="${strokeHex}" fill-opacity="${fmt(strokeOpacity)}"/>`
      : `<path d="M 0 0 L ${fmt(mw)} ${fmt(mh / 2)} L 0 ${fmt(mh)} Z" fill="${strokeHex}" fill-opacity="${fmt(strokeOpacity)}"/>`;
  defs.push(
    `<marker id="${mid}" viewBox="0 0 ${fmt(mw)} ${fmt(mh)}" markerWidth="${fmt(mw * 0.85)}" markerHeight="${fmt(mh * 0.85)}" refX="${fmt(mw * 0.85)}" refY="${fmt(mh / 2)}" orient="auto-start-reverse" markerUnits="strokeWidth">${pathHtml}</marker>`
  );
  return `url(#${mid})`;
}

function resolveShapeStroke(spPr, inheritedSpPr, spStyle, ctx, defs, idPrefix) {
  let ln = spPr?.child('ln') || inheritedSpPr?.child('ln');
  let refColor = null;

  if (!ln) {
    const lnRef = spStyle?.child('lnRef');
    if (lnRef) {
      const idx = Number(lnRef.attr('idx', 0));
      if (idx === 0) return null;
      refColor = resolveColorNode(lnRef, ctx);
      if (idx >= 1 && idx <= ctx.lnStyles.length) {
        ln = ctx.lnStyles[idx - 1];
      }
      if (!ln && !refColor) return null;
    } else {
      return null;
    }
  }

  if (ln?.child('noFill')) return null;

  let color = null;
  const solid = ln?.child('solidFill');
  if (solid) {
    color = resolveColorNode(solid, ctx, refColor ? refColor.hex.slice(1) : null);
  } else if (refColor) {
    color = refColor;
  } else {
    const lnRef = spStyle?.child('lnRef');
    if (lnRef && Number(lnRef.attr('idx', 0)) > 0) {
      color = resolveColorNode(lnRef, ctx);
    }
  }

  if (!color) return null;

  const width = ln?.attr('w') !== undefined ? emuToPt(ln.attr('w')) : 1;
  if (width <= 0) return null;

  const prstDash = ln?.child('prstDash')?.attr('val');
  const dashArray = getDashArray(prstDash, width);
  const capAttr = ln?.attr('cap');
  const linecap = capAttr === 'rnd' ? 'round' : capAttr === 'sq' ? 'square' : 'butt';
  const linejoin = ln?.child('round') ? 'round' : ln?.child('bevel') ? 'bevel' : 'miter';

  const markerStart = ensureArrowMarker(defs, idPrefix, ln?.child('headEnd'), color.hex, color.alpha);
  const markerEnd = ensureArrowMarker(defs, idPrefix, ln?.child('tailEnd'), color.hex, color.alpha);

  return {
    hex: color.hex,
    alpha: color.alpha,
    width,
    dashArray,
    linecap,
    linejoin,
    markerStart,
    markerEnd,
  };
}

function resolveOuterShadowFilter(spPr, ctx, defs, idPrefix) {
  const shdw = spPr?.child('effectLst')?.child('outerShdw');
  if (!shdw) return '';
  const blur = emuToPt(shdw.attr('blurRad', 0)) * 0.5;
  const dist = emuToPt(shdw.attr('dist', 0));
  const dirRad = ((Number(shdw.attr('dir', 0)) / 60000) * Math.PI) / 180;
  const dx = dist * Math.cos(dirRad);
  const dy = dist * Math.sin(dirRad);
  const c = resolveColorNode(shdw, ctx) || { hex: '#000000', alpha: 0.25 };
  const fid = `${idPrefix}_shdw_${defs.length}`;
  defs.push(
    `<filter id="${fid}" x="-20%" y="-20%" width="140%" height="140%"><feDropShadow dx="${fmt(dx)}" dy="${fmt(dy)}" stdDeviation="${fmt(Math.max(0.5, blur))}" flood-color="${c.hex}" flood-opacity="${fmt(c.alpha)}"/></filter>`
  );
  return ` filter="url(#${fid})"`;
}

function buildStrokeFillAttrs(fillInfo, strokeInfo) {
  let s = '';
  if (fillInfo) {
    s += ` fill="${fillInfo.fill}"`;
    if (fillInfo.opacity < 0.999 && fillInfo.fill !== 'none') {
      s += ` fill-opacity="${fmt(fillInfo.opacity)}"`;
    }
  } else {
    s += ' fill="none"';
  }
  if (strokeInfo) {
    s += ` stroke="${strokeInfo.hex}" stroke-width="${fmt(strokeInfo.width)}"`;
    if (strokeInfo.alpha < 0.999) s += ` stroke-opacity="${fmt(strokeInfo.alpha)}"`;
    if (strokeInfo.dashArray) s += ` stroke-dasharray="${strokeInfo.dashArray}"`;
    if (strokeInfo.linecap !== 'butt') s += ` stroke-linecap="${strokeInfo.linecap}"`;
    if (strokeInfo.linejoin !== 'miter') s += ` stroke-linejoin="${strokeInfo.linejoin}"`;
    if (strokeInfo.markerStart) s += ` marker-start="${strokeInfo.markerStart}"`;
    if (strokeInfo.markerEnd) s += ` marker-end="${strokeInfo.markerEnd}"`;
  } else {
    s += ' stroke="none"';
  }
  return s;
}

// ---------- Text Style Cascade & Formatting ----------

function firstDefinedInChain(chain, getter) {
  for (const item of chain) {
    if (!item) continue;
    const val = getter(item);
    if (val !== undefined && val !== null) return val;
  }
  return undefined;
}

function getLevelPPr(lstStyle, lvl) {
  if (!lstStyle) return null;
  return lstStyle.child(`lvl${lvl + 1}pPr`) || lstStyle.child('defPPr');
}

function buildLvlStyleChain(styleChain, lvl) {
  const out = [];
  for (const lst of styleChain || []) {
    const lp = getLevelPPr(lst, lvl);
    if (lp) out.push(lp);
  }
  return out;
}

function resolveRunStyle(rPr, defRPrChain, spStyle, ctx, extraTxStyle = null) {
  const fontRef = spStyle?.child('fontRef');
  const fontRefClr = fontRef ? resolveColorNode(fontRef, ctx) : null;
  const rPrList = [rPr, ...(defRPrChain || [])].filter(Boolean);

  const szRaw = firstDefinedInChain(rPrList, (n) => n.attr('sz'));
  const sz = szRaw !== undefined ? Number(szRaw) / 100 : 14;

  const boldAttr = firstDefinedInChain(rPrList, (n) => n.attr('b')) ?? extraTxStyle?.b;
  const bold = boldAttr === '1' || boldAttr === 'true' || boldAttr === 'on';

  const italicAttr = firstDefinedInChain(rPrList, (n) => n.attr('i')) ?? extraTxStyle?.i;
  const italic = italicAttr === '1' || italicAttr === 'true' || italicAttr === 'on';

  const uAttr = firstDefinedInChain(rPrList, (n) => n.attr('u'));
  const underline = uAttr && uAttr !== 'none';

  const strikeAttr = firstDefinedInChain(rPrList, (n) => n.attr('strike'));
  const strike = strikeAttr && strikeAttr !== 'noStrike';

  const capAttr = firstDefinedInChain(rPrList, (n) => n.attr('cap'));
  const spcRaw = firstDefinedInChain(rPrList, (n) => n.attr('spc'));
  const letterSpc = spcRaw !== undefined ? Number(spcRaw) / 100 : 0;

  const baselineRaw = firstDefinedInChain(rPrList, (n) => n.attr('baseline'));
  const baseline = baselineRaw !== undefined ? Number(baselineRaw) : 0;

  const rawFont =
    firstDefinedInChain(rPrList, (n) => n.child('latin')?.attr('typeface') || n.child('cs')?.attr('typeface') || n.child('ea')?.attr('typeface')) ||
    extraTxStyle?.font ||
    (fontRef?.attr('idx') === 'major' ? ctx.majorFont : ctx.minorFont);

  const mapped = mapFontSpec(rawFont, ctx);
  let weight = mapped.weight;
  if (bold && !mapped.explicitWeight) {
    weight = 700;
  }

  const hlink = rPr?.child('hlinkClick');
  let href = null;
  if (hlink) {
    const rid = hlink.attr('r:id') || hlink.attr('id');
    const rel = rid ? ctx.rels.get(rid) : null;
    if (rel && rel.external && /^https?:|^mailto:/i.test(rel.target)) {
      href = rel.target;
    }
  }

  let color = null;
  if (rPr?.child('solidFill')) {
    color = resolveColorNode(rPr.child('solidFill'), ctx);
  }
  if (!color && href && ctx.themeColors?.hlink) {
    color = { hex: `#${ctx.themeColors.hlink}`, alpha: 1 };
  }
  if (!color) {
    for (const n of rPrList) {
      const solid = n.child('solidFill');
      if (solid) {
        color = resolveColorNode(solid, ctx);
        if (color) break;
      }
    }
  }
  if (!color && extraTxStyle?.color) color = extraTxStyle.color;
  if (!color && fontRefClr) color = fontRefClr;
  if (!color) color = { hex: '#000000', alpha: 1 };

  return {
    sz,
    weight,
    italic,
    underline: underline || (!!href && uAttr !== 'none'),
    strike,
    cap: capAttr,
    letterSpc,
    baseline,
    family: mapped.family,
    color,
    href,
  };
}

function parseSpacing(spcNode, refFontSize) {
  if (!spcNode) return null;
  const spcPts = spcNode.child('spcPts');
  if (spcPts?.attr('val') !== undefined) {
    return { type: 'pt', val: Number(spcPts.attr('val')) / 100 };
  }
  const spcPct = spcNode.child('spcPct');
  if (spcPct?.attr('val') !== undefined) {
    const mult = Number(spcPct.attr('val')) / 100000;
    return { type: 'pct', val: mult, px: mult * refFontSize };
  }
  return null;
}

function formatRoman(num) {
  const vals = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let n = Math.max(1, num);
  let out = '';
  for (const [v, sym] of vals) {
    while (n >= v) {
      out += sym;
      n -= v;
    }
  }
  return out;
}

function formatAutoNum(type, n) {
  switch (type) {
    case 'arabicParenR':
      return `${n})`;
    case 'arabicParenBoth':
      return `(${n})`;
    case 'alphaLcPeriod':
      return `${String.fromCharCode(97 + ((n - 1) % 26))}.`;
    case 'alphaUcPeriod':
      return `${String.fromCharCode(65 + ((n - 1) % 26))}.`;
    case 'alphaLcParenR':
      return `${String.fromCharCode(97 + ((n - 1) % 26))})`;
    case 'romanLcPeriod':
      return `${formatRoman(n).toLowerCase()}.`;
    case 'romanUcPeriod':
      return `${formatRoman(n)}.`;
    default:
      return `${n}.`;
  }
}

function getBulletHtml(pPrChain, runColor, fontSize, ctx, autoNumState) {
  // Check first explicit bullet instruction in chain: buNone cancels inherited bullets!
  let buChar = null;
  let buAutoNum = null;
  let buClrNode = null;
  let buClrTx = false;
  let buFont = null;
  let buSzPct = null;
  let buSzPts = null;

  for (const pPr of pPrChain) {
    if (!pPr) continue;
    if (pPr.child('buNone')) return '';
    if (!buChar && !buAutoNum) {
      buChar = pPr.child('buChar');
      buAutoNum = pPr.child('buAutoNum');
    }
    if (!buClrNode && !buClrTx) {
      if (pPr.child('buClrTx')) buClrTx = true;
      else if (pPr.child('buClr')) buClrNode = pPr.child('buClr');
    }
    if (!buFont) buFont = pPr.child('buFont')?.attr('typeface');
    if (!buSzPct && !buSzPts) {
      buSzPct = pPr.child('buSzPct')?.attr('val');
      buSzPts = pPr.child('buSzPts')?.attr('val');
    }
    if (buChar || buAutoNum) break;
  }

  if (!buChar && !buAutoNum) {
    autoNumState.count = 0;
    return '';
  }

  let ch = '';
  if (buChar) {
    autoNumState.count = 0;
    ch = buChar.attr('char', '•');
  } else {
    const startAt = Number(buAutoNum.attr('startAt', 1));
    autoNumState.count = autoNumState.count === 0 ? startAt : autoNumState.count + 1;
    ch = formatAutoNum(buAutoNum.attr('type', 'arabicPeriod'), autoNumState.count);
  }

  const color = buClrTx ? runColor : buClrNode ? resolveColorNode(buClrNode, ctx) : runColor;
  let sz = fontSize;
  if (buSzPts !== undefined && buSzPts !== null) sz = Number(buSzPts) / 100;
  else if (buSzPct !== undefined && buSzPct !== null) sz = fontSize * (Number(buSzPct) / 100000);

  const fontCss = buFont ? `font-family:'${cssString(mapFontSpec(buFont, ctx).family)}',sans-serif;` : '';
  return `<span style="color:${colorToCss(color)};font-size:${fmt(sz)}px;${fontCss}">${escapeHtml(ch)}</span>`;
}

function renderTextBody(txBody, spStyle, x, y, w, h, ctx, defaults = {}) {
  if (!txBody) return '';
  const paragraphs = txBody.childrenOf('p');
  if (!paragraphs.length) return '';

  const hasContent = paragraphs.some((p) =>
    p.children.some((c) => c.local === 'r' || c.local === 'fld' || c.local === 'br')
  );
  if (!hasContent) return '';

  const bodyPr = txBody.child('bodyPr');
  const inhBodyPr = defaults.inheritedBodyPr || null;
  const styleChain = [txBody.child('lstStyle'), ...(defaults.styleChain || [])].filter(Boolean);

  const rawLIns = bodyPr?.attr('lIns') ?? inhBodyPr?.attr('lIns');
  const rawRIns = bodyPr?.attr('rIns') ?? inhBodyPr?.attr('rIns');
  const rawTIns = bodyPr?.attr('tIns') ?? inhBodyPr?.attr('tIns');
  const rawBIns = bodyPr?.attr('bIns') ?? inhBodyPr?.attr('bIns');
  const lIns = rawLIns !== undefined ? emuToPt(rawLIns) : (defaults.lIns ?? 7.2);
  const rIns = rawRIns !== undefined ? emuToPt(rawRIns) : (defaults.rIns ?? 7.2);
  const tIns = rawTIns !== undefined ? emuToPt(rawTIns) : (defaults.tIns ?? 3.6);
  const bIns = rawBIns !== undefined ? emuToPt(rawBIns) : (defaults.bIns ?? 3.6);
  const anchor = bodyPr?.attr('anchor') || inhBodyPr?.attr('anchor') || defaults.anchor || 't';
  const wrapNone = (bodyPr?.attr('wrap') || inhBodyPr?.attr('wrap')) === 'none';
  const vertAttr = bodyPr?.attr('vert') || inhBodyPr?.attr('vert');
  const rtlBody = (bodyPr?.attr('rtlCol') || inhBodyPr?.attr('rtlCol')) === '1';

  const alignMap = { l: 'left', ctr: 'center', r: 'right', just: 'justify' };
  const flexAlign = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';

  let pHtml = '';
  const autoNumState = { count: 0 };
  const contentW = Math.max(1, w - lIns - rIns);

  for (let pi = 0; pi < paragraphs.length; pi++) {
    const p = paragraphs[pi];
    const pPr = p.child('pPr');
    const lvlRaw = Number(pPr?.attr('lvl', 0) ?? 0);
    const lvl = Number.isFinite(lvlRaw) ? lvlRaw : 0;
    const pPrChain = [pPr, ...buildLvlStyleChain(styleChain, lvl)].filter(Boolean);
    const defRPrChain = pPrChain.map((n) => n.child('defRPr')).filter(Boolean);

    const algn = firstDefinedInChain(pPrChain, (n) => n.attr('algn')) || defaults.algn || 'l';
    const textAlign = alignMap[algn] || 'left';

    const marL = firstDefinedInChain(pPrChain, (n) => n.attr('marL') !== undefined ? emuToPt(n.attr('marL')) : undefined) ?? 0;
    const indent = firstDefinedInChain(pPrChain, (n) => n.attr('indent') !== undefined ? emuToPt(n.attr('indent')) : undefined) ?? 0;
    const rtlP = firstDefinedInChain(pPrChain, (n) => n.attr('rtl')) === '1' || rtlBody;

    const tabStops = (pPr?.child('tabLst')?.childrenOf('tab') || []).map((tb) => ({
      pos: emuToPt(tb.attr('pos', 0)),
      algn: tb.attr('algn', 'l'),
    }));

    const runs = p.children.filter((c) => c.local === 'r' || c.local === 'fld' || c.local === 'br' || c.local === 'tab');
    let maxSz = Number(firstDefinedInChain(defRPrChain, (n) => n.attr('sz')) ?? 1400) / 100;
    let domFamily = mapFontSpec(
      firstDefinedInChain(defRPrChain, (n) => n.child('latin')?.attr('typeface')) || ctx.minorFont,
      ctx
    ).family;
    let maxRunSz = 0;
    for (const r of runs) {
      if (r.local === 'br' || r.local === 'tab') continue;
      const rPr = r.child('rPr');
      const rSz = rPr?.attr('sz');
      if (rSz) {
        const sVal = Number(rSz) / 100;
        if (sVal >= maxRunSz) {
          maxRunSz = sVal;
          const rf = rPr?.child('latin')?.attr('typeface') || rPr?.child('cs')?.attr('typeface');
          if (rf) domFamily = mapFontSpec(rf, ctx).family;
        }
      }
    }
    if (maxRunSz > 0) maxSz = maxRunSz;
    else if (p.child('endParaRPr')?.attr('sz')) {
      maxSz = Number(p.child('endParaRPr').attr('sz')) / 100;
    }

    const spcBef = parseSpacing(firstDefinedInChain(pPrChain, (n) => n.child('spcBef')), maxSz);
    const spcAft = parseSpacing(firstDefinedInChain(pPrChain, (n) => n.child('spcAft')), maxSz);
    const lnSpc = parseSpacing(firstDefinedInChain(pPrChain, (n) => n.child('lnSpc')), maxSz);

    const mt = pi === 0 ? 0 : spcBef ? (spcBef.type === 'pt' ? spcBef.val : spcBef.px) : 0;
    const mb = spcAft ? (spcAft.type === 'pt' ? spcAft.val : spcAft.px) : 0;
    let lineHeightCss = '1.2';
    if (lnSpc) {
      if (lnSpc.type === 'pct') lineHeightCss = fmt(lnSpc.val * 1.18);
      else lineHeightCss = `${fmt(lnSpc.val)}px`;
    }

    let firstRunColor = null;
    const tabSegments = [''];

    const renderStyledChunk = (st, textStr) => {
      let fontSize = st.sz;
      let extraPos = '';
      if (st.baseline > 0) {
        fontSize = st.sz * 0.66;
        extraPos = 'vertical-align:super;line-height:0;';
      } else if (st.baseline < 0) {
        fontSize = st.sz * 0.66;
        extraPos = 'vertical-align:sub;line-height:0;';
      }
      const decs = [];
      if (st.underline) decs.push('underline');
      if (st.strike) decs.push('line-through');

      const styles = [
        `font-family:'${cssString(st.family)}','${cssString(ctx.minorFont)}','IBM Plex Sans','DejaVu Sans',sans-serif`,
        `font-size:${fmt(fontSize)}px`,
        `color:${colorToCss(st.color)}`,
      ];
      if (st.weight) styles.push(`font-weight:${st.weight}`);
      if (st.italic) styles.push('font-style:italic');
      if (decs.length) styles.push(`text-decoration:${decs.join(' ')}`);
      if (st.cap === 'all') styles.push('text-transform:uppercase');
      else if (st.cap === 'small') styles.push('font-variant:small-caps');
      if (st.letterSpc) styles.push(`letter-spacing:${fmt(st.letterSpc)}px`);
      if (extraPos) styles.push(extraPos);

      const htmlText = escapeHtml(textStr).replace(/ {2,}/g, (m) => ' ' + '&nbsp;'.repeat(m.length - 1));
      const span = `<span style="${styles.join(';')}">${htmlText || '&#8203;'}</span>`;
      if (st.href) {
        return `<a href="${escapeHtml(st.href)}" data-href="${escapeHtml(st.href)}" class="pptx-link" style="color:inherit;text-decoration:inherit;cursor:pointer;">${span}</a>`;
      }
      return span;
    };

    if (runs.length === 0) {
      const endPr = resolveRunStyle(p.child('endParaRPr'), defRPrChain, spStyle, ctx, defaults.txStyle);
      tabSegments[0] = `<span style="font-family:'${cssString(endPr.family)}',sans-serif;font-size:${fmt(endPr.sz)}px;">&#8203;</span>`;
    } else {
      for (const r of runs) {
        if (r.local === 'br') {
          tabSegments[tabSegments.length - 1] += '<br/>';
          continue;
        }
        if (r.local === 'tab') {
          tabSegments.push('');
          continue;
        }
        const st = resolveRunStyle(r.child('rPr'), defRPrChain, spStyle, ctx, defaults.txStyle);
        if (!firstRunColor) firstRunColor = st.color;

        let rawText = r.child('t')?.text ?? '';
        if (r.local === 'fld' && r.attr('type') === 'slidenum' && ctx.slideNumber) {
          rawText = String(ctx.slideNumber);
        }

        if (rawText.indexOf('\t') !== -1) {
          const parts = rawText.split('\t');
          for (let k = 0; k < parts.length; k++) {
            if (parts[k].length > 0) {
              tabSegments[tabSegments.length - 1] += renderStyledChunk(st, parts[k]);
            }
            if (k < parts.length - 1) {
              tabSegments.push('');
            }
          }
        } else {
          tabSegments[tabSegments.length - 1] += renderStyledChunk(st, rawText);
        }
      }
    }

    const bullet = getBulletHtml(pPrChain, firstRunColor || { hex: '#000000', alpha: 1 }, maxSz, ctx, autoNumState);

    const lineStart = marL + indent;
    const isTabFlex = tabSegments.length === 2 && tabStops.length >= 1 && !bullet;
    let spansHtml = tabSegments[0];
    if (tabSegments.length > 1) {
      if (isTabFlex && tabStops[0].algn === 'r') {
        const stopW = Math.min(contentW, tabStops[0].pos > 0 ? tabStops[0].pos : contentW) - lineStart;
        const marginCss = indent !== 0 ? `margin-left:${fmt(indent)}px;` : '';
        spansHtml = `<span style="display:flex;align-items:baseline;justify-content:space-between;width:${fmt(Math.max(1, stopW))}px;${marginCss}"><span>${tabSegments[0] || '&#8203;'}</span><span>${tabSegments[1] || ''}</span></span>`;
      } else if (isTabFlex) {
        const col0W = Math.max(0, tabStops[0].pos - lineStart);
        const marginCss = indent !== 0 ? `margin-left:${fmt(indent)}px;` : '';
        spansHtml = `<span style="flex:0 0 ${fmt(col0W)}px;${marginCss}box-sizing:border-box;">${tabSegments[0] || '&#8203;'}</span><span style="flex:1;min-width:0;">${tabSegments[1] || ''}</span>`;
      } else {
        spansHtml = tabSegments.join('<span style="display:inline-block;width:24px;"></span>');
      }
    }

    const pStyles = [
      `margin:${fmt(mt)}px 0 ${fmt(mb)}px 0`,
      `text-align:${textAlign}`,
      `font-family:'${cssString(domFamily)}','${cssString(ctx.minorFont)}','IBM Plex Sans','DejaVu Sans',sans-serif`,
      `font-size:${fmt(maxSz)}px`,
      `line-height:${lineHeightCss}`,
    ];
    if (marL > 0) pStyles.push(`padding-left:${fmt(marL)}px`);
    if (indent !== 0 && !bullet && !isTabFlex) pStyles.push(`text-indent:${fmt(indent)}px`);
    if (wrapNone) pStyles.push('white-space:nowrap');
    if (rtlP) pStyles.push('direction:rtl');

    if (isTabFlex && tabStops[0].algn !== 'r') {
      pHtml += `<div style="${pStyles.join(';')};display:flex;align-items:baseline;">${spansHtml}</div>`;
    } else if (bullet && indent < 0) {
      const gap = Math.abs(indent);
      pHtml += `<div style="${pStyles.join(';')};display:flex;align-items:baseline;"><span style="display:inline-block;min-width:${fmt(gap)}px;margin-left:${fmt(-gap)}px;">${bullet}</span><span style="flex:1;min-width:0;">${spansHtml}</span></div>`;
    } else if (bullet) {
      const gap = Math.max(10, Math.round(maxSz * 0.65));
      pHtml += `<div style="${pStyles.join(';')};display:flex;align-items:baseline;"><span style="display:inline-block;min-width:${gap}px;">${bullet}</span><span style="flex:1;min-width:0;">${spansHtml}</span></div>`;
    } else {
      pHtml += `<div style="${pStyles.join(';')}">${spansHtml}</div>`;
    }
  }

  const outerW = Math.max(1, w);
  const outerH = Math.max(1, h);
  const innerStyle = [
    `width:100%`,
    `height:100%`,
    `box-sizing:border-box`,
    `padding:${fmt(tIns)}px ${fmt(rIns)}px ${fmt(bIns)}px ${fmt(lIns)}px`,
    `display:flex`,
    `flex-direction:column`,
    `justify-content:${flexAlign}`,
    `overflow:visible`,
    `word-wrap:break-word`,
    `overflow-wrap:break-word`,
    `text-rendering:geometricPrecision`,
    `-webkit-font-smoothing:antialiased`,
  ];
  if (vertAttr === 'vert') innerStyle.push('writing-mode:vertical-rl');
  else if (vertAttr === 'vert270') innerStyle.push('writing-mode:vertical-lr');

  return `<foreignObject x="${fmt(x)}" y="${fmt(y)}" width="${fmt(outerW)}" height="${fmt(outerH)}" style="overflow:visible"><div xmlns="http://www.w3.org/1999/xhtml" style="${innerStyle.join(';')}"><div style="width:100%;">${pHtml}</div></div></foreignObject>`;
}

// ---------- Shape / Group / Pic / Table Renderers ----------

function renderShapeNode(node, ctx, defs, idPrefix, transformRect = null) {
  const spPr = node.child('spPr');
  const spStyle = node.child('style');

  // Placeholder inheritance from slideLayout -> slideMaster
  const ph = node.child('nvSpPr')?.child('nvPr')?.child('ph');
  let layoutPh = null;
  let masterPh = null;
  let phType = ph?.attr('type');
  if (ph) {
    layoutPh = findMatchingPlaceholder(ph, ctx.layoutPhIndex);
    masterPh = findMatchingPlaceholder(ph, ctx.masterPhIndex);
    if (!phType) phType = layoutPh?.child('nvSpPr')?.child('nvPr')?.child('ph')?.attr('type');
    if (!phType) phType = masterPh?.child('nvSpPr')?.child('nvPr')?.child('ph')?.attr('type');
  }

  const rawXfrm =
    parseXfrm(spPr?.child('xfrm')) ||
    parseXfrm(layoutPh?.child('spPr')?.child('xfrm')) ||
    parseXfrm(masterPh?.child('spPr')?.child('xfrm'));
  if (!rawXfrm) return '';

  // If slide shape overrides only off OR only ext, fill missing piece from placeholder
  if (!rawXfrm.hasOff || !rawXfrm.hasExt) {
    const fallbackXfrm = parseXfrm(layoutPh?.child('spPr')?.child('xfrm')) || parseXfrm(masterPh?.child('spPr')?.child('xfrm'));
    if (fallbackXfrm) {
      if (!rawXfrm.hasOff) {
        rawXfrm.x = fallbackXfrm.x;
        rawXfrm.y = fallbackXfrm.y;
      }
      if (!rawXfrm.hasExt) {
        rawXfrm.w = fallbackXfrm.w;
        rawXfrm.h = fallbackXfrm.h;
      }
    }
  }

  const rect = transformRect
    ? transformRect(rawXfrm)
    : { x: rawXfrm.x, y: rawXfrm.y, w: rawXfrm.w, h: rawXfrm.h };

  const { x, y, w, h } = rect;
  if (w < 0 || h < 0) return '';

  const inheritedSpPr = layoutPh?.child('spPr') || masterPh?.child('spPr') || null;
  const fillInfo = resolveShapeFill(spPr, inheritedSpPr, spStyle, ctx, defs, idPrefix, rect);
  const strokeInfo = resolveShapeStroke(spPr, inheritedSpPr, spStyle, ctx, defs, idPrefix);
  const shdwAttr = resolveOuterShadowFilter(spPr, ctx, defs, idPrefix);

  const custGeom = spPr?.child('custGeom') || inheritedSpPr?.child('custGeom');
  const prstGeom = spPr?.child('prstGeom') || inheritedSpPr?.child('prstGeom');
  const prst = prstGeom?.attr('prst', 'rect');

  const isLine = prst === 'line' || prst === 'straightConnector1' || (node.local === 'cxnSp' && !prst);
  const geomXfAttr = buildTransformAttr(x, y, w, h, rawXfrm.rot, rawXfrm.flipH, rawXfrm.flipV);
  const textXfAttr = buildTransformAttr(x, y, w, h, rawXfrm.rot, false, false);

  let shapeSvg = '';
  if (custGeom) {
    const paths = renderCustGeomPaths(custGeom, x, y, w, h);
    for (const p of paths) {
      const f = p.fillMode === 'none' ? { fill: 'none', opacity: 1 } : fillInfo;
      const st = p.stroke ? strokeInfo : null;
      const attrs = buildStrokeFillAttrs(f, st) + shdwAttr;
      shapeSvg += `<path d="${p.d}"${attrs}/>`;
    }
  } else if (isLine) {
    const attrs = buildStrokeFillAttrs({ fill: 'none', opacity: 1 }, strokeInfo) + shdwAttr;
    shapeSvg += `<line x1="${fmt(x)}" y1="${fmt(y)}" x2="${fmt(x + w)}" y2="${fmt(y + h)}"${attrs}/>`;
  } else {
    const attrs = buildStrokeFillAttrs(fillInfo, strokeInfo) + shdwAttr;
    shapeSvg += buildPrstGeomElement(prst, prstGeom, x, y, w, h, attrs);
  }

  let textSvg = '';
  const txBody = node.child('txBody');
  if (txBody) {
    const styleChain = [
      layoutPh?.child('txBody')?.child('lstStyle'),
      masterPh?.child('txBody')?.child('lstStyle'),
      ph ? resolveMasterTxStyle(phType, ctx.masterTxStyles) : null,
      ph ? ctx.defaultTextStyle : null,
    ].filter(Boolean);
    const inheritedBodyPr = layoutPh?.child('txBody')?.child('bodyPr') || masterPh?.child('txBody')?.child('bodyPr') || null;
    const txXfrm = parseXfrm(node.child('txXfrm'));
    const tRect = txXfrm && txXfrm.hasExt ? (transformRect ? transformRect(txXfrm) : txXfrm) : { x, y, w, h };
    textSvg = renderTextBody(txBody, spStyle, tRect.x, tRect.y, tRect.w, tRect.h, ctx, { styleChain, inheritedBodyPr });
  }

  if (!shapeSvg && !textSvg) return '';
  const wrappedShape = shapeSvg && geomXfAttr ? `<g${geomXfAttr}>${shapeSvg}</g>` : shapeSvg;
  const wrappedText = textSvg && textXfAttr ? `<g${textXfAttr}>${textSvg}</g>` : textSvg;
  return `${wrappedShape}${wrappedText}`;
}

function renderPicNode(node, ctx, defs, idPrefix, transformRect = null) {
  const spPr = node.child('spPr');
  const rawXfrm = parseXfrm(spPr?.child('xfrm'));
  if (!rawXfrm) return '';

  const rect = transformRect
    ? transformRect(rawXfrm)
    : { x: rawXfrm.x, y: rawXfrm.y, w: rawXfrm.w, h: rawXfrm.h };
  const { x, y, w, h } = rect;
  if (w <= 0 || h <= 0) return '';

  const blipFill = node.child('blipFill');
  const blip = blipFill?.child('blip');
  const media = resolveBlipMedia(blip, ctx);
  const xfAttr = buildTransformAttr(x, y, w, h, rawXfrm.rot, rawXfrm.flipH, rawXfrm.flipV);

  if (!media.href) {
    if (!media.isMetafile) return '';
    // Graceful placeholder frame for legacy binary EMF/WMF graphics not natively supported by Chromium SVG
    const phBox = `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" fill="#f3f3f3" stroke="#cccccc" stroke-width="1" stroke-dasharray="4,3"/><text x="${fmt(x + w / 2)}" y="${fmt(y + h / 2)}" font-size="11" fill="#666666" text-anchor="middle" dominant-baseline="middle" font-family="sans-serif">EMF/WMF</text>`;
    return xfAttr ? `<g${xfAttr}>${phBox}</g>` : phBox;
  }

  const srcRect = blipFill.child('srcRect');
  const prstGeom = spPr?.child('prstGeom');
  const prst = prstGeom?.attr('prst', 'rect');
  const custGeom = spPr?.child('custGeom');
  const hasShapeMask = custGeom || (prst && prst !== 'rect');

  let clipIds = [];
  let imgX = x;
  let imgY = y;
  let imgW = w;
  let imgH = h;

  if (srcRect) {
    const l = Number(srcRect.attr('l', 0)) / 100000;
    const t = Number(srcRect.attr('t', 0)) / 100000;
    const r = Number(srcRect.attr('r', 0)) / 100000;
    const b = Number(srcRect.attr('b', 0)) / 100000;
    const visW = Math.max(0.01, 1 - l - r);
    const visH = Math.max(0.01, 1 - t - b);
    if (l !== 0 || t !== 0 || r !== 0 || b !== 0) {
      const cid = `${idPrefix}_clip_${defs.length}`;
      defs.push(`<clipPath id="${cid}"><rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}"/></clipPath>`);
      clipIds.push(cid);
      imgW = w / visW;
      imgH = h / visH;
      imgX = x - l * imgW;
      imgY = y - t * imgH;
    }
  }

  if (hasShapeMask) {
    const cid = `${idPrefix}_mask_${defs.length}`;
    if (custGeom) {
      const paths = renderCustGeomPaths(custGeom, x, y, w, h);
      defs.push(`<clipPath id="${cid}">${paths.map((p) => `<path d="${p.d}"/>`).join('')}</clipPath>`);
    } else {
      defs.push(`<clipPath id="${cid}">${buildPrstGeomElement(prst, prstGeom, x, y, w, h, '')}</clipPath>`);
    }
    clipIds.push(cid);
  }

  const amt = blip?.child('alphaModFix')?.attr('amt');
  const opAttr = amt !== undefined ? ` opacity="${fmt(Math.max(0, Math.min(1, Number(amt) / 100000)))}"` : '';
  const shdwAttr = resolveOuterShadowFilter(spPr, ctx, defs, idPrefix);

  const strokeInfo = resolveShapeStroke(spPr, null, node.child('style'), ctx, defs, idPrefix);
  const borderSvg = strokeInfo
    ? buildPrstGeomElement(prst || 'rect', prstGeom, x, y, w, h, buildStrokeFillAttrs(null, strokeInfo))
    : '';

  let imgEl = `<image x="${fmt(imgX)}" y="${fmt(imgY)}" width="${fmt(imgW)}" height="${fmt(imgH)}" href="${media.href}" preserveAspectRatio="none"${opAttr}${clipIds.length ? ` clip-path="url(#${clipIds[0]})"` : ''}/>`;
  if (clipIds.length > 1) {
    imgEl = `<g clip-path="url(#${clipIds[1]})">${imgEl}</g>`;
  }
  const combined = `${imgEl}${borderSvg}`;
  if (xfAttr || shdwAttr) return `<g${xfAttr}${shdwAttr}>${combined}</g>`;
  return combined;
}

function renderCellBorderLine(x1, y1, x2, y2, lnNode, ctx) {
  if (!lnNode || lnNode.child('noFill')) return '';
  const solid = lnNode.child('solidFill');
  if (!solid) return '';
  const c = resolveColorNode(solid, ctx);
  if (!c) return '';
  const w = lnNode.attr('w') !== undefined ? emuToPt(lnNode.attr('w')) : 1;
  if (w <= 0) return '';
  const dash = getDashArray(lnNode.child('prstDash')?.attr('val'), w);
  const dashAttr = dash ? ` stroke-dasharray="${dash}"` : '';
  return `<line x1="${fmt(x1)}" y1="${fmt(y1)}" x2="${fmt(x2)}" y2="${fmt(y2)}" stroke="${c.hex}" stroke-opacity="${fmt(c.alpha)}" stroke-width="${fmt(w)}"${dashAttr}/>`;
}

function blendHexWithWhite(hex, factor) {
  const rgb = hexToRgb(hex);
  return rgbToHex({
    r: Math.round(rgb.r * factor + 255 * (1 - factor)),
    g: Math.round(rgb.g * factor + 255 * (1 - factor)),
    b: Math.round(rgb.b * factor + 255 * (1 - factor)),
  });
}

function resolveBuiltinTablePartStyle(partNames, ctx) {
  const accentHex = `#${(ctx.themeColors && ctx.themeColors.accent1) || '4F81BD'}`;
  const isFirstRow = partNames.includes('firstRow');
  const isBand1 = partNames.includes('band1H');
  const isBand2 = partNames.includes('band2H');
  const fillColor = isFirstRow
    ? { hex: accentHex, alpha: 1 }
    : isBand1
      ? { hex: blendHexWithWhite(accentHex, 0.2), alpha: 1 }
      : isBand2
        ? { hex: blendHexWithWhite(accentHex, 0.08), alpha: 1 }
        : { hex: '#ffffff', alpha: 1 };
  const txStyle = isFirstRow ? { b: '1', color: { hex: '#ffffff', alpha: 1 } } : null;
  const borderColor = isFirstRow ? '#ffffff' : blendHexWithWhite(accentHex, 0.45);
  return { fillColor, borders: null, txStyle, builtinBorderColor: borderColor };
}

function resolveTablePartStyle(tblStyleNode, partNames, ctx, hasStyleId) {
  if (!tblStyleNode) {
    return hasStyleId ? resolveBuiltinTablePartStyle(partNames, ctx) : null;
  }
  let fillColor = null;
  const borders = { lnL: null, lnR: null, lnT: null, lnB: null };
  let txStyle = null;

  for (const name of partNames) {
    const part = tblStyleNode.child(name);
    if (!part) continue;
    const tcStyle = part.child('tcStyle');
    if (tcStyle) {
      const solidFill = tcStyle.child('fill')?.child('solidFill');
      if (solidFill) fillColor = resolveColorNode(solidFill, ctx) || fillColor;
      const tcBdr = tcStyle.child('tcBdr');
      if (tcBdr) {
        for (const side of ['left', 'right', 'top', 'bottom']) {
          const bNode = tcBdr.child(side)?.child('ln');
          if (bNode) {
            const key = side === 'left' ? 'lnL' : side === 'right' ? 'lnR' : side === 'top' ? 'lnT' : 'lnB';
            borders[key] = bNode;
          }
        }
      }
    }
    const tcTx = part.child('tcTxStyle');
    if (tcTx) {
      const clr = resolveColorNode(tcTx, ctx);
      const b = tcTx.attr('b');
      const i = tcTx.attr('i');
      const fontRef = tcTx.child('fontRef');
      const font = fontRef?.attr('idx') === 'major' ? ctx.majorFont : fontRef?.attr('idx') === 'minor' ? ctx.minorFont : null;
      txStyle = {
        b: b || txStyle?.b,
        i: i || txStyle?.i,
        color: clr || txStyle?.color,
        font: font || txStyle?.font,
      };
    }
  }
  return { fillColor, borders, txStyle };
}

function renderTableNode(graphicFrame, ctx, defs, idPrefix, transformRect = null) {
  const rawXfrm = parseXfrm(graphicFrame.child('xfrm'));
  if (!rawXfrm) return '';
  const xfrm = transformRect ? transformRect(rawXfrm) : rawXfrm;
  const tbl = graphicFrame.find('tbl');
  if (!tbl) return '';

  const tblPr = tbl.child('tblPr');
  const styleId = tblPr?.child('tableStyleId')?.text?.trim().toUpperCase();
  const tblStyleNode = styleId ? ctx.tableStyles?.get(styleId) : null;
  const firstRowFlag = tblPr?.attr('firstRow') === '1';
  const lastRowFlag = tblPr?.attr('lastRow') === '1';
  const firstColFlag = tblPr?.attr('firstCol') === '1';
  const lastColFlag = tblPr?.attr('lastCol') === '1';
  const bandRowFlag = tblPr?.attr('bandRow') === '1';
  const bandColFlag = tblPr?.attr('bandCol') === '1';

  const tblGrid = tbl.child('tblGrid');
  if (!tblGrid) return '';
  const rawColWidths = tblGrid.childrenOf('gridCol').map((gc) => emuToPt(gc.attr('w', 0)));
  const totalGridW = rawColWidths.reduce((a, b) => a + b, 0) || xfrm.w || 1;
  const scaleX = xfrm.w > 0 ? xfrm.w / totalGridW : 1;
  const colWidths = rawColWidths.map((cw) => cw * scaleX);

  const rows = tbl.childrenOf('tr');
  if (!colWidths.length || !rows.length) return '';

  const colX = [xfrm.x];
  for (let i = 0; i < colWidths.length; i++) colX.push(colX[i] + colWidths[i]);

  const rowHeights = rows.map((tr) => emuToPt(tr.attr('h', 0)));
  const rowY = [xfrm.y];
  for (let r = 0; r < rowHeights.length; r++) rowY.push(rowY[r] + rowHeights[r]);

  let svg = '';
  let bordersSvg = '';

  for (let r = 0; r < rows.length; r++) {
    const cells = rows[r].childrenOf('tc');
    for (let c = 0; c < cells.length && c < colWidths.length; c++) {
      const tc = cells[c];
      if (tc.attr('hMerge') === '1' || tc.attr('vMerge') === '1') continue;

      const gridSpan = Math.max(1, Number(tc.attr('gridSpan', 1)));
      const rowSpan = Math.max(1, Number(tc.attr('rowSpan', 1)));
      const cx = colX[c];
      const cy = rowY[r];
      const cw = (colX[Math.min(colWidths.length, c + gridSpan)] ?? colX[c + 1]) - cx;
      const ch = (rowY[Math.min(rows.length, r + rowSpan)] ?? rowY[r + 1]) - cy;

      const partOrder = ['wholeTbl'];
      if (bandRowFlag) {
        const bandIdx = firstRowFlag ? r - 1 : r;
        if (bandIdx >= 0) partOrder.push(bandIdx % 2 === 0 ? 'band1H' : 'band2H');
      }
      if (bandColFlag) {
        const bandIdx = firstColFlag ? c - 1 : c;
        if (bandIdx >= 0) partOrder.push(bandIdx % 2 === 0 ? 'band1V' : 'band2V');
      }
      if (firstColFlag && c === 0) partOrder.push('firstCol');
      if (lastColFlag && c + gridSpan >= colWidths.length) partOrder.push('lastCol');
      if (lastRowFlag && r + rowSpan >= rows.length) partOrder.push('lastRow');
      if (firstRowFlag && r === 0) partOrder.push('firstRow');

      const stResolved = resolveTablePartStyle(tblStyleNode, partOrder, ctx, !!styleId);

      const tcPr = tc.child('tcPr');
      if (!tcPr?.child('noFill')) {
        const solid = tcPr?.child('solidFill');
        const blipFill = tcPr?.child('blipFill');
        if (solid) {
          const fillClr = resolveColorNode(solid, ctx);
          if (fillClr) {
            svg += `<rect x="${fmt(cx)}" y="${fmt(cy)}" width="${fmt(cw)}" height="${fmt(ch)}" fill="${fillClr.hex}" fill-opacity="${fmt(fillClr.alpha)}"/>`;
          }
        } else if (blipFill) {
          const pat = resolveBlipFillPattern(blipFill, cx, cy, cw, ch, ctx, defs, idPrefix);
          if (pat) {
            svg += `<rect x="${fmt(cx)}" y="${fmt(cy)}" width="${fmt(cw)}" height="${fmt(ch)}" fill="${pat.fill}"/>`;
          }
        } else if (stResolved?.fillColor) {
          svg += `<rect x="${fmt(cx)}" y="${fmt(cy)}" width="${fmt(cw)}" height="${fmt(ch)}" fill="${stResolved.fillColor.hex}" fill-opacity="${fmt(stResolved.fillColor.alpha)}"/>`;
        }
      }

      const lnL = tcPr?.child('lnL') || stResolved?.borders?.lnL;
      const lnR = tcPr?.child('lnR') || stResolved?.borders?.lnR;
      const lnT = tcPr?.child('lnT') || stResolved?.borders?.lnT;
      const lnB = tcPr?.child('lnB') || stResolved?.borders?.lnB;
      if (stResolved?.builtinBorderColor && !lnL && !lnR && !lnT && !lnB) {
        const bc = stResolved.builtinBorderColor;
        bordersSvg += `<rect x="${fmt(cx)}" y="${fmt(cy)}" width="${fmt(cw)}" height="${fmt(ch)}" fill="none" stroke="${bc}" stroke-width="0.75"/>`;
      } else {
        bordersSvg += renderCellBorderLine(cx, cy, cx, cy + ch, lnL, ctx);
        bordersSvg += renderCellBorderLine(cx + cw, cy, cx + cw, cy + ch, lnR, ctx);
        bordersSvg += renderCellBorderLine(cx, cy, cx + cw, cy, lnT, ctx);
        bordersSvg += renderCellBorderLine(cx, cy + ch, cx + cw, cy + ch, lnB, ctx);
      }

      const txBody = tc.child('txBody');
      if (txBody) {
        const marL = tcPr?.attr('marL') !== undefined ? emuToPt(tcPr.attr('marL')) : 7.2;
        const marR = tcPr?.attr('marR') !== undefined ? emuToPt(tcPr.attr('marR')) : 7.2;
        const marT = tcPr?.attr('marT') !== undefined ? emuToPt(tcPr.attr('marT')) : 3.6;
        const marB = tcPr?.attr('marB') !== undefined ? emuToPt(tcPr.attr('marB')) : 3.6;
        const anchor = tcPr?.attr('anchor') || 'ctr';
        svg += renderTextBody(txBody, null, cx, cy, cw, ch, ctx, {
          lIns: marL,
          rIns: marR,
          tIns: marT,
          bIns: marB,
          anchor,
          txStyle: stResolved?.txStyle || null,
        });
      }
    }
  }

  return svg + bordersSvg;
}

function renderGroupNode(grpSp, ctx, defs, idPrefix, parentTransform = null) {
  const xfrm = parseXfrm(grpSp.child('grpSpPr')?.child('xfrm'));
  if (!xfrm) return '';

  const rect = parentTransform ? parentTransform(xfrm) : { x: xfrm.x, y: xfrm.y, w: xfrm.w, h: xfrm.h };
  const chW = xfrm.chW || rect.w || 1;
  const chH = xfrm.chH || rect.h || 1;
  const scaleX = rect.w / chW;
  const scaleY = rect.h / chH;

  const childMap = (childXfrm) => ({
    x: rect.x + (childXfrm.x - xfrm.chX) * scaleX,
    y: rect.y + (childXfrm.y - xfrm.chY) * scaleY,
    w: childXfrm.w * scaleX,
    h: childXfrm.h * scaleY,
  });

  const xfAttr = buildTransformAttr(rect.x, rect.y, rect.w, rect.h, xfrm.rot, xfrm.flipH, xfrm.flipV);
  let inner = '';

  for (const ch of grpSp.children) {
    inner += renderTreeChild(ch, ctx, defs, idPrefix, childMap);
  }

  return xfAttr ? `<g${xfAttr}>${inner}</g>` : inner;
}

function renderSpTree(spTree, ctx, defs, idPrefix, skipPlaceholders = false) {
  if (!spTree) return '';
  let out = '';
  for (const ch of spTree.children) {
    if (skipPlaceholders && ch.find('ph')) continue;
    out += renderTreeChild(ch, ctx, defs, idPrefix, null);
  }
  return out;
}

/**
 * Markup Compatibility: Office writes newer constructs (equations, ink, new shape kinds) in <mc:Choice>
 * with a <mc:Fallback> for consumers that do not understand the required namespaces. This renderer does
 * not implement those extensions, so the Fallback is the faithful choice; Choice is used only when no
 * Fallback exists.
 */
function resolveAlternateContent(node) {
  const fallback = node.child('Fallback');
  if (fallback && fallback.children.length) return fallback.children;
  const choice = node.child('Choice');
  return choice ? choice.children : [];
}

function renderTreeChild(ch, ctx, defs, idPrefix, transform) {
  try {
    switch (ch.local) {
      case 'sp':
      case 'cxnSp':
        return renderShapeNode(ch, ctx, defs, idPrefix, transform);
      case 'pic':
        return renderPicNode(ch, ctx, defs, idPrefix, transform);
      case 'grpSp':
        return renderGroupNode(ch, ctx, defs, idPrefix, transform);
      case 'graphicFrame':
        return renderGraphicFrame(ch, ctx, defs, idPrefix, transform);
      case 'AlternateContent':
        return resolveAlternateContent(ch)
          .map((alt) => renderTreeChild(alt, ctx, defs, idPrefix, transform))
          .join('');
      default:
        return '';
    }
  } catch (err) {
    // One malformed element must never blank the entire slide
    if (ctx.warnings) ctx.warnings.push(`${ch.local}: ${err && err.message ? err.message : err}`);
    return '';
  }
}

function renderGraphicFrame(frame, ctx, defs, idPrefix, transform) {
  const graphicData = frame.child('graphic')?.child('graphicData');
  const uri = graphicData?.attr('uri', '') || '';
  if (uri.endsWith('/table') || graphicData?.child('tbl')) {
    return renderTableNode(frame, ctx, defs, idPrefix, transform);
  }
  if (uri.endsWith('/chart') || graphicData?.child('chart')) {
    return renderChartFrame(frame, graphicData, ctx, defs, idPrefix, transform);
  }
  if (uri.endsWith('/diagram') || graphicData?.child('relIds')) {
    return renderDiagramFrame(frame, graphicData, ctx, defs, idPrefix, transform);
  }
  if (graphicData) {
    // OLE objects & other embedded content: render their preview picture when present
    const alt = graphicData.find('AlternateContent');
    const scope = alt ? { find: (n) => resolveAlternateContent(alt).map((c) => (c.local === n ? c : c.find(n))).find(Boolean) || null } : graphicData;
    const pic = scope.find('pic');
    if (pic) {
      const frameXfrm = parseXfrm(frame.child('xfrm'));
      const picXfrm = parseXfrm(pic.child('spPr')?.child('xfrm'));
      if (frameXfrm && !picXfrm) {
        // Preview picture without own geometry: place it over the frame
        const mapped = transform ? transform(frameXfrm) : frameXfrm;
        return renderPicNode(pic, ctx, defs, idPrefix, () => mapped);
      }
      return renderPicNode(pic, ctx, defs, idPrefix, transform);
    }
  }
  return '';
}

function renderChartFrame(frame, graphicData, ctx, defs, idPrefix, transform) {
  const rawXfrm = parseXfrm(frame.child('xfrm'));
  if (!rawXfrm) return '';
  const rect = transform ? transform(rawXfrm) : rawXfrm;
  const chartNode = graphicData.child('chart');
  const rId = chartNode?.attr('r:id') || chartNode?.attr('id');
  const rel = rId ? ctx.rels.get(rId) : null;
  if (!rel || !rel.target || rel.external) return '';
  const chartXml = getXmlPart(ctx.files, rel.target);
  if (!chartXml) return '';
  const chartCtx = { ...ctx, rels: readRels(ctx.files, rel.target) };
  const svg = renderChart(chartXml, rect.x, rect.y, rect.w, rect.h, chartCtx, defs, `${idPrefix}_ch${defs.length}`);
  const xfAttr = buildTransformAttr(rect.x, rect.y, rect.w, rect.h, rawXfrm.rot, false, false);
  return svg && xfAttr ? `<g${xfAttr}>${svg}</g>` : svg;
}

/**
 * SmartArt: PowerPoint stores a pre-laid-out drawing (ppt/diagrams/drawingN.xml) next to the abstract
 * data model. Its shapes are positioned relative to the graphic frame and are rendered like normal shapes.
 */
function renderDiagramFrame(frame, graphicData, ctx, defs, idPrefix, transform) {
  const rawXfrm = parseXfrm(frame.child('xfrm'));
  if (!rawXfrm) return '';
  const rect = transform ? transform(rawXfrm) : rawXfrm;

  let drawingPath = null;
  const dmId = graphicData.child('relIds')?.attr('r:dm');
  const dmRel = dmId ? ctx.rels.get(dmId) : null;
  if (dmRel && dmRel.target) {
    const dmXml = getXmlPart(ctx.files, dmRel.target);
    const ext = dmXml?.find('dataModelExt');
    const drawingRelId = ext?.attr('relId');
    const drawingRel = drawingRelId ? ctx.rels.get(drawingRelId) : null;
    if (drawingRel && drawingRel.target) drawingPath = drawingRel.target;
  }
  if (!drawingPath) {
    const candidates = [...ctx.rels.values()].filter((r) => r.type && r.type.endsWith('/diagramDrawing'));
    if (candidates.length === 1) drawingPath = candidates[0].target;
  }
  const drawingXml = drawingPath ? getXmlPart(ctx.files, drawingPath) : null;
  const spTree = drawingXml?.child('spTree');
  if (!spTree) return '';

  const drawCtx = { ...ctx, rels: readRels(ctx.files, drawingPath) };
  const childMap = (cx) => ({ x: rect.x + cx.x, y: rect.y + cx.y, w: cx.w, h: cx.h });
  let inner = '';
  for (const ch of spTree.children) {
    inner += renderTreeChild(ch, drawCtx, defs, idPrefix, childMap);
  }
  const xfAttr = buildTransformAttr(rect.x, rect.y, rect.w, rect.h, rawXfrm.rot, rawXfrm.flipH, rawXfrm.flipV);
  return xfAttr ? `<g${xfAttr}>${inner}</g>` : inner;
}

// ---------- Background, Notes & Slide Assembly ----------

function bgRectHtml(slideW, slideH, fillAttr) {
  return `<rect x="-1" y="-1" width="${fmt(slideW + 2)}" height="${fmt(slideH + 2)}" ${fillAttr}/>`;
}

function renderBackground(bgNode, slideW, slideH, ctx, defs, idPrefix) {
  if (!bgNode) return '';
  const bgPr = bgNode.child('bgPr');
  if (bgPr) {
    const solid = bgPr.child('solidFill');
    if (solid) {
      const c = resolveColorNode(solid, ctx);
      if (c) {
        return bgRectHtml(slideW, slideH, `fill="${c.hex}" fill-opacity="${fmt(c.alpha)}"`);
      }
    }
    const grad = bgPr.child('gradFill');
    if (grad) {
      const url = parseGradientFill(grad, ctx, defs, idPrefix);
      if (url) return bgRectHtml(slideW, slideH, `fill="${url}"`);
    }
    const blipFill = bgPr.child('blipFill');
    const media = resolveBlipMedia(blipFill?.child('blip'), ctx);
    if (media.href) {
      return `<image x="-1" y="-1" width="${fmt(slideW + 2)}" height="${fmt(slideH + 2)}" href="${media.href}" preserveAspectRatio="none"/>`;
    }
  }
  const bgRef = bgNode.child('bgRef');
  if (bgRef) {
    const idx = Number(bgRef.attr('idx', 0));
    const c = resolveColorNode(bgRef, ctx);
    if (c && idx > 1000 && ctx.bgFillStyles?.length) {
      const styleNode = ctx.bgFillStyles[idx - 1001];
      const phHex = c.hex.slice(1);
      if (styleNode?.local === 'solidFill') {
        const sc = resolveColorNode(styleNode, ctx, phHex);
        if (sc) return bgRectHtml(slideW, slideH, `fill="${sc.hex}" fill-opacity="${fmt(sc.alpha)}"`);
      } else if (styleNode?.local === 'gradFill') {
        const url = parseGradientFill(styleNode, ctx, defs, idPrefix, phHex);
        if (url) return bgRectHtml(slideW, slideH, `fill="${url}"`);
      }
    }
    if (c) return bgRectHtml(slideW, slideH, `fill="${c.hex}" fill-opacity="${fmt(c.alpha)}"`);
  }
  return '';
}

function extractNotesText(files, slideRels) {
  const notesPath = findRelByType(slideRels, '/notesSlide');
  if (!notesPath) return '';
  const notesXml = getXmlPart(files, notesPath);
  if (!notesXml) return '';
  const spTree = notesXml.child('cSld')?.child('spTree');
  if (!spTree) return '';

  const chunks = [];
  for (const sp of spTree.childrenOf('sp')) {
    const phType = sp.child('nvSpPr')?.child('nvPr')?.child('ph')?.attr('type');
    // Skip slide image preview and slide number placeholder on notes page
    if (phType === 'sldImg' || phType === 'sldNum') continue;
    const txBody = sp.child('txBody');
    if (!txBody) continue;
    const lines = [];
    for (const p of txBody.childrenOf('p')) {
      const t = p.children
        .filter((c) => c.local === 'r' || c.local === 'fld')
        .map((c) => c.child('t')?.text || '')
        .join('');
      if (t.trim()) lines.push(t);
    }
    if (lines.length) chunks.push(lines.join('\n'));
  }
  return chunks.join('\n\n').trim();
}

const renderChart = createChartRenderer({ fmt, escapeHtml, cssString, resolveColorNode, colorToCss, mapFontSpec });

// ---------- Render Session (incremental, cache-aware) ----------

/** Relationship types never followed when computing a slide's dependency closure. */
const NON_RENDER_REL_SUFFIXES = ['/slide', '/slideLayout', '/notesMaster', '/handoutMaster', '/package', '/oleObject', '/hyperlink'];

function isFollowedRel(rel, fromPath) {
  if (!rel || !rel.target || rel.external) return false;
  const t = rel.type || '';
  // Masters list every layout; only the layout a slide actually uses matters (handled explicitly).
  if (t.endsWith('/slideLayout')) return !/slideMasters\//.test(fromPath);
  return !NON_RENDER_REL_SUFFIXES.some((suf) => suf !== '/slideLayout' && t.endsWith(suf));
}

/**
 * Fingerprint of every part that can influence the rendering of one slide: the slide, its layout,
 * master, theme, notes, charts, diagrams and media (transitively through internal relationships),
 * using CRC32 + size straight from the ZIP central directory (no decompression of media needed).
 */
function slideDependencyKey(files, slidePath) {
  const seen = new Set();
  const parts = [];
  const stack = [slidePath];
  while (stack.length) {
    const part = stack.pop();
    if (!part || seen.has(part)) continue;
    seen.add(part);
    parts.push(`${part}=${files.fingerprint(part)}`);
    const relsPath = getRelsPath(part);
    if (!files.has(relsPath)) continue;
    parts.push(`${relsPath}=${files.fingerprint(relsPath)}`);
    if (!/\.xml$/i.test(part)) continue;
    for (const rel of readRels(files, part).values()) {
      if (isFollowedRel(rel, part)) stack.push(rel.target);
    }
  }
  parts.sort();
  return parts.join('|');
}

class PptxRenderSession {
  constructor() {
    this.parseCache = new Map();
    this.slideCache = new Map();
    this._cacheGeneration = 0;
  }

  /**
   * @param {Buffer} buf
   * @returns {{
   *   widthPt: number, heightPt: number,
   *   slides: Array<{ index: number, key: string, svg: string, hidden: boolean, notes: string, media: string[], cached: boolean }>,
   *   media: Map<string, { path: string, mime: string }>,
   *   fonts: Array<{ id: string, family: string, weight: number, style: string, data: Buffer }>,
   *   files: object, renderedCount: number, elapsedMs: number, warnings: string[]
   * }}
   * @param {{ only?: number[] }} [opts] render only these 0-based slide indices (others come back as
   *   { skipped: true }); used to paint the first slide before the rest of the deck.
   */
  render(buf, opts = {}) {
    const only = Array.isArray(opts.only) ? new Set(opts.only) : null;
    const t0 = performance.now();
    const files = parseZip(buf);
    files.parseCache = this.parseCache;
    const gen = ++this._cacheGeneration;

    const presPath = 'ppt/presentation.xml';
    const presXml = getXmlPart(files, presPath);
    if (!presXml) throw new Error('ppt/presentation.xml não encontrado neste ficheiro PPTX.');

    const presRels = readRels(files, presPath);
    const sldSz = presXml.child('sldSz');
    const slideW = sldSz ? emuToPt(sldSz.attr('cx', 12192000), 960) : 960;
    const slideH = sldSz ? emuToPt(sldSz.attr('cy', 6858000), 540) : 540;
    const defaultTextStyle = presXml.child('defaultTextStyle');
    const fonts = extractEmbeddedFonts(presXml, presRels, files);
    const tableStyles = parseTableStyles(files);

    const globalKey = [
      presPath,
      'ppt/_rels/presentation.xml.rels',
      'ppt/tableStyles.xml',
    ].map((pth) => files.fingerprint(pth)).join('|');

    const sldIdLst = presXml.child('sldIdLst');
    const slideIds = sldIdLst ? sldIdLst.childrenOf('sldId') : [];

    const slides = [];
    const media = new Map();
    const warnings = [];
    const masterCache = new Map();
    const layoutCache = new Map();
    let renderedCount = 0;

    for (let i = 0; i < slideIds.length; i++) {
      const rId = slideIds[i].attr('r:id') || slideIds[i].attr('id');
      const rel = presRels.get(rId);
      if (!rel || !rel.target || !files.has(rel.target)) continue;
      const slidePath = rel.target;
      if (only && !only.has(i)) {
        slides.push({ index: i + 1, key: null, svg: null, hidden: false, notes: '', media: [], cached: false, skipped: true });
        continue;
      }

      const key = `${i}#${slideW}x${slideH}#${globalKey}#${slideDependencyKey(files, slidePath)}`;
      const hit = this.slideCache.get(key);
      if (hit) {
        hit.gen = gen;
        for (const id of hit.media) media.set(id, hit.mediaInfo.get(id));
        slides.push({ index: i + 1, key, svg: hit.svg, hidden: hit.hidden, notes: hit.notes, media: hit.media, cached: true });
        continue;
      }

      const slideMedia = new Set();
      const mediaIndex = new Map();
      let svg;
      let hidden = false;
      let notes = '';
      try {
        const out = renderOneSlide({
          files, slidePath, index: i, slideW, slideH, defaultTextStyle, tableStyles,
          masterCache, layoutCache, slideMedia, mediaIndex, warnings,
        });
        svg = out.svg;
        hidden = out.hidden;
        notes = out.notes;
      } catch (err) {
        warnings.push(`slide ${i + 1}: ${err && err.message ? err.message : err}`);
        svg = errorSlideSvg(slideW, slideH, i + 1, err);
      }
      renderedCount++;
      const mediaIds = [...slideMedia];
      for (const id of mediaIds) media.set(id, mediaIndex.get(id));
      this.slideCache.set(key, { svg, hidden, notes, media: mediaIds, mediaInfo: mediaIndex, gen });
      slides.push({ index: i + 1, key, svg, hidden, notes, media: mediaIds, cached: false });
    }

    // Evict stale cache entries (kept only for the current generation) and bound parse cache growth
    if (!only) for (const [k, v] of this.slideCache) if (v.gen !== gen) this.slideCache.delete(k);
    if (this.parseCache.size > 4000) this.parseCache.clear();

    return {
      widthPt: slideW,
      heightPt: slideH,
      slides,
      media,
      fonts,
      files,
      renderedCount,
      warnings,
      elapsedMs: Math.round((performance.now() - t0) * 10) / 10,
    };
  }
}

function errorSlideSvg(slideW, slideH, num, err) {
  const msg = escapeHtml(err && err.message ? err.message : String(err)).slice(0, 180);
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${fmt(slideW)} ${fmt(slideH)}" preserveAspectRatio="none" width="100%" height="100%"><rect width="100%" height="100%" fill="#ffffff"/><text x="${fmt(slideW / 2)}" y="${fmt(slideH / 2 - 10)}" text-anchor="middle" font-family="sans-serif" font-size="16" fill="#b3261e">Não foi possível renderizar o slide ${num}</text><text x="${fmt(slideW / 2)}" y="${fmt(slideH / 2 + 14)}" text-anchor="middle" font-family="sans-serif" font-size="10" fill="#666666">${msg}</text></svg>`;
}

function renderOneSlide(opts) {
  const { files, slidePath, index: i, slideW, slideH, defaultTextStyle, tableStyles, masterCache, layoutCache, slideMedia, mediaIndex, warnings } = opts;
  const slideXml = getXmlPart(files, slidePath);
  if (!slideXml) throw new Error(`${slidePath} em falta`);

  const slideRels = readRels(files, slidePath);
  const layoutPath = findRelByType(slideRels, '/slideLayout');
  let layoutXml = null;
  let layoutRels = new Map();
  let layoutPhIndex = null;
  if (layoutPath) {
    if (!layoutCache.has(layoutPath)) {
      const lXml = getXmlPart(files, layoutPath);
      layoutCache.set(layoutPath, {
        xml: lXml,
        rels: readRels(files, layoutPath),
        phIndex: indexPlaceholders(lXml?.child('cSld')?.child('spTree')),
      });
    }
    const lc = layoutCache.get(layoutPath);
    layoutXml = lc.xml;
    layoutRels = lc.rels;
    layoutPhIndex = lc.phIndex;
  }

  const masterPath = findRelByType(layoutRels, '/slideMaster');
  let masterXml = null;
  let masterRels = new Map();
  let masterPhIndex = null;
  let masterTxStyles = null;
  let themeData = parseTheme(null);
  let clrMap = parseClrMap(null);

  if (masterPath) {
    if (!masterCache.has(masterPath)) {
      const mXml = getXmlPart(files, masterPath);
      const mRels = readRels(files, masterPath);
      const tPath = findRelByType(mRels, '/theme');
      const tXml = tPath ? getXmlPart(files, tPath) : null;
      masterCache.set(masterPath, {
        xml: mXml,
        rels: mRels,
        phIndex: indexPlaceholders(mXml?.child('cSld')?.child('spTree')),
        txStyles: mXml?.child('txStyles') || null,
        theme: parseTheme(tXml),
        clrMap: parseClrMap(mXml?.child('clrMap')),
      });
    }
    const mc = masterCache.get(masterPath);
    masterXml = mc.xml;
    masterRels = mc.rels;
    masterPhIndex = mc.phIndex;
    masterTxStyles = mc.txStyles;
    themeData = mc.theme;
    clrMap = mc.clrMap;
  }

  const clrMapOvr = slideXml.child('clrMapOvr')?.child('overrideClrMapping');
  if (clrMapOvr) clrMap = parseClrMap(clrMapOvr);

  const makeCtx = (partRels) => ({
    files,
    rels: partRels,
    themeColors: themeData.themeColors,
    majorFont: themeData.majorFont,
    minorFont: themeData.minorFont,
    fillStyles: themeData.fillStyles,
    bgFillStyles: themeData.bgFillStyles,
    lnStyles: themeData.lnStyles,
    clrMap,
    tableStyles,
    layoutPhIndex,
    masterPhIndex,
    masterTxStyles,
    defaultTextStyle,
    slideNumber: i + 1,
    slideMedia,
    mediaIndex,
    warnings,
  });

  const defs = [];
  const idPrefix = `s${i + 1}`;
  const slideCtx = makeCtx(slideRels);
  const layoutCtx = makeCtx(layoutRels);
  const masterCtx = makeCtx(masterRels);

  const bgSvg =
    renderBackground(slideXml.child('cSld')?.child('bg'), slideW, slideH, slideCtx, defs, `${idPrefix}_sbg`) ||
    renderBackground(layoutXml?.child('cSld')?.child('bg'), slideW, slideH, layoutCtx, defs, `${idPrefix}_lbg`) ||
    renderBackground(masterXml?.child('cSld')?.child('bg'), slideW, slideH, masterCtx, defs, `${idPrefix}_mbg`) ||
    bgRectHtml(slideW, slideH, 'fill="#ffffff"');

  let masterSvg = '';
  if (masterXml && slideXml.attr('showMasterSp') !== '0' && layoutXml?.attr('showMasterSp') !== '0') {
    masterSvg = renderSpTree(masterXml.child('cSld')?.child('spTree'), masterCtx, defs, `${idPrefix}_m`, true);
  }
  let layoutSvg = '';
  if (layoutXml && slideXml.attr('showMasterSp') !== '0') {
    layoutSvg = renderSpTree(layoutXml.child('cSld')?.child('spTree'), layoutCtx, defs, `${idPrefix}_l`, true);
  }

  const slideSpSvg = renderSpTree(slideXml.child('cSld')?.child('spTree'), slideCtx, defs, idPrefix, false);

  const defsBlock = defs.length ? `<defs>${defs.join('')}</defs>` : '';
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${fmt(slideW)} ${fmt(slideH)}" preserveAspectRatio="none" width="100%" height="100%" shape-rendering="geometricPrecision">${defsBlock}${bgSvg}${masterSvg}${layoutSvg}${slideSpSvg}</svg>`;

  return {
    svg,
    hidden: slideXml.attr('show') === '0',
    notes: extractNotesText(files, slideRels),
  };
}

/** Returns a data: URI for a registered media entry (standalone / export use). */
function mediaToDataUri(files, entry) {
  const buf = entry ? files.get(entry.path) : null;
  return buf ? `data:${entry.mime};base64,${buf.toString('base64')}` : '';
}

/**
 * Renders a PPTX buffer or file path into an array of standalone SVG slides (images inlined as data URIs)
 * + embedded font CSS. Kept for scripts/tests; the editor uses PptxRenderSession for incremental updates.
 * @param {string|Buffer} input
 */
function renderPptxToSvgs(input) {
  const buf = Buffer.isBuffer(input) ? input : fs.readFileSync(input);
  const session = new PptxRenderSession();
  const res = session.render(buf);
  const uriCache = new Map();
  const inline = (svg) =>
    svg.replace(MEDIA_TOKEN_RE, (m, id) => {
      if (!uriCache.has(id)) uriCache.set(id, mediaToDataUri(res.files, res.media.get(id)));
      return uriCache.get(id);
    });
  return {
    widthPt: res.widthPt,
    heightPt: res.heightPt,
    slides: res.slides.map((sl) => ({ index: sl.index, svg: inline(sl.svg), hidden: sl.hidden, notes: sl.notes })),
    embeddedFontCss: embeddedFontsToCss(res.fonts),
    elapsedMs: res.elapsedMs,
    warnings: res.warnings,
  };
}

// ---------- Spreadsheet drawings (xl/drawings/drawingN.xml) ----------

/**
 * Builds the rendering context the DrawingML functions expect, for a part outside a slide (a spreadsheet
 * drawing or chart): theme colours/fonts, the default colour map and the part's relationships.
 */
function createPartContext({ files, partPath, themeXml, mediaIndex, partMedia, warnings }) {
  const theme = parseTheme(themeXml);
  return {
    files,
    rels: readRels(files, partPath),
    themeColors: theme.themeColors,
    majorFont: theme.majorFont,
    minorFont: theme.minorFont,
    fillStyles: theme.fillStyles,
    bgFillStyles: theme.bgFillStyles,
    lnStyles: theme.lnStyles,
    clrMap: parseClrMap(null),
    tableStyles: new Map(),
    layoutPhIndex: null,
    masterPhIndex: null,
    masterTxStyles: null,
    defaultTextStyle: null,
    slideNumber: 1,
    slideMedia: partMedia,
    mediaIndex,
    warnings,
  };
}

/**
 * Renders one drawing object (shape, picture, group, chart, connector...) stretched onto a target
 * rectangle given in points, as a standalone SVG (0,0 = top-left of the rectangle). The spreadsheet's
 * cell anchor is authoritative for the position/size; the object's own xfrm only matters inside groups.
 */
function renderDrawingObject(node, ctx, widthPt, heightPt, idPrefix) {
  const defs = [];
  const target = (raw) => ({ x: 0, y: 0, w: widthPt, h: heightPt, rot: raw ? raw.rot : 0 });
  let body = '';
  if (node.local === 'graphicFrame' && !node.child('xfrm')?.child('ext')) {
    // Spreadsheet graphic frames often carry an empty xfrm: give the chart the anchor rectangle
    const graphicData = node.child('graphic')?.child('graphicData');
    if (graphicData?.child('chart')) {
      const chartNode = graphicData.child('chart');
      const rId = chartNode.attr('r:id') || chartNode.attr('id');
      const rel = rId ? ctx.rels.get(rId) : null;
      if (rel && rel.target && !rel.external) {
        const chartXml = getXmlPart(ctx.files, rel.target);
        if (chartXml) {
          const chartCtx = { ...ctx, rels: readRels(ctx.files, rel.target) };
          body = renderChart(chartXml, 0, 0, widthPt, heightPt, chartCtx, defs, `${idPrefix}_ch`);
        }
      }
    }
  } else {
    body = renderTreeChild(node, ctx, defs, idPrefix, target);
  }
  if (!body) return '';
  const defsBlock = defs.length ? `<defs>${defs.join('')}</defs>` : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${fmt(widthPt)} ${fmt(heightPt)}" preserveAspectRatio="none" width="100%" height="100%" overflow="visible" shape-rendering="geometricPrecision">${defsBlock}${body}</svg>`;
}

module.exports = {
  PptxRenderSession,
  renderPptxToSvgs,
  getLocalFonts,
  MEDIA_TOKEN_RE,
  cssString,
  // Shared building blocks used by the spreadsheet renderer
  createPartContext,
  renderDrawingObject,
  resolveAlternateContent,
  readRels,
  getXmlPart,
  resolveRelTarget,
  findRelByType,
  parseTheme,
  escapeHtml,
  applyColorModifiers,
  hexToRgb,
  rgbToHsl,
  hslToRgb,
  rgbToHex,
  emuToPt,
  fmt,
  getMediaRef,
  resolveBlipMedia,
  renderChart,
};
