'use strict';

// Office Math (OMML, m:oMath) -> MathML Core, which Chromium renders natively.

function esc(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
}

const OPERATORS = new Set('+-=<>±∓×÷·∙√∑∏∫∮∂∇≤≥≠≈≡∼≃≅∝∞→←↔⇒⇐⇔∈∉⊂⊃⊆⊇∪∩∧∨¬∀∃∅|/\\,;:!()[]{}⟨⟩−…⋯'.split(''));
const LARGE_OPS = new Set(['∑', '∏', '∐', '∫', '∬', '∭', '∮', '∯', '∰', '⋃', '⋂', '⋁', '⋀', '⨁', '⨂', '⨀']);

function chrAttr(node, name, fallback) {
  const c = node && node.child(name);
  if (!c) return fallback;
  const v = c.attr('val');
  return v === undefined ? fallback : v;
}

function propOn(pr, name) {
  const c = pr && pr.child(name);
  if (!c) return false;
  const v = c.attr('val');
  return v === undefined || v === '1' || v === 'on' || v === 'true';
}

/** Splits a math run's text into MathML tokens (identifiers, numbers, operators). */
function tokens(text, normalText) {
  if (normalText) return `<mtext>${esc(text)}</mtext>`;
  let out = '';
  const re = /(\d+(?:[.,]\d+)*)|(\s+)|([\p{L}\p{M}])|(.)/gsu;
  let m;
  while ((m = re.exec(text))) {
    if (m[1]) out += `<mn>${esc(m[1])}</mn>`;
    else if (m[2]) out += `<mspace width="${0.28 * m[2].length}em"/>`;
    else if (m[3]) out += `<mi>${esc(m[3])}</mi>`;
    else {
      const ch = m[4] === '-' ? '−' : m[4];
      if (OPERATORS.has(ch) || LARGE_OPS.has(ch)) out += `<mo>${esc(ch)}</mo>`;
      else out += `<mi>${esc(ch)}</mi>`;
    }
  }
  return out;
}

function row(node, ctx) {
  if (!node) return '<mrow></mrow>';
  return `<mrow>${children(node, ctx)}</mrow>`;
}

function children(node, ctx) {
  let out = '';
  for (const c of node.children) out += convert(c, ctx);
  return out;
}

function convert(n, ctx) {
  switch (n.local) {
    case 'r': {
      let text = '';
      for (const c of n.children) {
        if (c.local === 't') text += c.text;
        else if (c.local === 'tab') text += ' ';
        else if (c.local === 'br') text += ' ';
      }
      if (!text) return '';
      // m:r carries both w:rPr (font) and m:rPr (math style): only the latter matters here
      const rPr = n.children.find((c) => c.local === 'rPr' && !/^w\d*:/.test(c.tag)) || null;
      const normal = propOn(rPr, 'nor');
      const sty = chrAttr(rPr, 'sty', null);
      let inner = tokens(text, normal);
      if (sty === 'b' || sty === 'bi') inner = `<mstyle mathvariant="${sty === 'b' ? 'bold' : 'bold-italic'}">${inner}</mstyle>`;
      else if (sty === 'p') inner = inner.replace(/<mi>/g, '<mi mathvariant="normal">');
      return inner;
    }
    case 'f': {
      const pr = n.child('fPr');
      const type = chrAttr(pr, 'type', 'bar');
      const num = row(n.child('num'), ctx);
      const den = row(n.child('den'), ctx);
      if (type === 'lin') return `<mrow>${num}<mo>/</mo>${den}</mrow>`;
      if (type === 'skw') return `<mrow>${num}<mo>⁄</mo>${den}</mrow>`;
      return `<mfrac${type === 'noBar' ? ' linethickness="0"' : ''}>${num}${den}</mfrac>`;
    }
    case 'sSup':
      return `<msup>${row(n.child('e'), ctx)}${row(n.child('sup'), ctx)}</msup>`;
    case 'sSub':
      return `<msub>${row(n.child('e'), ctx)}${row(n.child('sub'), ctx)}</msub>`;
    case 'sSubSup':
      return `<msubsup>${row(n.child('e'), ctx)}${row(n.child('sub'), ctx)}${row(n.child('sup'), ctx)}</msubsup>`;
    case 'sPre':
      return `<mmultiscripts>${row(n.child('e'), ctx)}<mprescripts/>${row(n.child('sub'), ctx)}${row(n.child('sup'), ctx)}</mmultiscripts>`;
    case 'rad': {
      const pr = n.child('radPr');
      const deg = n.child('deg');
      if (propOn(pr, 'degHide') || !deg || !deg.children.length) return `<msqrt>${row(n.child('e'), ctx)}</msqrt>`;
      return `<mroot>${row(n.child('e'), ctx)}${row(deg, ctx)}</mroot>`;
    }
    case 'd': {
      const pr = n.child('dPr');
      const beg = chrAttr(pr, 'begChr', '(');
      const end = chrAttr(pr, 'endChr', ')');
      const sep = chrAttr(pr, 'sepChr', '|');
      const parts = n.childrenOf('e').map((e) => row(e, ctx));
      const inner = parts.join(`<mo>${esc(sep)}</mo>`);
      return `<mrow>${beg ? `<mo fence="true">${esc(beg)}</mo>` : ''}${inner}${end ? `<mo fence="true">${esc(end)}</mo>` : ''}</mrow>`;
    }
    case 'nary': {
      const pr = n.child('naryPr');
      const chr = chrAttr(pr, 'chr', '∫');
      const limLoc = chrAttr(pr, 'limLoc', chr === '∫' || chr === '∮' ? 'subSup' : 'undOvr');
      const subHide = propOn(pr, 'subHide');
      const supHide = propOn(pr, 'supHide');
      const op = `<mo largeop="true" movablelimits="false">${esc(chr)}</mo>`;
      const sub = subHide ? null : row(n.child('sub'), ctx);
      const sup = supHide ? null : row(n.child('sup'), ctx);
      let base;
      const under = limLoc === 'undOvr';
      if (sub && sup) base = under ? `<munderover>${op}${sub}${sup}</munderover>` : `<msubsup>${op}${sub}${sup}</msubsup>`;
      else if (sub) base = under ? `<munder>${op}${sub}</munder>` : `<msub>${op}${sub}</msub>`;
      else if (sup) base = under ? `<mover>${op}${sup}</mover>` : `<msup>${op}${sup}</msup>`;
      else base = op;
      return `<mrow>${base}${row(n.child('e'), ctx)}</mrow>`;
    }
    case 'func':
      return `<mrow>${row(n.child('fName'), ctx)}<mo>&#x2061;</mo>${row(n.child('e'), ctx)}</mrow>`;
    case 'acc': {
      const chr = chrAttr(n.child('accPr'), 'chr', '̂');
      const map = { '̂': '^', '̃': '~', '̄': '¯', '̅': '¯', '̇': '˙', '̈': '¨', '⃗': '→', '́': '´', '̀': '`', '̌': 'ˇ', '̆': '˘' };
      return `<mover accent="true">${row(n.child('e'), ctx)}<mo>${esc(map[chr] || chr)}</mo></mover>`;
    }
    case 'bar': {
      const pos = chrAttr(n.child('barPr'), 'pos', 'top');
      return pos === 'bot' ? `<munder>${row(n.child('e'), ctx)}<mo>_</mo></munder>` : `<mover accent="true">${row(n.child('e'), ctx)}<mo>¯</mo></mover>`;
    }
    case 'groupChr': {
      const pr = n.child('groupChrPr');
      const chr = chrAttr(pr, 'chr', '⏟');
      const pos = chrAttr(pr, 'pos', 'bot');
      return pos === 'top' ? `<mover>${row(n.child('e'), ctx)}<mo>${esc(chr)}</mo></mover>` : `<munder>${row(n.child('e'), ctx)}<mo>${esc(chr)}</mo></munder>`;
    }
    case 'limLow':
      return `<munder>${row(n.child('e'), ctx)}${row(n.child('lim'), ctx)}</munder>`;
    case 'limUpp':
      return `<mover>${row(n.child('e'), ctx)}${row(n.child('lim'), ctx)}</mover>`;
    case 'm': {
      const rows = n.childrenOf('mr').map((mr) => `<mtr>${mr.childrenOf('e').map((e) => `<mtd>${row(e, ctx)}</mtd>`).join('')}</mtr>`);
      return `<mtable>${rows.join('')}</mtable>`;
    }
    case 'eqArr': {
      const rows = n.childrenOf('e').map((e) => `<mtr><mtd>${row(e, ctx)}</mtd></mtr>`);
      return `<mtable columnalign="left">${rows.join('')}</mtable>`;
    }
    case 'box':
    case 'phant':
      return row(n.child('e'), ctx);
    case 'borderBox':
      return `<mrow style="border:1px solid currentColor;padding:1px">${row(n.child('e'), ctx)}</mrow>`;
    case 'e':
    case 'num':
    case 'den':
    case 'sub':
    case 'sup':
    case 'deg':
    case 'lim':
    case 'fName':
      return row(n, ctx);
    case 'oMath':
      return children(n, ctx);
    default:
      // Properties (…Pr), control props and unknown wrappers: render their content if any
      if (/Pr$/.test(n.local)) return '';
      return n.children.length ? children(n, ctx) : '';
  }
}

/** One m:oMath -> <math>. `display` for equations alone on their line (m:oMathPara). */
function ommlToMathml(oMath, display = false) {
  const body = children(oMath, {});
  return `<math${display ? ' display="block"' : ''}><mrow>${body}</mrow></math>`;
}

/** Plain text of an equation (search, word count). */
function ommlText(oMath) {
  return oMath.findAll('t').map((t) => t.text).join('');
}

module.exports = { ommlToMathml, ommlText };
