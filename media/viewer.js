(function () {
  'use strict';

  const vscode = acquireVsCodeApi();
  const $ = (id) => document.getElementById(id);
  const PX = 96 / 72; // CSS px per pt

  const elFonts = $('local-fonts');
  const elModelCss = $('model-css');
  const elSidebar = $('sidebar');
  const elOutline = $('outlineList');
  const elViewport = $('viewport');
  const elPages = $('pages');
  const elMeasure = $('measure');
  const elOverlay = $('overlay');
  const elOverlayText = $('overlayText');
  const elTooltip = $('tooltip');
  const btnRetry = $('btnRetry');
  const btnSidebar = $('btnSidebar');
  const btnPrev = $('btnPrev');
  const btnNext = $('btnNext');
  const pageInput = $('pageInput');
  const pageTotal = $('pageTotal');
  const btnZoomOut = $('btnZoomOut');
  const btnZoomIn = $('btnZoomIn');
  const btnZoomMenu = $('btnZoomMenu');
  const zoomValue = $('zoomValue');
  const zoomMenu = $('zoomMenu');
  const btnMarkup = $('btnMarkup');
  const markupMenu = $('markupMenu');
  const btnLang = $('btnLang');
  const langMenu = $('langMenu');
  const langCurrent = $('langCurrent');
  const btnOpenWord = $('btnOpenWord');
  const stPage = $('stPage');
  const stWords = $('stWords');
  const stSection = $('stSection');

  // ---------- i18n ----------
  const I18N = window.DocxI18n;
  const root = document.documentElement;
  const i18n = {
    lang: root.dataset.lang || I18N.FALLBACK,
    setting: root.dataset.langSetting || 'auto',
    vscodeLang: root.dataset.vscodeLang || I18N.FALLBACK,
    overlayKey: 'loading',
  };
  const t = (key, vars) => I18N.t(i18n.lang, key, vars);
  const escapeHtml = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);

  const saved = vscode.getState() || {};
  const state = {
    model: null,
    rev: null,
    pages: [],
    current: 0,
    zoomMode: saved.zoomMode || 'auto', // 'auto' (fit width, at most 100%), 'width', 'page' or a number
    zoom: 1,
    sidebarOpen: saved.sidebarOpen !== undefined ? !!saved.sidebarOpen : false,
    markup: saved.markup || 'simple', // simple | all | none
    hasMarkup: false,
    blockHashes: new Set(),
    flashBlocks: new Set(),
    flashUntil: 0,
    layoutSeq: 0,
  };

  function persist() {
    vscode.setState({ zoomMode: state.zoomMode, sidebarOpen: state.sidebarOpen, markup: state.markup });
  }

  function applyI18n() {
    root.lang = i18n.lang;
    document.querySelectorAll('[data-i18n]').forEach((el) => {
      el.textContent = t(el.dataset.i18n);
    });
    document.querySelectorAll('[data-i18n-title]').forEach((el) => {
      el.title = t(el.dataset.i18nTitle);
    });
    document.querySelectorAll('[data-i18n-aria]').forEach((el) => {
      el.setAttribute('aria-label', t(el.dataset.i18nAria));
    });
    if (i18n.overlayKey) elOverlayText.textContent = t(i18n.overlayKey);
    const meta = I18N.LANGUAGES.find((l) => l.code === i18n.lang);
    langCurrent.textContent = meta ? meta.short : i18n.lang.toUpperCase();
    buildLangMenu();
    buildMarkupMenu();
    updateZoomLabel();
    updateStatus();
  }

  function buildLangMenu() {
    const auto = i18n.setting === 'auto';
    const vsMeta = I18N.LANGUAGES.find((l) => l.code === i18n.vscodeLang);
    const items = [{ value: 'auto', label: t('languageAuto'), hint: vsMeta ? vsMeta.short : '', selected: auto }].concat(
      I18N.LANGUAGES.map((l) => ({ value: l.code, label: l.name, hint: l.code.toUpperCase(), selected: !auto && i18n.setting === l.code }))
    );
    langMenu.innerHTML = items
      .map(
        (it) =>
          `<button role="option" data-lang="${it.value}" aria-selected="${it.selected}" class="${it.selected ? 'selected' : ''}${it.value === 'auto' ? ' auto' : ''}">` +
          `<span class="lang-check">${it.selected ? '✓' : ''}</span><span class="lang-name">${escapeHtml(it.label)}</span><span class="lang-code">${escapeHtml(it.hint)}</span></button>`
      )
      .join('');
  }

  function buildMarkupMenu() {
    markupMenu.innerHTML = ['simple', 'all', 'none']
      .map((m) => `<button data-markup="${m}" class="${state.markup === m ? 'selected' : ''}"><span>${escapeHtml(t(`markup_${m}`))}</span></button>`)
      .join('');
  }

  function setLanguage(setting) {
    i18n.setting = setting;
    i18n.lang = I18N.resolve(setting, i18n.vscodeLang);
    applyI18n();
    vscode.postMessage({ type: 'setLanguage', language: setting });
  }

  function closeMenus(except) {
    if (except !== langMenu) {
      langMenu.classList.add('hidden');
      btnLang.classList.remove('open');
      btnLang.setAttribute('aria-expanded', 'false');
    }
    if (except !== zoomMenu) {
      zoomMenu.classList.add('hidden');
      btnZoomMenu.classList.remove('open');
    }
    if (except !== markupMenu) {
      markupMenu.classList.add('hidden');
      btnMarkup.classList.remove('open');
    }
  }

  function toggleMenu(menu, btn) {
    closeMenus(menu);
    const hidden = menu.classList.toggle('hidden');
    btn.classList.toggle('open', !hidden);
  }

  btnLang.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleMenu(langMenu, btnLang);
    btnLang.setAttribute('aria-expanded', String(!langMenu.classList.contains('hidden')));
  });
  langMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-lang]');
    if (!btn) return;
    e.stopPropagation();
    closeMenus();
    setLanguage(btn.dataset.lang);
  });
  btnZoomMenu.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleMenu(zoomMenu, btnZoomMenu);
  });
  zoomMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-zoom]');
    if (!btn) return;
    const v = btn.dataset.zoom;
    setZoomMode(v === 'width' || v === 'page' ? v : parseFloat(v));
    closeMenus();
  });
  btnMarkup.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleMenu(markupMenu, btnMarkup);
  });
  markupMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-markup]');
    if (!btn) return;
    closeMenus();
    if (state.markup === btn.dataset.markup) return;
    state.markup = btn.dataset.markup;
    persist();
    buildMarkupMenu();
    applyMarkupClasses();
    // Deleted text appears or disappears: the pages change
    if (state.model) relayout(true);
  });
  document.addEventListener('click', () => closeMenus());

  function applyMarkupClasses() {
    document.body.classList.toggle('markup', state.markup === 'all');
    document.body.classList.toggle('no-comments', state.markup === 'none');
  }

  // ---------- Media ----------
  const mediaUrls = new Map();
  const MEDIA_TOKEN_RE = /pptx-media:([0-9a-f]+_[0-9]+)/g;

  function registerMedia(list) {
    for (const m of list || []) {
      if (!m || mediaUrls.has(m.id) || !m.bytes) continue;
      mediaUrls.set(m.id, URL.createObjectURL(new Blob([m.bytes], { type: m.mime || 'image/png' })));
    }
  }

  function releaseUnusedMedia(inUse) {
    if (!Array.isArray(inUse)) return;
    const keep = new Set(inUse);
    for (const [id, url] of mediaUrls) {
      if (!keep.has(id)) {
        URL.revokeObjectURL(url);
        mediaUrls.delete(id);
      }
    }
  }

  const resolveMedia = (s) => String(s || '').replace(MEDIA_TOKEN_RE, (m, id) => mediaUrls.get(id) || m);

  // ---------- Overlay ----------
  function showLoading(key) {
    elOverlay.classList.remove('hidden', 'error');
    i18n.overlayKey = key || 'loading';
    elOverlayText.textContent = t(i18n.overlayKey);
    btnRetry.classList.add('hidden');
  }

  function showError(msg, code) {
    elOverlay.classList.remove('hidden');
    elOverlay.classList.add('error');
    const key = code ? `err${code}` : null;
    const known = key && t(key) !== key;
    i18n.overlayKey = known ? key : msg ? null : 'error';
    elOverlayText.textContent = known ? t(key) : msg || t('error');
    btnRetry.classList.remove('hidden');
  }

  function hideOverlay() {
    elOverlay.classList.add('hidden');
    elOverlay.classList.remove('error');
  }

  btnRetry.addEventListener('click', () => {
    showLoading();
    vscode.postMessage({ type: 'reload' });
  });

  // ---------- Geometry helpers ----------
  const px2pt = (v) => v / PX;

  function sectionGeom(s) {
    const bodyW = s.pgW - s.mar.l - s.mar.r;
    const n = Math.max(1, s.cols.n || 1);
    const cols = [];
    if (s.cols.widths && s.cols.widths.length) {
      let x = s.mar.l;
      for (let i = 0; i < n; i++) {
        const c = s.cols.widths[i] || s.cols.widths[s.cols.widths.length - 1];
        cols.push({ x, w: c.w });
        x += c.w + (c.space || 0);
      }
    } else {
      const w = (bodyW - s.cols.space * (n - 1)) / n;
      for (let i = 0; i < n; i++) cols.push({ x: s.mar.l + i * (w + s.cols.space), w });
    }
    return { bodyW, cols };
  }

  function formatPageNumber(n, fmt) {
    switch (fmt) {
      case 'upperRoman':
      case 'ROMAN':
        return roman(n);
      case 'lowerRoman':
      case 'roman':
        return roman(n).toLowerCase();
      case 'upperLetter':
      case 'ALPHABETIC':
        return letters(n);
      case 'lowerLetter':
      case 'alphabetic':
        return letters(n).toLowerCase();
      default:
        return String(n);
    }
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
    return String.fromCharCode(65 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
  }

  // ---------- Font metrics ----------

  /** Normal line height (Word's single spacing) of every font used, measured with the fonts actually rendered. */
  function measureFontMetrics(model) {
    const box = document.createElement('div');
    box.style.cssText = 'position:absolute;left:-100000px;top:0;visibility:hidden';
    for (const f of model.fonts) {
      const d = document.createElement('div');
      d.className = f.cls;
      d.style.cssText = 'font-size:100px;line-height:normal;white-space:nowrap;display:block';
      d.textContent = 'XgÉy';
      box.appendChild(d);
    }
    document.body.appendChild(box);
    const css = [];
    [...box.children].forEach((d, i) => {
      const h = d.getBoundingClientRect().height / 100;
      if (h > 0.5 && h < 3) css.push(`--nlh-${model.fonts[i].cls}:${h.toFixed(4)}`);
    });
    box.remove();
    return `:root{${css.join(';')}}`;
  }

  async function waitForFonts(model) {
    const loads = [];
    for (const f of model.fonts) {
      const fam = `'${String(f.family).replace(/'/g, '')}'`;
      for (const w of ['400', '700']) loads.push(document.fonts.load(`${w} 16px ${fam}`).catch(() => {}));
    }
    await Promise.race([Promise.all(loads).then(() => document.fonts.ready), new Promise((r) => setTimeout(r, 2500))]);
  }

  // ---------- Tabs ----------

  function parseStops(p) {
    const s = p.dataset.t;
    if (!s) return [];
    return s.split(' ').map((tok) => {
      const m = /^([lcrdb])(-?[\d.]+)([dhumn]?)$/.exec(tok);
      return m ? { a: m[1], pos: parseFloat(m[2]), ld: m[3] || '' } : null;
    }).filter((x) => x && x.a !== 'b');
  }

  function segmentWidth(tab, next, p, lineTop, lineBottom, decimal) {
    const range = document.createRange();
    range.setStartAfter(tab);
    if (next) range.setEndBefore(next);
    else range.setEnd(p, p.childNodes.length);
    if (decimal) {
      // Decimal tab: align on the first separator
      const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);
      let node;
      while ((node = walker.nextNode())) {
        if (!range.intersectsNode(node)) continue;
        const idx = node.data.search(/[.,]/);
        if (idx >= 0) {
          const start = node === range.startContainer ? range.startOffset : 0;
          if (idx >= start) {
            range.setEnd(node, idx);
            break;
          }
        }
      }
    }
    let l = Infinity;
    let r = -Infinity;
    for (const rc of range.getClientRects()) {
      if (rc.width <= 0) continue;
      if (rc.bottom < lineTop || rc.top > lineBottom) continue;
      l = Math.min(l, rc.left);
      r = Math.max(r, rc.right);
    }
    return r > l ? r - l : 0;
  }

  const LEADER_CH = { d: '.', h: '-', m: '·', u: '_' };

  function layoutParaTabs(p, tabStop) {
    const tabs = [...p.querySelectorAll('.tab')].filter((x) => x.closest('.p') === p);
    if (!tabs.length) return;
    for (const tb of tabs) {
      tb.style.width = '0px';
      tb.textContent = '';
      tb.classList.remove('ld');
    }
    const cs = getComputedStyle(p);
    const pr = p.getBoundingClientRect();
    const ml = parseFloat(cs.marginLeft) || 0;
    const mr = parseFloat(cs.marginRight) || 0;
    const colLeft = pr.left - ml;
    const colW = px2pt(pr.width + ml + mr);
    const indL = parseFloat(p.dataset.il) || 0;
    const stops = parseStops(p);
    for (let i = 0; i < tabs.length; i++) {
      const tb = tabs[i];
      const rc = tb.getBoundingClientRect();
      const x = px2pt(rc.left - colLeft);
      let stop = null;
      if (tb.dataset.pa) {
        const a = tb.dataset.pa;
        stop = { a: a === 'center' ? 'c' : a === 'right' ? 'r' : 'l', pos: a === 'center' ? colW / 2 : a === 'right' ? colW : 0, ld: tb.dataset.pl || '' };
      } else {
        for (const s of stops) {
          if (s.pos > x + 0.4) {
            stop = s;
            break;
          }
        }
        if (indL > x + 0.4 && (!stop || indL < stop.pos)) stop = { a: 'l', pos: indL, ld: '' };
        if (!stop) {
          const d = tabStop > 1 ? tabStop : 36;
          stop = { a: 'l', pos: (Math.floor(x / d + 1e-6) + 1) * d, ld: '' };
        }
      }
      let w = stop.pos - x;
      if (stop.a === 'r' || stop.a === 'c' || stop.a === 'd') {
        const line = tb.closest('.r') || tb;
        const lr = line.getBoundingClientRect();
        const baseY = rc.top + rc.height / 2;
        const seg = segmentWidth(tb, tabs[i + 1] || null, p, Math.min(lr.top, baseY), Math.max(lr.bottom, baseY), stop.a === 'd');
        w -= stop.a === 'c' ? px2pt(seg) / 2 : px2pt(seg);
      }
      if (w < 0) w = 0;
      tb.style.width = `${w.toFixed(2)}pt`;
      if (stop.ld && w > 6) {
        const ch = LEADER_CH[stop.ld] || '.';
        tb.classList.add('ld');
        tb.textContent = ch.repeat(Math.ceil(w / 2.2) + 2);
        // Leaders end a little before the text that follows
        tb.style.textAlign = 'left';
        tb.style.paddingRight = '2.5pt';
      }
    }
  }

  function layoutTabs(rootEl, tabStop) {
    for (const p of rootEl.querySelectorAll('.p')) {
      if (p.querySelector('.tab')) layoutParaTabs(p, tabStop);
    }
  }

  // ---------- Measuring ----------

  function lineCuts(el) {
    if (el._cuts) return el._cuts;
    const top = el.getBoundingClientRect().top;
    const rects = [];
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    let node;
    while ((node = walker.nextNode())) {
      if (!node.data.length) continue;
      const parent = node.parentElement;
      if (parent && (parent.closest('.txbx') || parent.closest('.anc-fl') || parent.closest('.tab'))) continue;
      range.selectNodeContents(node);
      for (const r of range.getClientRects()) if (r.height > 0) rects.push({ top: r.top - top, bottom: r.bottom - top });
    }
    for (const d of el.querySelectorAll('.drw')) {
      if (d.closest('.anc-fl') || d.closest('.anc-tb')) continue;
      const r = d.getBoundingClientRect();
      rects.push({ top: r.top - top, bottom: r.bottom - top });
    }
    rects.sort((a, b) => a.top - b.top);
    const lines = [];
    for (const r of rects) {
      const last = lines[lines.length - 1];
      if (last && r.top < last.bottom - 1) {
        last.top = Math.min(last.top, r.top);
        last.bottom = Math.max(last.bottom, r.bottom);
      } else lines.push({ top: r.top, bottom: r.bottom });
    }
    const total = px2pt(el.getBoundingClientRect().height);
    const cuts = [0];
    for (let i = 0; i + 1 < lines.length; i++) cuts.push(px2pt((lines[i].bottom + lines[i + 1].top) / 2));
    cuts.push(total);
    el._cuts = cuts;
    return cuts;
  }

  function rowInfo(el) {
    if (el._rows) return el._rows;
    const table = el.querySelector(':scope > table');
    const top = el.getBoundingClientRect().top;
    const rows = table ? [...table.rows] : [];
    const info = rows.map((tr) => {
      const r = tr.getBoundingClientRect();
      return { top: px2pt(r.top - top), bottom: px2pt(r.bottom - top), hdr: tr.classList.contains('hdr'), cs: tr.dataset.cs === '1', nb: tr.dataset.nb === '1' };
    });
    let hdr = 0;
    while (hdr < info.length && info[hdr].hdr) hdr++;
    el._rows = { rows: info, hdr, total: px2pt(el.getBoundingClientRect().height) };
    return el._rows;
  }

  function anchorPoints(el) {
    if (el._anc) return el._anc;
    const r0 = el.getBoundingClientRect();
    el._anc = [...el.querySelectorAll('.anc[data-a]')].map((a) => {
      const r = a.getBoundingClientRect();
      return { id: Number(a.dataset.a), top: px2pt(r.top - r0.top), left: px2pt(r.left - r0.left) };
    });
    return el._anc;
  }

  // ---------- Layout ----------

  let relayoutTimer = null;
  function relayout(preserve) {
    if (relayoutTimer) clearTimeout(relayoutTimer);
    relayoutTimer = setTimeout(() => {
      relayoutTimer = null;
      safeLayout({ preserve });
    }, 80);
  }

  /** Layout that never leaves the loading screen up: a failure is shown with a retry button. */
  function safeLayout(opts) {
    return layoutDocument(opts).catch((err) => {
      console.error(err);
      if (!state.pages.length) showError(err && err.message ? err.message : String(err));
    });
  }

  /** Builds the measuring DOM for the whole document, then paginates it and renders the pages. */
  async function layoutDocument({ preserve = false } = {}) {
    const model = state.model;
    if (!model) return;
    const seq = ++state.layoutSeq;
    const keep = preserve ? capturePosition() : null;
    const tabStop = model.tabStop || 36;

    // Blocks (body + endnotes at the end of the document)
    const blocks = model.blocks.slice();
    if (model.endnotes && model.endnotes.length) {
      const sec = blocks.length ? blocks[blocks.length - 1].sec : 0;
      blocks.push({ k: 'p', h: '<div class="fn-sep"></div>', sb: 12, sa: 0, sec, x: 'en-sep' });
      for (const en of model.endnotes) blocks.push({ k: 'p', h: en.html, sb: 0, sa: 0, sec, x: `en-${en.n}` });
    }
    const sections = model.sections;
    const geoms = sections.map(sectionGeom);

    elMeasure.innerHTML = '';
    elModelCss.textContent = model.css;
    const secBoxes = sections.map((s, i) => {
      const d = document.createElement('div');
      d.className = 'msec';
      d.style.width = `${geoms[i].cols[0].w}pt`;
      elMeasure.appendChild(d);
      return d;
    });
    const blockEls = blocks.map((b, i) => {
      const d = document.createElement('div');
      d.className = 'blk';
      d.dataset.b = String(i);
      d.innerHTML = resolveMedia(b.h);
      secBoxes[Math.min(b.sec, secBoxes.length - 1)].appendChild(d);
      return d;
    });

    await waitForFonts(model);
    if (seq !== state.layoutSeq) return;
    elModelCss.textContent = `${model.css}\n${measureFontMetrics(model)}`;

    layoutTabs(elMeasure, tabStop);
    const heights = blockEls.map((el) => px2pt(el.getBoundingClientRect().height));

    // Header / footer heights per part and width (fields filled with typical values)
    const hfCache = new Map();
    const hfHeight = (path, widthPt) => {
      if (!path || model.parts[path] === undefined) return 0;
      const key = `${path}|${widthPt}`;
      if (hfCache.has(key)) return hfCache.get(key);
      const d = buildHf(path, widthPt, { page: '9', pages: '99', secPages: '99' }, tabStop);
      const h = px2pt(d.getBoundingClientRect().height);
      d.remove();
      hfCache.set(key, h);
      return h;
    };

    // Footnote heights at the column width of the referencing section
    const fnCache = new Map();
    const fnHeight = (num, widthPt) => {
      const key = `${num}|${widthPt}`;
      if (fnCache.has(key)) return fnCache.get(key);
      const d = document.createElement('div');
      d.style.width = `${widthPt}pt`;
      d.innerHTML = resolveMedia(model.footnotes[num] || '');
      elMeasure.appendChild(d);
      layoutTabs(d, tabStop);
      const h = px2pt(d.getBoundingClientRect().height);
      d.remove();
      fnCache.set(key, h);
      return h;
    };

    const pages = paginate({ model, blocks, blockEls, heights, sections, geoms, hfHeight, fnHeight });
    if (seq !== state.layoutSeq) return;

    // Page numbers: display numbers, per-section counts, bookmarks
    let num = 0;
    const secCounts = new Map();
    pages.forEach((pg, i) => {
      const s = sections[pg.sec];
      if (pg.secStart && s.pgNumStart !== null && s.pgNumStart !== undefined) num = s.pgNumStart;
      else num = i === 0 ? 1 : num + 1;
      pg.num = num;
      pg.label = formatPageNumber(num, s.pgNumFmt);
      secCounts.set(pg.sec, (secCounts.get(pg.sec) || 0) + 1);
    });
    const bmPage = new Map();
    const blockPage = new Map();
    pages.forEach((pg) => {
      for (const it of pg.items) if (!blockPage.has(it.i)) blockPage.set(it.i, pg);
    });
    blockEls.forEach((el, i) => {
      const pg = blockPage.get(i);
      if (!pg) return;
      for (const bm of el.querySelectorAll('a.bm[id]')) if (!bmPage.has(bm.id)) bmPage.set(bm.id, pg.label);
    });
    // Fields that depend on the pagination, in the measured blocks (cloned into the pages below)
    blockEls.forEach((el, i) => {
      const flds = el.querySelectorAll('.fld');
      if (!flds.length) return;
      const pg = blockPage.get(i);
      let touched = false;
      for (const f of flds) {
        const v = fieldValue(f, { page: pg ? pg.label : '', pages: String(pages.length), secPages: pg ? String(secCounts.get(pg.sec)) : '' }, bmPage);
        if (v !== null) touched = setFieldText(f, v) || touched;
      }
      if (touched) layoutTabs(el, tabStop);
    });

    renderPages(pages, { model, blocks, blockEls, sections, geoms, secCounts, tabStop });
    state.pages = pages;
    elMeasure.innerHTML = '';

    pageTotal.textContent = String(pages.length);
    pageInput.max = String(pages.length);
    pageInput.style.width = `calc(${String(pages.length).length}ch + 18px)`;
    applyZoom();
    if (keep) restorePosition(keep);
    else if (!preserve) elViewport.scrollTop = 0;
    updateCurrentPage();
    hideOverlay();
  }

  function fieldValue(f, vals, bmPage) {
    switch (f.dataset.f) {
      case 'PAGE':
        return vals.page ? formatField(vals.page, f.dataset.fmt) : null;
      case 'NUMPAGES':
        return formatField(vals.pages, f.dataset.fmt);
      case 'SECTIONPAGES':
        return vals.secPages ? formatField(vals.secPages, f.dataset.fmt) : null;
      case 'PAGEREF': {
        const v = bmPage.get(`bm-${f.dataset.bm}`);
        return v !== undefined ? v : null;
      }
      default:
        return null;
    }
  }

  function formatField(v, fmt) {
    const n = Number(v);
    if (!fmt || !Number.isFinite(n) || /^(MERGEFORMAT|Arabic|CHARFORMAT)$/i.test(fmt)) return String(v);
    return formatPageNumber(n, fmt);
  }

  /** Replaces a field result, keeping the formatting of its first run. Returns true when the text changed. */
  function setFieldText(f, text) {
    const runs = f.querySelectorAll('.r');
    if (!runs.length) {
      if (f.textContent === text) return false;
      f.textContent = text;
      return true;
    }
    if (runs[0].textContent === text && runs.length === 1) return false;
    runs[0].textContent = text;
    for (let i = 1; i < runs.length; i++) runs[i].remove();
    return true;
  }

  function buildHf(path, widthPt, vals, tabStop) {
    const d = document.createElement('div');
    d.className = 'hfm';
    d.style.width = `${widthPt}pt`;
    d.innerHTML = resolveMedia(state.model.parts[path] || '');
    for (const f of d.querySelectorAll('.fld')) {
      const v = fieldValue(f, vals, new Map());
      if (v !== null) setFieldText(f, v);
    }
    elMeasure.appendChild(d);
    layoutTabs(d, tabStop);
    return d;
  }

  /**
   * Splits the flow into pages and columns like Word: summed paragraph spacing, space before dropped at the top
   * of a page, widow/orphan control, keep-with-next chains, keep-lines-together, table rows (header rows
   * repeated), page and column breaks, section starts and footnotes at the bottom of the page.
   */
  function paginate({ model, blocks, blockEls, heights, sections, geoms, hfHeight, fnHeight }) {
    const pages = [];
    let page = null;
    let col = 0;
    let y = 0;
    let colTop = 0;
    let colItems = 0; // items placed in the current column
    let regionMax = 0; // lowest point reached in the current column region
    let prevSa = 0;
    let curSec = -1;
    let sectionStart = true;
    const snaps = new Map(); // block index -> state before it was placed (keep-with-next backtracking)

    const geom = () => geoms[curSec];
    const limit = () => page.bottom - page.fnH;

    function hfPart(set, secIdx, pageNoInSec, pageIndex) {
      const s = sections[secIdx];
      if (s.titlePg && pageNoInSec === 0) return set.first || null;
      if (model.evenOdd && (pageIndex + 1) % 2 === 0) return set.even || set.default || null;
      return set.default || null;
    }

    function newPage(secIdx, secStart) {
      const s = sections[secIdx];
      const idx = pages.length;
      const inSec = secStart ? 0 : page && page.sec === secIdx ? page.inSec + 1 : 0;
      const hdr = hfPart(s.hdr, secIdx, inSec, idx);
      const ftr = hfPart(s.ftr, secIdx, inSec, idx);
      const bodyW = s.pgW - s.mar.l - s.mar.r;
      const hH = hfHeight(hdr, bodyW);
      const fH = hfHeight(ftr, bodyW);
      page = {
        sec: secIdx,
        secStart: !!secStart,
        inSec,
        w: s.pgW,
        h: s.pgH,
        hdr,
        ftr,
        top: Math.max(s.mar.t, hdr ? s.mar.h + hH : 0),
        bottom: s.pgH - Math.max(s.mar.b, ftr ? s.mar.f + fH : 0),
        fnH: 0,
        fns: [],
        items: [],
        regions: [],
      };
      pages.push(page);
      col = 0;
      y = page.top;
      colTop = page.top;
      regionMax = page.top;
      colItems = 0;
      prevSa = 0;
      startRegion(secIdx);
    }

    function startRegion(secIdx) {
      page.regions.push({ sec: secIdx, top: colTop, bottom: page.bottom, cols: geoms[secIdx].cols });
    }

    function nextColumn() {
      const g = geom();
      if (col + 1 < g.cols.length) {
        col++;
        y = colTop;
        colItems = 0;
        prevSa = 0;
      } else newPage(curSec, false);
    }

    function footnoteNeed(b) {
      if (!b.fn || !b.fn.length) return 0;
      const w = geom().cols[col].w;
      let h = page.fns.length ? 0 : 12;
      for (const num of b.fn) h += fnHeight(num, w);
      return h;
    }

    function addFootnotes(b, i) {
      if (!b.fn || !b.fn.length) return;
      const w = geom().cols[col].w;
      if (!page.fns.length) page.fnH += 12;
      for (const num of b.fn) {
        page.fns.push({ num, i, w });
        page.fnH += fnHeight(num, w);
      }
    }

    function place(i, from, to, extra) {
      const c = geom().cols[col];
      page.items.push({ i, x: c.x, y, w: c.w, from, to, h: to - from, ...extra });
      y += to - from + (extra.hdrH || 0);
      regionMax = Math.max(regionMax, y);
      colItems++;
    }

    function snapshot(i) {
      snaps.set(i, { page, pagesLen: pages.length, items: page.items.length, fns: page.fns.length, fnH: page.fnH, y, col, colTop, colItems, regionMax, prevSa, regions: page.regions.length });
    }

    function restore(sn) {
      pages.length = sn.pagesLen;
      page = sn.page;
      page.items.length = sn.items;
      page.fns.length = sn.fns;
      page.fnH = sn.fnH;
      page.regions.length = sn.regions;
      y = sn.y;
      col = sn.col;
      colTop = sn.colTop;
      colItems = sn.colItems;
      regionMax = sn.regionMax;
      prevSa = sn.prevSa;
    }

    /** First block of the keep-with-next chain that ends just before block i, if it can move with it. */
    function chainStart(i) {
      let k = i;
      while (k - 1 >= 0 && blocks[k - 1].kn && snaps.has(k - 1)) {
        const sn = snaps.get(k - 1);
        if (sn.page !== page || sn.col !== col || sn.colItems === 0) break;
        k--;
      }
      // Moving the whole column content would loop forever
      if (k < i && snaps.get(k).colItems > 0) return k;
      return i;
    }

    let i = 0;
    let piece = null; // continuation of a split block: { line } or { row }
    let noChain = -1;
    let guard = 0;
    while (i < blocks.length) {
      if (++guard > blocks.length * 40 + 1000) break;
      const b = blocks[i];
      const el = blockEls[i];

      // Section starts
      if (b.sec !== curSec) {
        const s = sections[b.sec];
        const prevSec = curSec;
        curSec = b.sec;
        sectionStart = true;
        const prevS = prevSec >= 0 ? sections[prevSec] : null;
        const samePage = prevS && Math.abs(prevS.pgW - s.pgW) < 1 && Math.abs(prevS.pgH - s.pgH) < 1;
        if (!page) newPage(curSec, true);
        else if (s.type === 'continuous' && samePage) {
          // New column layout further down the same page
          colTop = Math.max(regionMax, y) + prevSa;
          regionMax = colTop;
          y = colTop;
          col = 0;
          colItems = 0;
          prevSa = 0;
          page.regions[page.regions.length - 1].bottom = colTop;
          startRegion(curSec);
        } else if (s.type === 'nextColumn' && samePage && geoms[curSec].cols.length > col + 1) {
          nextColumn();
        } else {
          newPage(curSec, true);
          if ((s.type === 'oddPage' && pages.length % 2 === 0) || (s.type === 'evenPage' && pages.length % 2 === 1)) {
            // Blank page so the section starts on the right side
            pages.pop();
            const blank = { ...page, items: [], fns: [], fnH: 0, blank: true };
            pages.push(blank);
            newPage(curSec, true);
          }
        }
      }

      if (!piece) {
        if (b.pb && page.items.length > 0) newPage(curSec, false);
        else if (b.cb && colItems > 0) nextColumn();
      }

      const h = heights[i];
      const atTop = colItems === 0;
      // Space before is dropped at the top of a page or column, except where a section starts
      const sb = piece ? 0 : atTop && !(sectionStart && page.secStart) ? 0 : b.sb;
      const gap = atTop ? sb : prevSa + sb;
      const avail = limit() - (y + gap);

      if (!piece) {
        snapshot(i);
        const need = footnoteNeed(b);
        if (h + need <= avail + 0.01) {
          y += gap;
          place(i, 0, h, {});
          addFootnotes(b, i);
          prevSa = b.sa;
          sectionStart = false;
          i++;
          continue;
        }
      }

      // Does not fit whole: split it, or move it to the next column / page
      if (b.k === 'p') {
        const cuts = lineCuts(el);
        const n = cuts.length - 1;
        const startLine = piece ? piece.line : 0;
        const base = cuts[startLine];
        let k = startLine;
        const need = piece ? 0 : footnoteNeed(b);
        while (k < n && cuts[k + 1] - base + need <= avail + 0.01) k++;
        let take = k - startLine;
        const remaining = n - startLine;
        if (b.kl && !piece && take < remaining) take = 0;
        if (!b.nw && remaining > 1) {
          if (take === 1 && startLine === 0) take = 0; // orphan
          if (remaining - take === 1 && take > 0) take--; // widow
          if (take === 1 && startLine === 0) take = 0;
        }
        if (take <= 0) {
          if (atTop) {
            // Nothing fits even on an empty column: place one line (or the rest) anyway
            take = Math.max(1, Math.min(remaining, k - startLine || 1));
          } else {
            if (!piece && noChain !== i) {
              const k0 = chainStart(i);
              if (k0 < i) {
                restore(snaps.get(k0));
                i = k0;
                noChain = k0;
                nextColumn();
                continue;
              }
            }
            nextColumn();
            continue;
          }
        }
        const endLine = startLine + take;
        if (!piece) y += gap;
        if (endLine >= n) {
          place(i, base, cuts[n], { split: true });
          if (!piece) addFootnotes(b, i);
          prevSa = b.sa;
          piece = null;
          sectionStart = false;
          i++;
        } else {
          place(i, base, cuts[endLine], { split: true });
          if (!piece) addFootnotes(b, i);
          piece = { line: endLine };
          sectionStart = false;
          nextColumn();
        }
        continue;
      }

      // Tables: split between rows, repeating header rows
      const info = rowInfo(el);
      const rows = info.rows;
      const startRow = piece ? piece.row : 0;
      const repeat = piece && info.hdr > 0 && startRow >= info.hdr;
      const hdrH = repeat ? rows[info.hdr - 1].bottom - rows[0].top : 0;
      const base = startRow === 0 ? 0 : rows[startRow].top;
      let r = startRow;
      while (r < rows.length) {
        const bottom = r === rows.length - 1 ? info.total : rows[r].bottom;
        if (bottom - base + hdrH <= avail + 0.01) r++;
        else break;
      }
      // Rows that must stay with the next one (vertical merges) and header rows
      while (r > startRow && r < rows.length && (rows[r - 1].nb || (r <= info.hdr && startRow === 0))) r--;
      if (r === startRow) {
        if (atTop) r = startRow + 1;
        else {
          if (!piece && noChain !== i) {
            const k0 = chainStart(i);
            if (k0 < i) {
              restore(snaps.get(k0));
              i = k0;
              noChain = k0;
              nextColumn();
              continue;
            }
          }
          nextColumn();
          continue;
        }
      }
      if (!piece) y += gap;
      const end = r >= rows.length ? info.total : rows[r].top;
      place(i, base, end, { rows: [startRow, r], repeat, hdrH });
      if (!piece) addFootnotes(b, i);
      sectionStart = false;
      if (r >= rows.length) {
        prevSa = 0;
        piece = null;
        i++;
      } else {
        piece = { row: r };
        nextColumn();
      }
    }
    if (!pages.length) newPage(0, true);
    return pages;
  }

  // ---------- Rendering ----------

  function renderPages(pages, { model, blocks, blockEls, sections, geoms, secCounts, tabStop }) {
    const frag = document.createDocumentFragment();
    // Changed blocks keep flashing across re-layouts (e.g. when a late font arrives)
    const changed = performance.now() < state.flashUntil ? state.flashBlocks : new Set();

    pages.forEach((pg, pi) => {
      const s = sections[pg.sec];
      const el = document.createElement('div');
      el.className = 'page';
      el.dataset.p = String(pi);
      el.style.width = `${pg.w}pt`;
      el.style.height = `${pg.h}pt`;
      el.style.containIntrinsicSize = `${pg.w * PX}px ${pg.h * PX}px`;
      if (model.bg) el.style.background = model.bg;

      const vals = { page: pg.label || String(pi + 1), pages: String(pages.length), secPages: String(secCounts.get(pg.sec) || 1) };
      const bodyW = s.pgW - s.mar.l - s.mar.r;
      if (pg.hdr) {
        const d = buildHf(pg.hdr, bodyW, vals, tabStop);
        d.className = 'hf';
        d.style.left = `${s.mar.l}pt`;
        d.style.top = `${s.mar.h}pt`;
        el.appendChild(d);
      }
      if (pg.ftr) {
        const d = buildHf(pg.ftr, bodyW, vals, tabStop);
        const h = px2pt(d.getBoundingClientRect().height);
        d.className = 'hf';
        d.style.left = `${s.mar.l}pt`;
        d.style.top = `${s.pgH - s.mar.f - h}pt`;
        el.appendChild(d);
      }

      for (const it of pg.items) {
        const src = blockEls[it.i];
        const f = document.createElement('div');
        f.className = 'frag';
        f.dataset.b = String(it.i);
        f.style.left = `${it.x}pt`;
        f.style.top = `${it.y}pt`;
        f.style.width = `${it.w}pt`;
        const clone = src.cloneNode(true);
        if (it.rows) {
          const table = clone.querySelector(':scope > table');
          const info = rowInfo(src);
          if (table) {
            const trs = [...table.rows];
            trs.forEach((tr, r) => {
              const keepHdr = it.repeat && r < info.hdr;
              if (!keepHdr && (r < it.rows[0] || r >= it.rows[1])) tr.remove();
            });
          }
          f.style.height = `${it.h + (it.hdrH || 0)}pt`;
        } else if (it.split) {
          f.classList.add('split');
          f.style.height = `${it.h}pt`;
          clone.style.top = `${-it.from}pt`;
        }
        // Live PAGE fields in the body
        for (const fl of clone.querySelectorAll('.fld[data-f="PAGE"]')) setFieldText(fl, formatField(vals.page, fl.dataset.fmt));
        f.appendChild(clone);
        if (changed.has(it.i)) f.classList.add('flash');
        el.appendChild(f);

        // Floating objects anchored in this piece
        const b = blocks[it.i];
        if (b.a && b.a.length) {
          for (const ap of anchorPoints(src)) {
            const inPiece = it.from === 0 ? ap.top < it.to + 0.5 : ap.top >= it.from - 0.5 && ap.top < it.to + 0.5;
            if (!inPiece) continue;
            const a = model.anchors[ap.id];
            if (a) el.appendChild(anchorBox(a, s, it, ap));
          }
        }
      }

      // Column separators
      for (const rg of pg.regions) {
        const rs = sections[rg.sec];
        if (!rs.cols.sep || rg.cols.length < 2) continue;
        const bottom = rg.bottom === pg.bottom ? pg.bottom - pg.fnH : rg.bottom;
        for (let c = 1; c < rg.cols.length; c++) {
          const prev = rg.cols[c - 1];
          const d = document.createElement('div');
          d.className = 'col-sep';
          d.style.left = `${(prev.x + prev.w + rg.cols[c].x) / 2}pt`;
          d.style.top = `${rg.top}pt`;
          d.style.height = `${Math.max(0, bottom - rg.top)}pt`;
          el.appendChild(d);
        }
      }

      // Footnotes
      if (pg.fns.length) {
        const area = document.createElement('div');
        area.className = 'fn-area';
        area.style.left = `${s.mar.l}pt`;
        area.style.top = `${pg.bottom - pg.fnH}pt`;
        area.style.width = `${pg.fns[0].w}pt`;
        area.innerHTML = `<div class="fn-sep"></div>${pg.fns.map((f) => `<div class="fn-item" data-fn="${f.num}">${resolveMedia(model.footnotes[f.num] || '')}</div>`).join('')}`;
        // Tabs need an unzoomed layout: lay them out in the measuring area, then move the notes in
        elMeasure.appendChild(area);
        layoutTabs(area, tabStop);
        el.appendChild(area);
      }

      // Page borders
      if (s.borders) {
        const d = document.createElement('div');
        d.className = 'pg-border';
        const sides = ['top', 'right', 'bottom', 'left'];
        const inset = {};
        for (const side of sides) {
          const bd = s.borders[side];
          if (s.bordersOffset === 'page') inset[side] = bd ? bd.space : 24;
          else {
            const m = side === 'top' ? s.mar.t : side === 'bottom' ? s.mar.b : side === 'left' ? s.mar.l : s.mar.r;
            inset[side] = m - (bd ? bd.space : 4);
          }
          if (bd) d.style[`border${side[0].toUpperCase()}${side.slice(1)}`] = bd.css;
        }
        d.style.left = `${inset.left}pt`;
        d.style.top = `${inset.top}pt`;
        d.style.right = `${inset.right}pt`;
        d.style.bottom = `${inset.bottom}pt`;
        el.appendChild(d);
      }
      frag.appendChild(el);
    });
    elPages.replaceChildren(frag);
  }

  function anchorBox(a, s, it, ap) {
    const d = document.createElement('div');
    d.className = `anc-box${a.behind ? ' behind' : ''}`;
    d.style.width = `${a.w}pt`;
    d.style.height = `${a.h}pt`;
    d.style.zIndex = a.behind ? '0' : '2';
    d.innerHTML = resolveMedia(a.html);
    const colX = it.x;
    const colW = it.w;
    // Horizontal reference box
    let hx = colX;
    let hw = colW;
    switch (a.posH.rel) {
      case 'page':
        hx = 0;
        hw = s.pgW;
        break;
      case 'margin':
        hx = s.mar.l;
        hw = s.pgW - s.mar.l - s.mar.r;
        break;
      case 'leftMargin':
      case 'insideMargin':
        hx = 0;
        hw = s.mar.l;
        break;
      case 'rightMargin':
      case 'outsideMargin':
        hx = s.pgW - s.mar.r;
        hw = s.mar.r;
        break;
      case 'character':
        hx = colX + ap.left;
        hw = 0;
        break;
      default:
        break;
    }
    let x;
    const al = a.posH.align;
    if (al === 'left' || al === 'inside') x = hx;
    else if (al === 'right' || al === 'outside') x = hx + hw - a.w;
    else if (al === 'center') x = hx + (hw - a.w) / 2;
    else if (a.posH.pct !== undefined) x = hx + (a.posH.pct / 100) * hw;
    else x = hx + (a.posH.off || 0);
    // Vertical reference box
    const paraTop = it.y - it.from;
    let vy = paraTop;
    let vh = 0;
    switch (a.posV.rel) {
      case 'page':
        vy = 0;
        vh = s.pgH;
        break;
      case 'margin':
        vy = s.mar.t;
        vh = s.pgH - s.mar.t - s.mar.b;
        break;
      case 'topMargin':
      case 'insideMargin':
        vy = 0;
        vh = s.mar.t;
        break;
      case 'bottomMargin':
      case 'outsideMargin':
        vy = s.pgH - s.mar.b;
        vh = s.mar.b;
        break;
      case 'line':
        vy = it.y + ap.top - it.from;
        break;
      default:
        break;
    }
    let yy;
    const av = a.posV.align;
    if (av === 'top' || av === 'inside') yy = vy;
    else if (av === 'bottom' || av === 'outside') yy = vy + vh - a.h;
    else if (av === 'center') yy = vy + (vh - a.h) / 2;
    else if (a.posV.pct !== undefined) yy = vy + (a.posV.pct / 100) * vh;
    else yy = vy + (a.posV.off || 0);
    d.style.left = `${x}pt`;
    d.style.top = `${yy}pt`;
    return d;
  }

  // ---------- Zoom ----------

  function fitZoom(mode) {
    const pages = state.pages;
    const maxW = pages.length ? Math.max(...pages.map((p) => p.w)) : 595;
    const maxH = pages.length ? Math.max(...pages.map((p) => p.h)) : 842;
    const vw = elViewport.clientWidth - 48;
    const vh = elViewport.clientHeight - 44;
    const zw = vw / (maxW * PX);
    if (mode === 'page') return Math.min(zw, vh / (maxH * PX));
    if (mode === 'auto') return Math.min(1, zw);
    return zw;
  }

  function applyZoom(focal) {
    const before = focal ? capturePosition() : null;
    const z = typeof state.zoomMode === 'number' ? state.zoomMode : fitZoom(state.zoomMode);
    state.zoom = Math.max(0.1, Math.min(5, z));
    elPages.style.zoom = String(state.zoom);
    updateZoomLabel();
    if (before) restorePosition(before);
  }

  function updateZoomLabel() {
    zoomValue.textContent = `${Math.round(state.zoom * 100)}%`;
    for (const b of zoomMenu.querySelectorAll('button[data-zoom]')) {
      const v = b.dataset.zoom;
      b.classList.toggle('selected', String(state.zoomMode) === v || (typeof state.zoomMode === 'number' && Math.abs(parseFloat(v) - state.zoomMode) < 0.001));
    }
  }

  function setZoomMode(mode) {
    if (typeof mode === 'number') mode = Math.max(0.1, Math.min(5, Math.round(mode * 100) / 100));
    state.zoomMode = mode;
    persist();
    applyZoom(true);
  }

  const ZOOM_STEPS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4, 5];
  function stepZoom(dir) {
    const z = state.zoom;
    const next = dir > 0 ? ZOOM_STEPS.find((s) => s > z + 0.001) : [...ZOOM_STEPS].reverse().find((s) => s < z - 0.001);
    setZoomMode(next || z);
  }

  btnZoomIn.addEventListener('click', () => stepZoom(1));
  btnZoomOut.addEventListener('click', () => stepZoom(-1));

  elViewport.addEventListener(
    'wheel',
    (e) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      setZoomMode(state.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
    },
    { passive: false }
  );

  // ---------- Position ----------

  function pageEls() {
    return elPages.children;
  }

  function capturePosition() {
    const els = pageEls();
    if (!els.length) return null;
    const vr = elViewport.getBoundingClientRect();
    for (let i = 0; i < els.length; i++) {
      const r = els[i].getBoundingClientRect();
      if (r.bottom > vr.top + 1) return { page: i, frac: (vr.top - r.top) / Math.max(1, r.height), left: elViewport.scrollLeft };
    }
    return { page: els.length - 1, frac: 0, left: 0 };
  }

  function restorePosition(pos) {
    const els = pageEls();
    if (!pos || !els.length) return;
    const el = els[Math.min(pos.page, els.length - 1)];
    const vr = elViewport.getBoundingClientRect();
    const r = el.getBoundingClientRect();
    elViewport.scrollTop += r.top - vr.top + pos.frac * r.height;
    elViewport.scrollLeft = pos.left || 0;
  }

  function goToPage(idx) {
    const els = pageEls();
    if (!els.length) return;
    idx = Math.max(0, Math.min(els.length - 1, idx));
    const vr = elViewport.getBoundingClientRect();
    const r = els[idx].getBoundingClientRect();
    elViewport.scrollTop += r.top - vr.top - 12;
    state.current = idx;
    updateControls();
  }

  function scrollToElement(target) {
    if (!target) return;
    const vr = elViewport.getBoundingClientRect();
    const r = target.getBoundingClientRect();
    elViewport.scrollTop += r.top - vr.top - 40;
  }

  function goToBlock(b) {
    scrollToElement(elPages.querySelector(`.frag[data-b="${b}"]`));
  }

  let scrollRaf = 0;
  elViewport.addEventListener('scroll', () => {
    if (scrollRaf) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = 0;
      updateCurrentPage();
    });
  });

  function updateCurrentPage() {
    const els = pageEls();
    if (!els.length) return;
    const vr = elViewport.getBoundingClientRect();
    const mid = vr.top + Math.min(vr.height * 0.35, 220);
    let cur = 0;
    // Binary search on the vertical stack of pages
    let lo = 0;
    let hi = els.length - 1;
    while (lo <= hi) {
      const m = (lo + hi) >> 1;
      const r = els[m].getBoundingClientRect();
      if (r.bottom + 9 < mid) lo = m + 1;
      else {
        cur = m;
        hi = m - 1;
      }
    }
    // At the end of the document the last page may never reach the top of the view
    if (elViewport.scrollTop + elViewport.clientHeight >= elViewport.scrollHeight - 2) cur = els.length - 1;
    state.current = cur;
    updateControls();
  }

  function updateControls() {
    const n = state.pages.length;
    if (document.activeElement !== pageInput) pageInput.value = String(n ? state.current + 1 : 0);
    btnPrev.disabled = state.current <= 0;
    btnNext.disabled = state.current >= n - 1;
    updateStatus();
    updateOutlineActive();
  }

  function updateStatus() {
    const n = state.pages.length;
    const pg = state.pages[state.current];
    stPage.textContent = n ? t('pageOf', { n: state.current + 1, total: n }) : '';
    stWords.textContent = state.model ? t('words', { n: state.model.words.toLocaleString(i18n.lang) }) : '';
    stSection.textContent = state.model && state.model.sections.length > 1 && pg ? t('section', { n: pg.sec + 1 }) : '';
  }

  btnPrev.addEventListener('click', () => goToPage(state.current - 1));
  btnNext.addEventListener('click', () => goToPage(state.current + 1));
  pageInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      const v = parseInt(pageInput.value, 10);
      if (Number.isFinite(v)) goToPage(v - 1);
      pageInput.blur();
    } else if (e.key === 'Escape') {
      pageInput.value = String(state.current + 1);
      pageInput.blur();
    }
  });
  pageInput.addEventListener('focus', () => pageInput.select());
  pageInput.addEventListener('blur', () => {
    pageInput.value = String(state.current + 1);
  });

  // ---------- Outline ----------

  function buildOutline() {
    const items = (state.model && state.model.outline) || [];
    if (!items.length) {
      elOutline.innerHTML = `<div class="outline-empty">${escapeHtml(t('noHeadings'))}</div>`;
      return;
    }
    elOutline.innerHTML = items
      .map((o) => `<button class="ol-item l${Math.min(o.lvl, 8)}" data-b="${o.b}" style="padding-left:${8 + Math.min(o.lvl, 6) * 14}px" title="${escapeHtml(o.text)}">${escapeHtml(o.text)}</button>`)
      .join('');
  }

  function updateOutlineActive() {
    if (!state.sidebarOpen || !state.model) return;
    const items = elOutline.querySelectorAll('.ol-item');
    if (!items.length) return;
    // Last heading at or above the top of the view
    const vr = elViewport.getBoundingClientRect();
    let active = null;
    for (const it of items) {
      const f = elPages.querySelector(`.frag[data-b="${it.dataset.b}"]`);
      if (!f) continue;
      if (f.getBoundingClientRect().top <= vr.top + vr.height * 0.3) active = it;
      else break;
    }
    if (!active) active = items[0];
    for (const it of items) it.classList.toggle('active', it === active);
  }

  elOutline.addEventListener('click', (e) => {
    const btn = e.target.closest('.ol-item');
    if (btn) goToBlock(btn.dataset.b);
  });

  btnSidebar.addEventListener('click', () => {
    state.sidebarOpen = !state.sidebarOpen;
    persist();
    applySidebar();
  });

  function applySidebar() {
    elSidebar.classList.toggle('collapsed', !state.sidebarOpen);
    btnSidebar.classList.toggle('active', state.sidebarOpen);
    if (state.pages.length) applyZoom(true);
    updateOutlineActive();
  }

  // ---------- Links, comments, tooltip ----------

  elPages.addEventListener('click', (e) => {
    const a = e.target.closest('a.lnk');
    if (!a) return;
    e.preventDefault();
    if (a.dataset.href) {
      const href = a.dataset.href;
      if (/^(https?:|mailto:)/i.test(href)) vscode.postMessage({ type: 'openUrl', url: href });
    } else if (a.dataset.anchor) {
      scrollToElement(elPages.querySelector(`[id="bm-${CSS.escape(a.dataset.anchor)}"]`));
    }
  });

  function commentHtml(id) {
    const c = state.model && state.model.comments.find((x) => x.id === id);
    if (!c) return '';
    const tmp = document.createElement('div');
    tmp.innerHTML = c.html;
    const text = [...tmp.querySelectorAll('.p')].map((p) => p.textContent.replace(/​/g, '').trim()).filter(Boolean).join('\n');
    let date = '';
    if (c.date) {
      const d = new Date(c.date);
      if (!isNaN(d)) date = d.toLocaleString(i18n.lang, { dateStyle: 'medium', timeStyle: 'short' });
    }
    return `<div class="tip-item"><div class="tip-author">${escapeHtml(c.author || t('comment'))}<span class="tip-date">${escapeHtml(date)}</span></div><div style="white-space:pre-wrap">${escapeHtml(text)}</div></div>`;
  }

  let hotIds = [];
  function setHot(ids) {
    if (ids.join() === hotIds.join()) return;
    for (const el of elPages.querySelectorAll('.cm-hot')) el.classList.remove('cm-hot');
    hotIds = ids;
    for (const id of ids) for (const el of elPages.querySelectorAll(`.cm[data-c="${CSS.escape(id)}"]`)) el.classList.add('cm-hot');
  }

  elPages.addEventListener('mousemove', (e) => {
    const cm = state.markup !== 'none' ? e.target.closest('.cm, .cref') : null;
    const a = !cm ? e.target.closest('a.lnk[data-href]') : null;
    if (cm) {
      const id = cm.dataset.c;
      elTooltip.className = 'tooltip note';
      elTooltip.innerHTML = commentHtml(id);
      setHot([id]);
    } else if (a) {
      elTooltip.className = 'tooltip';
      elTooltip.innerHTML = `<div>${escapeHtml(a.dataset.href)}</div><div class="tip-hint">${escapeHtml(t('openLink'))}</div>`;
      setHot([]);
    } else {
      elTooltip.className = 'tooltip hidden';
      setHot([]);
      return;
    }
    const pad = 14;
    const tw = elTooltip.offsetWidth;
    const th = elTooltip.offsetHeight;
    let x = e.clientX + pad;
    let y = e.clientY + pad;
    if (x + tw > window.innerWidth - 6) x = Math.max(6, e.clientX - tw - pad);
    if (y + th > window.innerHeight - 6) y = Math.max(6, e.clientY - th - pad);
    elTooltip.style.left = `${x}px`;
    elTooltip.style.top = `${y}px`;
  });
  elPages.addEventListener('mouseleave', () => {
    elTooltip.className = 'tooltip hidden';
    setHot([]);
  });

  btnOpenWord.addEventListener('click', () => vscode.postMessage({ type: 'openExternal' }));

  // ---------- Keyboard ----------

  window.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (mod && (e.key === '+' || e.key === '=')) {
      e.preventDefault();
      stepZoom(1);
    } else if (mod && e.key === '-') {
      e.preventDefault();
      stepZoom(-1);
    } else if (mod && e.key === '0') {
      e.preventDefault();
      setZoomMode(1);
    } else if (e.target === pageInput) {
      // typing a page number
    } else if (e.key === 'Escape') {
      closeMenus();
    } else if (!mod && e.altKey === false && (e.key === 'PageDown' || e.key === 'PageUp') && e.shiftKey) {
      e.preventDefault();
      goToPage(state.current + (e.key === 'PageDown' ? 1 : -1));
    } else if (mod && e.key === 'Home') {
      e.preventDefault();
      elViewport.scrollTop = 0;
    } else if (mod && e.key === 'End') {
      e.preventDefault();
      elViewport.scrollTop = elViewport.scrollHeight;
    }
  });

  new ResizeObserver(() => {
    if (state.pages.length && typeof state.zoomMode !== 'number') applyZoom(true);
  }).observe(elViewport);

  // Fonts that finish loading late change the metrics: lay out again
  if (document.fonts && document.fonts.addEventListener) {
    document.fonts.addEventListener('loadingdone', (e) => {
      if (state.model && e.fontfaces && e.fontfaces.length) relayout(true);
    });
  }

  // ---------- Messages ----------

  window.addEventListener('message', (event) => {
    const msg = event.data;
    if (!msg || typeof msg !== 'object') return;
    if (msg.type === 'language') {
      i18n.setting = msg.setting || 'auto';
      i18n.lang = msg.lang || I18N.resolve(i18n.setting, i18n.vscodeLang);
      applyI18n();
      buildOutline();
    } else if (msg.type === 'error') {
      if (!state.model) showError(msg.message, msg.code);
    } else if (msg.type === 'document') {
      applyDocument(msg);
    }
  });

  function applyDocument(msg) {
    if (typeof msg.localFontCss === 'string' && elFonts) elFonts.textContent = msg.localFontCss;
    registerMedia(msg.newMedia);
    const first = !state.model;
    state.model = msg.model;
    state.rev = msg.rev;
    if (msg.reset) state.blockHashes = new Set();
    const hashes = new Set(msg.model.blocks.map((b) => b.x));
    if (msg.isLiveUpdate && msg.highlight && state.blockHashes.size) {
      state.flashBlocks = new Set(msg.model.blocks.map((b, i) => (state.blockHashes.has(b.x) ? -1 : i)).filter((i) => i >= 0));
      state.flashUntil = performance.now() + 1500;
    }
    state.blockHashes = hashes;
    const html = msg.model.blocks.map((b) => b.h).join('');
    state.hasMarkup = /class="r [^"]*\b(ins|del|cm)\b/.test(html) || msg.model.comments.length > 0;
    btnMarkup.classList.toggle('hidden', !state.hasMarkup);
    buildOutline();
    safeLayout({ preserve: !first }).then(() => releaseUnusedMedia(msg.mediaInUse));
  }

  applyMarkupClasses();
  applyI18n();
  applySidebar();
  vscode.postMessage({ type: 'ready' });
})();
