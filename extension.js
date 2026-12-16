'use strict';

const vscode = require('vscode');
const I18n = require('./media/i18n');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { getLocalFonts, cssString } = require('./lib/fonts');

function getNonce() {
  return crypto.randomBytes(16).toString('hex');
}

// Fast retries while Word / a script is still writing the file (atomic saves, partial ZIPs, locks)
const RETRY_DELAYS_MS = [50, 120, 250, 500, 900, 1500];
const RELOAD_DEBOUNCE_MS = 60;
const POLL_INTERVAL_MS = 1500;
const WORKER_IDLE_MS = 5 * 60 * 1000;
const CONFIG = 'docxNativeViewer';

/** UI language: the docxNativeViewer.language setting, or the VS Code display language (English fallback). */
function uiLanguage() {
  return I18n.resolve(vscode.workspace.getConfiguration(CONFIG).get('language', 'auto'), vscode.env.language);
}

const TRANSIENT_CODES = new Set(['EBUSY', 'EACCES', 'EPERM', 'ENOENT', 'EMPTY', 'TRUNCATED']);
const FILE_PATTERN = /\.(docx|docm|dotx|dotm)$/i;

let localFontsCache = null;
function getLocalFontsCached() {
  if (!localFontsCache) {
    try {
      localFontsCache = getLocalFonts();
    } catch {
      localFontsCache = [];
    }
  }
  return localFontsCache;
}

/**
 * One worker thread shared by every open document, started when the extension activates so it is warm by
 * the time the first file opens. Falls back to in-process rendering if workers are unavailable. Requests
 * are processed in order and every result is handed back, keeping each document's delivery state in sync.
 */
class RenderPool {
  constructor() {
    this.worker = null;
    this.pending = new Map();
    this.seq = 0;
    this.workerDocs = new Set();
    this.openDocs = new Set();
    this.localDocs = new Map();
    this.workerFailed = false;
    this.idleTimer = null;
  }

  warm() {
    this._ensureWorker();
  }

  _ensureWorker() {
    if (this.worker || this.workerFailed) return;
    try {
      const { Worker } = require('worker_threads');
      const w = new Worker(path.join(__dirname, 'lib', 'render_worker.js'));
      w.on('message', (msg) => {
        const p = this.pending.get(msg.id);
        if (!p) return;
        this.pending.delete(msg.id);
        if (msg.ok) p.resolve(msg.result);
        else {
          const err = new Error(msg.error.message);
          err.code = msg.error.code;
          p.reject(err);
        }
      });
      const failAll = (reason) => {
        if (this.worker !== w) return;
        this.worker = null;
        this.workerDocs.clear();
        for (const p of this.pending.values()) {
          const err = new Error(reason);
          err.code = 'EWORKER';
          p.reject(err);
        }
        this.pending.clear();
      };
      w.on('error', (err) => failAll(`Render process failed: ${err && err.message ? err.message : err}`));
      w.on('exit', (code) => failAll(`Render process exited (code ${code}).`));
      // Must come after the listeners (adding a 'message' listener re-refs the port): never keep the host alive
      w.unref();
      this.worker = w;
    } catch {
      this.workerFailed = true;
    }
  }

  open(docId) {
    this.openDocs.add(docId);
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
    this._ensureWorker();
  }

  render(docId, req) {
    this._ensureWorker();
    if (!this.worker) {
      let local = this.localDocs.get(docId);
      if (!local) {
        const { DocumentRenderer } = require('./lib/render_core');
        local = new DocumentRenderer();
        this.localDocs.set(docId, local);
      }
      return local.renderFile(req);
    }
    const id = ++this.seq;
    // A (re)started worker knows nothing about what this document's webview already holds
    const fresh = !this.workerDocs.has(docId);
    this.workerDocs.add(docId);
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.worker.postMessage({ ...req, op: 'render', id, docId, resetDelivery: req.resetDelivery || fresh });
    });
  }

  close(docId) {
    this.openDocs.delete(docId);
    this.localDocs.delete(docId);
    this.workerDocs.delete(docId);
    if (this.worker) this.worker.postMessage({ op: 'close', docId });
    this.scheduleIdleShutdown();
  }

  /** Keep the warm worker around for a while in case a document is opened soon, then free it. */
  scheduleIdleShutdown() {
    if (!this.openDocs.size && !this.idleTimer) {
      this.idleTimer = setTimeout(() => {
        this.idleTimer = null;
        if (!this.openDocs.size) this.dispose();
      }, WORKER_IDLE_MS);
      if (this.idleTimer.unref) this.idleTimer.unref();
    }
  }

  dispose() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = null;
    const w = this.worker;
    this.worker = null;
    this.workerDocs.clear();
    this.pending.clear();
    if (w) w.terminate().catch(() => {});
  }
}

const renderPool = new RenderPool();
let docSeq = 0;

class DocxNativeViewerProvider {
  constructor(context) {
    this.context = context;
  }

  openCustomDocument(uri) {
    return { uri, dispose() {} };
  }

  async resolveCustomEditor(document, webviewPanel) {
    const uri = document.uri;
    // Files from git, remote file systems, etc. (e.g. the left side of a diff) are read through VS Code
    const isLocalFile = uri.scheme === 'file';
    const fsPath = uri.fsPath;
    const fileName = path.basename(uri.path);
    const webview = webviewPanel.webview;

    const localFonts = getLocalFontsCached();
    const fontDirs = Array.from(new Set(localFonts.map((f) => path.dirname(f.filePath))));
    webview.options = {
      enableScripts: true,
      localResourceRoots: [this.context.extensionUri, ...fontDirs.map((dir) => vscode.Uri.file(dir))],
    };
    const localFontCss = localFonts
      .map((f) => {
        const fontUri = webview.asWebviewUri(vscode.Uri.file(f.filePath)).toString();
        return `@font-face { font-family: '${cssString(f.family)}'; font-weight: ${Number(f.weight) || 400}; font-style: ${f.style === 'italic' ? 'italic' : 'normal'}; src: url('${fontUri.replace(/'/g, '%27')}'); }`;
      })
      .join('\n');

    webview.html = this.getHtml(webview, fileName);

    const docId = `d${++docSeq}`;
    renderPool.open(docId);
    const config = () => vscode.workspace.getConfiguration(CONFIG);

    // Rendering starts right away, in parallel with the webview booting; messages wait until it is ready
    let webviewReady = false;
    let outbox = [];
    let fontCssPending = true;
    const post = (msg) => {
      if (msg.type === 'document' && fontCssPending) {
        msg.localFontCss = localFontCss;
        fontCssPending = false;
      }
      if (webviewReady) webview.postMessage(msg);
      else outbox.push(msg);
    };

    let disposed = false;
    let hasRenderedOnce = false;
    let lastStat = null;
    let inFlight = false;
    let queued = null;
    let retryTimer = null;
    let reloadTimer = null;
    let pollTimer = null;
    let needsReset = true;

    const mergeOpts = (a, b) => ({
      force: !!(a && a.force) || !!(b && b.force),
      isLiveUpdate: !!(a ? a.isLiveUpdate : true) && !!(b ? b.isLiveUpdate : true),
      attempt: 0,
    });

    const request = (opts) => {
      if (disposed) return;
      if (retryTimer) {
        clearTimeout(retryTimer);
        retryTimer = null;
      }
      if (inFlight) {
        queued = mergeOpts(queued, opts);
        return;
      }
      run(opts);
    };

    const run = async (opts) => {
      inFlight = true;
      const attempt = opts.attempt || 0;
      let retryOpts = null;
      try {
        const resetDelivery = needsReset;
        needsReset = false;
        if (resetDelivery) fontCssPending = true;
        const req = { force: opts.force || resetDelivery, resetDelivery };
        if (isLocalFile) req.fsPath = fsPath;
        else req.bytes = await vscode.workspace.fs.readFile(uri);
        const result = await renderPool.render(docId, req);
        if (disposed) return;
        lastStat = result.stat;
        if (!result.unchanged) {
          hasRenderedOnce = true;
          post({
            type: 'document',
            fileName,
            rev: result.rev,
            model: result.model,
            mediaInUse: result.mediaInUse,
            newMedia: result.newMedia,
            isLiveUpdate: !!opts.isLiveUpdate,
            highlight: config().get('highlightChanges', true),
            reset: resetDelivery,
            stats: result.stats,
          });
        }
      } catch (err) {
        if (disposed) return;
        const msg = err && err.message ? err.message : String(err);
        const transient =
          (err && (TRANSIENT_CODES.has(err.code) || err.code === 'EWORKER')) ||
          /TRUNCATED|EOCD|invalid zip|Unexpected end|unexpected end of file|incorrect header|invalid (block|distance|stored)/i.test(msg);
        if (err && err.code === 'EWORKER') needsReset = true;
        if (transient && attempt < RETRY_DELAYS_MS.length) {
          retryOpts = { ...opts, attempt: attempt + 1, delay: RETRY_DELAYS_MS[attempt] };
        } else if (!(hasRenderedOnce && opts.isLiveUpdate)) {
          // Keep showing the last good render during live edits; only surface errors otherwise
          post({ type: 'error', message: msg, code: err && err.code });
        }
      } finally {
        inFlight = false;
      }
      if (disposed) return;
      if (queued) {
        const next = queued;
        queued = null;
        run(next);
      } else if (retryOpts) {
        retryTimer = setTimeout(() => {
          retryTimer = null;
          if (!inFlight) run(retryOpts);
          else queued = mergeOpts(queued, retryOpts);
        }, retryOpts.delay);
      }
    };

    const scheduleReload = () => {
      if (!config().get('autoReload', true) || disposed) return;
      if (reloadTimer) clearTimeout(reloadTimer);
      reloadTimer = setTimeout(() => {
        reloadTimer = null;
        request({ force: false, isLiveUpdate: true });
      }, RELOAD_DEBOUNCE_MS);
    };

    // Cheap safety net for missed watcher events (OneDrive / network drives / WSL, hidden tabs)
    const checkStat = async () => {
      if (disposed || !isLocalFile || !hasRenderedOnce || !config().get('autoReload', true)) return;
      try {
        const st = await fs.promises.stat(fsPath);
        if (!lastStat || st.size !== lastStat.size || st.mtimeMs !== lastStat.mtimeMs) scheduleReload();
      } catch {
        // file temporarily missing during an atomic save: the watcher / next poll will catch up
      }
    };

    const updatePolling = () => {
      const want = isLocalFile && !disposed && webviewPanel.visible && config().get('autoReload', true);
      if (want && !pollTimer) pollTimer = setInterval(checkStat, POLL_INTERVAL_MS);
      else if (!want && pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
      }
    };

    const msgSub = webview.onDidReceiveMessage(async (msg) => {
      if (!msg || typeof msg !== 'object') return;
      if (msg.type === 'ready') {
        if (!webviewReady) {
          webviewReady = true;
          const queuedMsgs = outbox;
          outbox = [];
          for (const m of queuedMsgs) webview.postMessage(m);
        } else {
          // The webview was reloaded and holds nothing anymore: deliver everything again
          needsReset = true;
          request({ force: true, isLiveUpdate: false });
        }
      } else if (msg.type === 'setLanguage' && typeof msg.language === 'string') {
        const allowed = ['auto', ...I18n.LANGUAGES.map((l) => l.code)];
        if (allowed.includes(msg.language)) {
          try {
            await config().update('language', msg.language, vscode.ConfigurationTarget.Global);
          } catch {
            // settings not writable: the webview already switched for this session
          }
        }
      } else if (msg.type === 'reload') {
        needsReset = true;
        request({ force: true, isLiveUpdate: false });
      } else if (msg.type === 'openExternal') {
        if (isLocalFile) await vscode.env.openExternal(uri);
      } else if (msg.type === 'openUrl' && typeof msg.url === 'string' && /^(https?:|mailto:)/i.test(msg.url)) {
        await vscode.env.openExternal(vscode.Uri.parse(msg.url));
      }
    });

    const viewStateSub = webviewPanel.onDidChangeViewState(() => {
      updatePolling();
      if (webviewPanel.visible) checkStat();
    });
    const configSub = vscode.workspace.onDidChangeConfiguration((e) => {
      if (!e.affectsConfiguration(CONFIG)) return;
      updatePolling();
      if (e.affectsConfiguration(`${CONFIG}.language`)) {
        const setting = config().get('language', 'auto');
        post({ type: 'language', setting, lang: I18n.resolve(setting, vscode.env.language) });
      }
    });
    updatePolling();
    request({ force: true, isLiveUpdate: false });

    const disposables = [];
    let fsWatcher = null;
    if (isLocalFile) {
      const dirPath = path.dirname(fsPath);
      const baseName = path.basename(fsPath);
      const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(vscode.Uri.file(dirPath), baseName));
      disposables.push(watcher, watcher.onDidChange(scheduleReload), watcher.onDidCreate(scheduleReload), watcher.onDidDelete(scheduleReload));

      // Fallback directory watcher catches atomic renames & files outside workspace folders
      try {
        fsWatcher = fs.watch(dirPath, { persistent: false }, (_eventType, changedFile) => {
          if (!changedFile) {
            scheduleReload();
            return;
          }
          const match = process.platform === 'win32' ? String(changedFile).toLowerCase() === baseName.toLowerCase() : String(changedFile) === baseName;
          if (match) scheduleReload();
        });
        fsWatcher.on('error', () => {});
      } catch {
        fsWatcher = null;
      }
    }

    webviewPanel.onDidDispose(() => {
      disposed = true;
      if (reloadTimer) clearTimeout(reloadTimer);
      if (retryTimer) clearTimeout(retryTimer);
      if (pollTimer) clearInterval(pollTimer);
      renderPool.close(docId);
      msgSub.dispose();
      viewStateSub.dispose();
      configSub.dispose();
      for (const d of disposables) d.dispose();
      if (fsWatcher) {
        try {
          fsWatcher.close();
        } catch {
          // ignore
        }
      }
    });
  }

  getHtml(webview, fileName) {
    const nonce = getNonce();
    const cssUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'viewer.css'));
    const jsUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'viewer.js'));
    const i18nUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'i18n.js'));
    const csp = [
      `default-src 'none'`,
      `img-src ${webview.cspSource} data: blob:`,
      `font-src ${webview.cspSource} data:`,
      `style-src ${webview.cspSource} 'unsafe-inline'`,
      `script-src 'nonce-${nonce}'`,
    ].join('; ');
    const safeTitle = fileName.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
    const lang = uiLanguage();
    const langSetting = vscode.workspace.getConfiguration(CONFIG).get('language', 'auto');
    const vscodeLang = I18n.fromLocale(vscode.env.language);

    return `<!DOCTYPE html>
<html lang="${lang}" data-lang="${lang}" data-lang-setting="${langSetting.replace(/[^a-z-]/gi, '')}" data-vscode-lang="${vscodeLang}">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="${csp}" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle}</title>
  <link rel="stylesheet" href="${cssUri}" />
  <style id="local-fonts"></style>
  <style id="model-css"></style>
</head>
<body>
  <header class="toolbar">
    <div class="group group-left">
      <button id="btnSidebar" class="icon-btn ghost-btn" data-i18n-title="sidebarTip" data-i18n-aria="sidebarTip">
        <svg viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2" y="2.5" width="12" height="11" rx="1.8"/><line x1="6" y1="2.5" x2="6" y2="13.5"/></svg>
      </button>
      <div class="nav-pill">
        <button id="btnPrev" class="icon-btn ghost-btn" data-i18n-title="prevTip" data-i18n-aria="prevTip">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3.5 9.5 8 5 12.5 9.5"/></svg>
        </button>
        <label class="page-counter" for="pageInput">
          <input id="pageInput" type="number" min="1" value="1" inputmode="numeric" data-i18n-aria="pageNumberAria" />
          <span class="counter-sep" aria-hidden="true"></span>
          <span id="pageTotal" class="counter-total">0</span>
        </label>
        <button id="btnNext" class="icon-btn ghost-btn" data-i18n-title="nextTip" data-i18n-aria="nextTip">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3.5 6.5 8 11 12.5 6.5"/></svg>
        </button>
      </div>
    </div>

    <div class="group group-center">
      <div class="zoom-control">
        <button id="btnZoomOut" class="icon-btn ghost-btn" data-i18n-title="zoomOutTip" data-i18n-aria="zoomOutTip">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/></svg>
        </button>
        <div class="zoom-menu-wrap">
          <button id="btnZoomMenu" class="ghost-btn zoom-trigger" data-i18n-title="zoomMenuTip">
            <span id="zoomValue">100%</span>
            <svg class="chev" viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 4.5 6 7.5 9 4.5"/></svg>
          </button>
          <div id="zoomMenu" class="zoom-menu hidden">
            <button data-zoom="width"><span data-i18n="zoomWidth"></span></button>
            <button data-zoom="page"><span data-i18n="zoomPage"></span></button>
            <div class="menu-sep"></div>
            <button data-zoom="0.5"><span>50%</span></button>
            <button data-zoom="0.75"><span>75%</span></button>
            <button data-zoom="1"><span>100%</span><kbd>Ctrl 0</kbd></button>
            <button data-zoom="1.25"><span>125%</span></button>
            <button data-zoom="1.5"><span>150%</span></button>
            <button data-zoom="2"><span>200%</span></button>
          </div>
        </div>
        <button id="btnZoomIn" class="icon-btn ghost-btn" data-i18n-title="zoomInTip" data-i18n-aria="zoomInTip">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/><line x1="8" y1="3.5" x2="8" y2="12.5"/></svg>
        </button>
      </div>
    </div>

    <div class="group group-right">
      <div class="zoom-menu-wrap">
        <button id="btnMarkup" class="ghost-btn hidden" data-i18n-title="markupTip">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"><path d="M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z"/></svg>
          <span data-i18n="markupButton"></span>
          <svg class="chev" viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 4.5 6 7.5 9 4.5"/></svg>
        </button>
        <div id="markupMenu" class="zoom-menu markup-menu hidden"></div>
      </div>
      <div class="lang-wrap">
        <button id="btnLang" class="ghost-btn lang-trigger" data-i18n-title="language" aria-haspopup="listbox" aria-expanded="false">
          <svg class="globe" viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"><circle cx="8" cy="8" r="6"/><ellipse cx="8" cy="8" rx="2.6" ry="6"/><line x1="2" y1="8" x2="14" y2="8"/></svg>
          <span id="langCurrent" class="lang-current">EN</span>
          <svg class="chev" viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 4.5 6 7.5 9 4.5"/></svg>
        </button>
        <div id="langMenu" class="lang-menu hidden" role="listbox"></div>
      </div>
      <button id="btnOpenWord" class="ghost-btn accent-link" data-i18n-title="openWordTip">
        <span>Word</span>
        <svg viewBox="0 0 16 16" width="12.5" height="12.5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><line x1="4.5" y1="11.5" x2="11.5" y2="4.5"/><polyline points="6 4.5 11.5 4.5 11.5 10"/></svg>
      </button>
    </div>
  </header>

  <div class="workspace">
    <aside id="sidebar" class="sidebar collapsed">
      <div class="outline-title" data-i18n="outline"></div>
      <div id="outlineList" class="outline-list"></div>
    </aside>
    <div class="main-col">
      <main id="viewport" class="viewport" tabindex="0">
        <div id="stage" class="stage"><div id="pages" class="pages"></div></div>
        <div id="overlay" class="overlay">
          <div class="spinner"></div>
          <div id="overlayText" class="overlay-text"></div>
          <button id="btnRetry" class="retry-btn hidden" data-i18n="retry"></button>
        </div>
      </main>
      <footer class="statusbar">
        <span id="stPage"></span>
        <span id="stSection"></span>
        <span id="stWords"></span>
        <span class="grow"></span>
      </footer>
    </div>
  </div>
  <div id="measure" class="measure" aria-hidden="true"></div>
  <div id="tooltip" class="tooltip hidden"></div>

  <script nonce="${nonce}" src="${i18nUri}"></script>
  <script nonce="${nonce}" src="${jsUri}"></script>
</body>
</html>`;
  }
}

function activate(context) {
  // Start the render worker immediately so it is warm by the time the first document is resolved
  renderPool.warm();
  renderPool.scheduleIdleShutdown();
  context.subscriptions.push({ dispose: () => renderPool.dispose() });
  const provider = new DocxNativeViewerProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider('docxNativeViewer.editor', provider, {
      webviewOptions: { retainContextWhenHidden: true, enableFindWidget: true },
      supportsMultipleEditorsPerDocument: false,
    })
  );
  context.subscriptions.push(
    vscode.commands.registerCommand('docxNativeViewer.openInWord', async (uri) => {
      const target = uri instanceof vscode.Uri ? uri : getActiveDocumentUri();
      if (target && target.scheme === 'file') await vscode.env.openExternal(target);
      else vscode.window.showInformationMessage(I18n.t(uiLanguage(), 'openFirst'));
    })
  );
}

/** URI of the Word document in the active tab (custom editors are not text editors). */
function getActiveDocumentUri() {
  const tab = vscode.window.tabGroups && vscode.window.tabGroups.activeTabGroup.activeTab;
  const input = tab && tab.input;
  if (input && input.uri instanceof vscode.Uri && FILE_PATTERN.test(input.uri.path)) return input.uri;
  const editor = vscode.window.activeTextEditor;
  return editor ? editor.document.uri : null;
}

function deactivate() {}

module.exports = { activate, deactivate };
