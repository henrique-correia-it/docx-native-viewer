'use strict';

const fs = require('fs');
const crypto = require('crypto');
const { DocxRenderSession } = require('./docx_renderer');

/**
 * Renders one Word document and tracks what its webview already holds:
 *  - an unchanged file is answered with `unchanged` (no model);
 *  - image bytes are sent once per content hash (the webview keeps them as Blob URLs).
 * Every successful result MUST be delivered to the webview (results are never dropped).
 */
class DocumentRenderer {
  constructor() {
    this.session = new DocxRenderSession();
    this.resetDelivery();
  }

  resetDelivery() {
    this.lastHash = null;
    this.sentMedia = new Set();
  }

  /**
   * @param {{ fsPath?: string, bytes?: Uint8Array, force?: boolean, resetDelivery?: boolean }} req
   *   `bytes`: file content read by VS Code (e.g. the git version shown on the left side of a diff).
   */
  async renderFile(req) {
    if (req.resetDelivery) this.resetDelivery();
    let buf;
    let stat;
    if (req.bytes) {
      buf = Buffer.from(req.bytes.buffer, req.bytes.byteOffset, req.bytes.byteLength);
      stat = { mtimeMs: 0 };
    } else {
      stat = await fs.promises.stat(req.fsPath);
      buf = await fs.promises.readFile(req.fsPath);
    }
    if (buf.length === 0) {
      const err = new Error('Empty file (0 bytes).');
      err.code = 'EMPTY';
      throw err;
    }
    const statInfo = { mtimeMs: stat.mtimeMs, size: buf.length };
    const hash = crypto.createHash('sha1').update(buf).digest('hex');
    if (!req.force && hash === this.lastHash) return { unchanged: true, stat: statInfo };

    const t0 = performance.now();
    const res = this.session.render(buf);
    const elapsedMs = Math.round((performance.now() - t0) * 10) / 10;
    this.lastHash = hash;

    const inUse = [...res.media.keys()];
    const newMedia = [];
    for (const id of inUse) {
      if (this.sentMedia.has(id)) continue;
      const entry = res.media.get(id);
      const bytes = entry ? res.files.get(entry.path) : null;
      if (!bytes) continue;
      newMedia.push({ id, mime: entry.mime, bytes: new Uint8Array(bytes) });
    }
    this.sentMedia = new Set(inUse.filter((id) => this.sentMedia.has(id) || newMedia.some((m) => m.id === id)));

    return {
      unchanged: false,
      stat: statInfo,
      rev: hash,
      model: res.model,
      mediaInUse: inUse,
      newMedia,
      stats: { elapsedMs, blocks: res.model.blocks.length, warnings: res.warnings.slice(0, 20) },
    };
  }
}

/** Collects the transferable buffers of a result (zero-copy hand-off from the worker thread). */
function transferList(result) {
  const list = [];
  for (const m of result.newMedia || []) list.push(m.bytes.buffer);
  return list;
}

module.exports = { DocumentRenderer, transferList };
