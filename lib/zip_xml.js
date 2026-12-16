'use strict';

const zlib = require('zlib');

function readUInt64AsNumber(buf, offset) {
  const lo = buf.readUInt32LE(offset);
  const hi = buf.readUInt32LE(offset + 4);
  return hi * 4294967296 + lo;
}

// Hard safety limits against decompression bombs (a crafted .pptx must never exhaust the extension host).
function codedError(message, code) {
  const err = new Error(message);
  err.code = code;
  return err;
}

const MAX_ENTRY_BYTES = 512 * 1024 * 1024;
const MAX_TOTAL_BYTES = 1536 * 1024 * 1024;

/**
 * Lazily-decompressed ZIP entry map with transparent case-insensitive fallback for OOXML part paths.
 * Entries are only inflated on first get() and memoized. Central-directory CRC32 + size are exposed
 * through info() so callers can fingerprint parts without decompressing them.
 */
class ZipFileMap {
  constructor(buf) {
    this._buf = buf;
    this._entries = new Map();
    this._lower = new Map();
    this._data = new Map();
    this._inflatedTotal = 0;
    /** Optional cross-render cache (key -> parsed value) shared by a render session. */
    this.parseCache = null;
  }

  _addEntry(name, entry) {
    this._entries.set(name, entry);
    const low = name.toLowerCase();
    if (!this._lower.has(low)) this._lower.set(low, name);
  }

  _resolve(key) {
    const k = String(key);
    if (this._entries.has(k)) return k;
    return this._lower.get(k.toLowerCase());
  }

  has(key) {
    return this._resolve(key) !== undefined;
  }

  keys() {
    return this._entries.keys();
  }

  get size() {
    return this._entries.size;
  }

  /** @returns {{ name: string, crc: number, size: number, compSize: number } | null} */
  info(key) {
    const name = this._resolve(key);
    if (name === undefined) return null;
    const e = this._entries.get(name);
    return { name, crc: e.crc, size: e.uncompSize, compSize: e.compSize };
  }

  /** Stable content fingerprint for a part ("" when missing). */
  fingerprint(key) {
    const name = this._resolve(key);
    if (name === undefined) return '';
    const e = this._entries.get(name);
    return `${e.crc.toString(16)}:${e.uncompSize}`;
  }

  /** @returns {Buffer|undefined} */
  get(key) {
    const name = this._resolve(key);
    if (name === undefined) return undefined;
    const cached = this._data.get(name);
    if (cached) return cached;

    const e = this._entries.get(name);
    const slice = this._buf.subarray(e.dataStart, e.dataStart + e.compSize);
    let data;
    if (e.method === 0) {
      data = slice;
    } else if (e.method === 8) {
      const remaining = MAX_TOTAL_BYTES - this._inflatedTotal;
      const declared = e.uncompSize > 0 ? e.uncompSize + 1024 : MAX_ENTRY_BYTES;
      const limit = Math.max(1, Math.min(MAX_ENTRY_BYTES, remaining, declared));
      try {
        data = zlib.inflateRawSync(slice, { maxOutputLength: limit });
      } catch (err) {
        if (err && (err.code === 'ERR_BUFFER_TOO_LARGE' || err instanceof RangeError)) {
          throw codedError(`ZIP entry too large or corrupt (zip bomb protection): ${name}`, 'CORRUPT');
        }
        throw err;
      }
    } else {
      throw codedError(`Unsupported ZIP compression method (${e.method}) for ${name}`, 'CORRUPT');
    }
    this._inflatedTotal += data.length;
    this._data.set(name, data);
    return data;
  }
}

/**
 * Pure-Node ZIP archive reader using End of Central Directory + Central Directory.
 * Supports Stored (0), Deflate (8), data-descriptor bit 3, and ZIP64 fields.
 * Only headers are read eagerly; entry data is inflated lazily on demand.
 * @param {Buffer} buf
 * @returns {ZipFileMap}
 */
function parseZip(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) {
    throw codedError('Invalid or corrupt file (too short).', 'CORRUPT');
  }

  // Detect OLE Compound File (.ppt binary or encrypted .pptx)
  if (buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0) {
    throw codedError('Binary OLE file: an old .doc or a password-protected document.', 'OLE');
  }

  // Locate End of Central Directory record (PK\x05\x06) searching backwards
  const minOffset = Math.max(0, buf.length - 65557);
  let eocdOffset = -1;
  for (let i = buf.length - 22; i >= minOffset; i--) {
    if (
      buf[i] === 0x50 &&
      buf[i + 1] === 0x4b &&
      buf[i + 2] === 0x05 &&
      buf[i + 3] === 0x06
    ) {
      const commentLen = buf.readUInt16LE(i + 20);
      if (i + 22 + commentLen === buf.length) {
        eocdOffset = i;
        break;
      }
      if (eocdOffset === -1) eocdOffset = i;
    }
  }
  if (eocdOffset === -1) {
    throw codedError('Incomplete or invalid ZIP file (end of central directory not found).', 'TRUNCATED');
  }

  let totalEntries = buf.readUInt16LE(eocdOffset + 10);
  let cdOffset = buf.readUInt32LE(eocdOffset + 16);

  // Check ZIP64 EOCD locator (20 bytes before EOCD: PK\x06\x07)
  if ((totalEntries === 0xffff || cdOffset === 0xffffffff) && eocdOffset >= 20) {
    const locOff = eocdOffset - 20;
    if (buf.readUInt32LE(locOff) === 0x07064b50) {
      const z64Off = readUInt64AsNumber(buf, locOff + 8);
      if (z64Off + 56 <= buf.length && buf.readUInt32LE(z64Off) === 0x06064b50) {
        totalEntries = readUInt64AsNumber(buf, z64Off + 32);
        cdOffset = readUInt64AsNumber(buf, z64Off + 48);
      }
    }
  }

  const files = new ZipFileMap(buf);
  let ptr = cdOffset;

  for (let idx = 0; idx < totalEntries && ptr + 46 <= buf.length; idx++) {
    if (buf.readUInt32LE(ptr) !== 0x02014b50) {
      break;
    }
    const method = buf.readUInt16LE(ptr + 10);
    const crc = buf.readUInt32LE(ptr + 16);
    let compSize = buf.readUInt32LE(ptr + 20);
    let uncompSize = buf.readUInt32LE(ptr + 24);
    const nameLen = buf.readUInt16LE(ptr + 28);
    const extraLen = buf.readUInt16LE(ptr + 30);
    const commentLen = buf.readUInt16LE(ptr + 32);
    let localHeaderOffset = buf.readUInt32LE(ptr + 42);

    const name = buf.toString('utf8', ptr + 46, ptr + 46 + nameLen).replace(/\\/g, '/');

    // Parse ZIP64 extended information extra field (0x0001) if needed
    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localHeaderOffset === 0xffffffff) {
      let exPtr = ptr + 46 + nameLen;
      const exEnd = Math.min(buf.length, exPtr + extraLen);
      while (exPtr + 4 <= exEnd) {
        const tag = buf.readUInt16LE(exPtr);
        const sz = buf.readUInt16LE(exPtr + 2);
        if (tag === 0x0001 && exPtr + 4 + sz <= exEnd) {
          let fieldPos = exPtr + 4;
          if (uncompSize === 0xffffffff && fieldPos + 8 <= exPtr + 4 + sz) {
            uncompSize = readUInt64AsNumber(buf, fieldPos);
            fieldPos += 8;
          }
          if (compSize === 0xffffffff && fieldPos + 8 <= exPtr + 4 + sz) {
            compSize = readUInt64AsNumber(buf, fieldPos);
            fieldPos += 8;
          }
          if (localHeaderOffset === 0xffffffff && fieldPos + 8 <= exPtr + 4 + sz) {
            localHeaderOffset = readUInt64AsNumber(buf, fieldPos);
          }
          break;
        }
        exPtr += 4 + sz;
      }
    }

    ptr += 46 + nameLen + extraLen + commentLen;

    if (name.endsWith('/')) continue;
    if (localHeaderOffset + 30 > buf.length) continue;
    if (buf.readUInt32LE(localHeaderOffset) !== 0x04034b50) continue;

    const localNameLen = buf.readUInt16LE(localHeaderOffset + 26);
    const localExtraLen = buf.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    if (dataStart + compSize > buf.length) {
      // Usually a file still being written by PowerPoint / a script (treated as transient by the caller)
      throw codedError(`Truncated ZIP entry: ${name}`, 'TRUNCATED');
    }

    files._addEntry(name, { method, crc, compSize, uncompSize, dataStart });
  }

  return files;
}

const ENTITY_MAP = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: '\u00a0',
};

function decodeEntities(str) {
  if (!str || str.indexOf('&') === -1) return str;
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, code) => {
    if (code[0] === '#') {
      const cp =
        code[1] === 'x' || code[1] === 'X'
          ? parseInt(code.slice(2), 16)
          : parseInt(code.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : m;
    }
    return Object.prototype.hasOwnProperty.call(ENTITY_MAP, code) ? ENTITY_MAP[code] : m;
  });
}

function localName(tagName) {
  const idx = tagName.indexOf(':');
  return idx >= 0 ? tagName.slice(idx + 1) : tagName;
}

class XmlNode {
  constructor(tag, attrs, children, text) {
    this.tag = tag;
    this.local = localName(tag);
    this.attrs = attrs || {};
    this.children = children || [];
    this.text = text || '';
  }

  attr(name, fallback = undefined) {
    if (Object.prototype.hasOwnProperty.call(this.attrs, name)) {
      return this.attrs[name];
    }
    const colonIdx = name.indexOf(':');
    const bare = colonIdx >= 0 ? name.slice(colonIdx + 1) : name;
    for (const k of Object.keys(this.attrs)) {
      if (localName(k) === bare) return this.attrs[k];
    }
    return fallback;
  }

  child(name) {
    const bare = localName(name);
    for (const c of this.children) {
      if (c.tag === name || c.local === bare) return c;
    }
    return null;
  }

  childrenOf(name) {
    const bare = localName(name);
    const out = [];
    for (const c of this.children) {
      if (c.tag === name || c.local === bare) out.push(c);
    }
    return out;
  }

  find(name) {
    const bare = localName(name);
    for (const c of this.children) {
      if (c.tag === name || c.local === bare) return c;
      const found = c.find(name);
      if (found) return found;
    }
    return null;
  }

  findAll(name, out = []) {
    const bare = localName(name);
    for (const c of this.children) {
      if (c.tag === name || c.local === bare) out.push(c);
      c.findAll(name, out);
    }
    return out;
  }
}

function parseAttributes(attrStr) {
  const attrs = {};
  if (!attrStr || !attrStr.trim()) return attrs;
  const re = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(attrStr)) !== null) {
    attrs[m[1]] = decodeEntities(m[2] !== undefined ? m[2] : m[3]);
  }
  return attrs;
}

/**
 * Fast streaming-style XML parser preserving exact text whitespace inside <t> elements.
 * @param {string|Buffer} input
 * @returns {XmlNode|null}
 */
function parseXml(input) {
  let xml = Buffer.isBuffer(input) ? input.toString('utf8') : String(input || '');
  if (xml.charCodeAt(0) === 0xfeff) xml = xml.slice(1);

  const root = new XmlNode('#root', {}, [], '');
  const stack = [root];
  const n = xml.length;
  let i = 0;

  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt === -1) {
      const tail = xml.slice(i);
      if (tail && stack.length > 1) {
        stack[stack.length - 1].text += decodeEntities(tail);
      }
      break;
    }

    if (lt > i && stack.length > 1) {
      const txt = xml.slice(i, lt);
      const top = stack[stack.length - 1];
      if (top.local === 't' || top.local === 'delText' || top.local === 'instrText' || /[^\s]/.test(txt)) {
        top.text += decodeEntities(txt);
      }
    }

    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end === -1 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end === -1 ? n : end + 2;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      const cdata = end === -1 ? xml.slice(lt + 9) : xml.slice(lt + 9, end);
      if (stack.length > 1) stack[stack.length - 1].text += cdata;
      i = end === -1 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<!', lt)) {
      const end = xml.indexOf('>', lt + 2);
      i = end === -1 ? n : end + 1;
      continue;
    }

    let j = lt + 1;
    let quote = '';
    while (j < n) {
      const ch = xml[j];
      if (quote) {
        if (ch === quote) quote = '';
      } else {
        if (ch === '"' || ch === "'") quote = ch;
        else if (ch === '>') break;
      }
      j++;
    }
    if (j >= n) break;

    const rawTag = xml.slice(lt + 1, j);
    i = j + 1;

    if (rawTag.startsWith('/')) {
      const closeName = rawTag.slice(1).trim();
      while (stack.length > 1) {
        const popped = stack.pop();
        if (popped.tag === closeName || popped.local === localName(closeName)) break;
      }
      continue;
    }

    let selfClosing = false;
    let tagBody = rawTag;
    if (tagBody.endsWith('/')) {
      selfClosing = true;
      tagBody = tagBody.slice(0, -1);
    }

    const spaceMatch = /^([^\s/>]+)([\s\S]*)$/.exec(tagBody.trim());
    if (!spaceMatch) continue;

    const tagName = spaceMatch[1];
    const attrs = parseAttributes(spaceMatch[2]);
    const node = new XmlNode(tagName, attrs, [], '');
    stack[stack.length - 1].children.push(node);

    if (!selfClosing) {
      stack.push(node);
    }
  }

  return root.children[0] || null;
}

module.exports = {
  parseZip,
  parseXml,
  XmlNode,
  decodeEntities,
};
