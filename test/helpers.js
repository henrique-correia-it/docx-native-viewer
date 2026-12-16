'use strict';

const zlib = require('zlib');
const { parseZip } = require('../lib/zip_xml');

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/**
 * Minimal ZIP writer (deflate). `declaredSize` lets tests lie about the uncompressed size.
 * @param {Array<{ name: string, data: Buffer, declaredSize?: number }>} entries
 */
function writeZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name, 'utf8');
    const comp = zlib.deflateRawSync(e.data);
    const crc = crc32(e.data);
    const size = e.declaredSize !== undefined ? e.declaredSize : e.data.length;
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18);
    lh.writeUInt32LE(size, 22);
    lh.writeUInt16LE(name.length, 26);
    locals.push(lh, name, comp);

    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0);
    ch.writeUInt16LE(20, 4);
    ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(8, 10);
    ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(size, 24);
    ch.writeUInt16LE(name.length, 28);
    ch.writeUInt32LE(offset, 42);
    centrals.push(ch, name);
    offset += 30 + name.length + comp.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

/** Re-zips an Office (ZIP) buffer after applying `mutate(name, data) -> Buffer|undefined` to each entry. */
function rewriteZip(buf, mutate) {
  const files = parseZip(buf);
  const entries = [];
  for (const name of files.keys()) {
    const data = Buffer.from(files.get(name));
    const next = mutate(name, data);
    entries.push({ name, data: next === undefined ? data : next });
  }
  return writeZip(entries);
}

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

/**
 * Minimal .docx: body XML (inside w:body) plus optional styles / numbering / footnotes parts.
 * @param {{ body: string, styles?: string, numbering?: string, footnotes?: string, rels?: string }} parts
 */
function makeDocx({ body, styles, numbering, footnotes, rels = '' }) {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const docRels = [
    styles ? `<Relationship Id="rSt" Type="${R}/styles" Target="styles.xml"/>` : '',
    numbering ? `<Relationship Id="rNum" Type="${R}/numbering" Target="numbering.xml"/>` : '',
    footnotes ? `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/>` : '',
    rels,
  ].join('');
  const entries = [
    { name: '[Content_Types].xml', data: Buffer.from('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>') },
    { name: '_rels/.rels', data: Buffer.from(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`) },
    { name: 'word/document.xml', data: Buffer.from(`<?xml version="1.0"?><w:document ${W_NS}><w:body>${body}</w:body></w:document>`) },
    { name: 'word/_rels/document.xml.rels', data: Buffer.from(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${docRels}</Relationships>`) },
  ];
  if (styles) entries.push({ name: 'word/styles.xml', data: Buffer.from(`<?xml version="1.0"?><w:styles ${W_NS}>${styles}</w:styles>`) });
  if (numbering) entries.push({ name: 'word/numbering.xml', data: Buffer.from(`<?xml version="1.0"?><w:numbering ${W_NS}>${numbering}</w:numbering>`) });
  if (footnotes) entries.push({ name: 'word/footnotes.xml', data: Buffer.from(`<?xml version="1.0"?><w:footnotes ${W_NS}>${footnotes}</w:footnotes>`) });
  return writeZip(entries);
}

module.exports = { writeZip, rewriteZip, makeDocx, crc32 };
