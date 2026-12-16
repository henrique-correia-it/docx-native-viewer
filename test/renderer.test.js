'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { DocxRenderSession } = require('../lib/docx_renderer');
const { DocumentRenderer } = require('../lib/render_core');
const { makeDocx, writeZip } = require('./helpers');
const I18n = require('../media/i18n');

const FIXTURE = path.join(__dirname, 'fixtures', 'report.docx');
const render = (buf) => new DocxRenderSession().render(buf).model;
const p = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const text = (html) => html.replace(/<[^>]+>/g, '').replace(/​/g, '');

test('Word fixture: sections, headers, footnotes, comments, outline', () => {
  const m = render(fs.readFileSync(FIXTURE));
  assert.equal(m.sections.length, 2);
  const [s1, s2] = m.sections;
  assert.ok(Math.abs(s1.pgW - 595.35) < 0.5 && Math.abs(s1.pgH - 841.95) < 0.5, 'A4 portrait');
  assert.ok(s2.pgW > s2.pgH, 'second section is landscape');
  assert.equal(s2.cols.n, 2);
  assert.ok(s1.hdr.default && m.parts[s1.hdr.default].includes('Northwind Labs'));
  assert.ok(m.parts[s1.ftr.default].includes('data-f="PAGE"') && m.parts[s1.ftr.default].includes('data-f="NUMPAGES"'));
  assert.equal(s2.hdr.default, s1.hdr.default, 'headers are inherited by the next section');
  assert.match(text(m.footnotes[1]), /Valores auditados/);
  assert.equal(m.comments.length, 1);
  assert.deepEqual(m.outline.map((o) => o.lvl), [0, 1, 0, 0]);
  assert.equal(m.outline[0].text, '1. Introdução');
  assert.ok(m.words > 400);
  const all = m.blocks.map((b) => b.h).join('');
  assert.ok((all.match(/data-f="PAGEREF"/g) || []).length >= 4, 'table of contents page references');
  assert.ok(all.includes('<math'), 'equation as MathML');
  assert.ok(all.includes('class="tbl"') && all.includes('class="hdr"'), 'table with a repeated header row');
  assert.ok(m.blocks.some((b) => b.pb), 'page break before');
  assert.ok(m.anchors.length >= 2 && m.anchors.every((a) => a.html.includes('<svg')), 'floating shapes');
  assert.ok(m.anchors.some((a) => a.html.includes('caixa de texto')), 'text box text');
});

test('styles: basedOn chain, direct formatting, contextual spacing', () => {
  const styles = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:spacing w:after="200"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="Base"><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="112233"/></w:rPr></w:style>
    <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:pPr><w:contextualSpacing/></w:pPr><w:rPr><w:i/></w:rPr></w:style>`;
  const m = render(makeDocx({ styles, body: p(r('a'), '<w:pStyle w:val="Child"/>') + p(r('b', '<w:b w:val="0"/>'), '<w:pStyle w:val="Child"/>') }));
  assert.equal(m.blocks.length, 2);
  assert.equal(m.blocks[0].sa, 0, 'contextual spacing between paragraphs of the same style');
  const css = m.css;
  const clsOf = (h) => h.match(/class="r (f\d+) (k\d+)"/).slice(1);
  const [, k1] = clsOf(m.blocks[0].h);
  const rule = css.split('\n').find((l) => l.startsWith(`.${k1}{`));
  assert.match(rule, /font-size:11pt/);
  assert.match(rule, /font-weight:700/);
  assert.match(rule, /font-style:italic/);
  assert.match(rule, /color:#112233/);
  const [, k2] = clsOf(m.blocks[1].h);
  assert.doesNotMatch(css.split('\n').find((l) => l.startsWith(`.${k2}{`)), /font-weight:700/);
  assert.ok(m.fonts.some((f) => f.family === 'Arial'));
});

test('lists: numbering, nesting, restart and symbol bullets', () => {
  const numbering = `<w:abstractNum w:abstractNumId="0">
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
      <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1.%2)"/></w:lvl></w:abstractNum>
    <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr></w:lvl></w:abstractNum>
    <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>`;
  const li = (t, id, lvl = 0) => p(r(t), `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/></w:numPr>`);
  const m = render(makeDocx({ numbering, body: li('a', 1) + li('b', 1) + li('b1', 1, 1) + li('b2', 1, 1) + li('c', 1) + li('c1', 1, 1) + li('x', 2) }));
  const labels = m.blocks.map((b) => (b.h.match(/class="r [^"]*num"[^>]*>([^<]*)/) || [])[1]);
  assert.deepEqual(labels, ['1.', '2.', '2.a)', '2.b)', '3.', '3.a)', '•']);
  assert.match(m.blocks[0].h, /margin-left:36pt;text-indent:-18pt/);
});

test('page and column breaks split a paragraph into blocks', () => {
  const m = render(makeDocx({ body: p(r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two')) + p(r('three')) }));
  assert.equal(m.blocks.length, 3);
  assert.equal(text(m.blocks[0].h), 'one');
  assert.ok(m.blocks[1].pb && text(m.blocks[1].h) === 'two');
  // A break at the very end of a paragraph moves the next paragraph to a new page
  const m2 = render(makeDocx({ body: p(r('one') + '<w:r><w:br w:type="page"/></w:r>') + p(r('two')) }));
  assert.equal(m2.blocks.length, 2);
  assert.ok(m2.blocks[1].pb);
});

test('a break that ends a paragraph moves the next block, and breaks in table cells stay there', () => {
  const brk = '<w:r><w:br w:type="page"/></w:r>';
  const tbl = (inner) => `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;
  // Paragraph ending with a page break, then a table: the table starts the new page
  const m = render(makeDocx({ body: p(r('before') + brk) + tbl(p(r('cell'))) + p(r('after')) }));
  assert.deepEqual(m.blocks.map((b) => [b.k, !!b.pb]), [['p', false], ['t', true], ['p', false]]);
  // A break inside a cell does not leak into the body
  const m2 = render(makeDocx({ body: tbl(p(r('cell') + brk)) + p(r('after')) }));
  assert.equal(m2.blocks.length, 2);
  assert.ok(!m2.blocks[1].pb);
  // A paragraph that starts with a break keeps an (empty) line before the new page
  const m3 = render(makeDocx({ body: p(brk + r('text')) }));
  assert.equal(m3.blocks.length, 2);
  assert.match(m3.blocks[0].h, /class="r [^"]*mk"/);
  assert.ok(m3.blocks[1].pb);
});

test('tables: merged cells, grid spans and borders', () => {
  const cell = (t, tcPr = '') => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(r(t))}</w:tc>`;
  const tbl = `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>
    <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>
    <w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('A', '<w:vMerge w:val="restart"/>')}${cell('B', '<w:gridSpan w:val="2"/>')}</w:tr>
    <w:tr>${cell('', '<w:vMerge/>')}${cell('C')}${cell('D')}</w:tr></w:tbl>`;
  const m = render(makeDocx({ body: tbl + p('') }));
  const h = m.blocks[0].h;
  assert.equal(m.blocks[0].k, 't');
  assert.match(h, /rowspan="2"/);
  assert.match(h, /colspan="2"/);
  assert.match(h, /<tr class="hdr"/);
  assert.match(h, /border-top:1pt solid #FF0000/);
  assert.equal((h.match(/<td/g) || []).length, 4);
  assert.match(h, /<col style="width:100pt">/);
});

test('fields, hyperlinks, tracked changes and hidden text', () => {
  const rels = '<Relationship Id="rL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>';
  const body =
    p('<w:fldSimple w:instr=" PAGE \\* MERGEFORMAT ">' + r('1') + '</w:fldSimple>') +
    p('<w:hyperlink r:id="rL">' + r('link') + '</w:hyperlink>') +
    p('<w:ins w:id="1" w:author="A">' + r('added') + '</w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del>' + r('secret', '<w:vanish/>')) +
    p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "https://x.test/" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + r('field link') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>');
  const m = render(makeDocx({ body, rels }));
  assert.match(m.blocks[0].h, /class="fld" data-f="PAGE"/);
  assert.match(m.blocks[1].h, /data-href="https:\/\/example.com\/"/);
  assert.match(m.blocks[2].h, /class="r [^"]*ins"[^>]*>added/);
  assert.match(m.blocks[2].h, /class="r [^"]*del"[^>]*>gone/);
  assert.doesNotMatch(m.blocks[2].h, /secret/);
  assert.match(m.blocks[3].h, /data-href="https:\/\/x.test\/"[^>]*>.*field link/);
});

test('footnotes are numbered in order of reference', () => {
  const footnotes = '<w:footnote w:id="5">' + p('<w:r><w:footnoteRef/></w:r>' + r(' five')) + '</w:footnote><w:footnote w:id="2">' + p('<w:r><w:footnoteRef/></w:r>' + r(' two')) + '</w:footnote>';
  const ref = (id) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
  const m = render(makeDocx({ footnotes, body: p(r('x') + ref(5)) + p(r('y') + ref(2)) }));
  assert.deepEqual(m.blocks.map((b) => b.fn), [[1], [2]]);
  assert.equal(text(m.footnotes[1]), '1 five');
  assert.equal(text(m.footnotes[2]), '2 two');
});

test('equations become MathML', () => {
  const omml = '<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>';
  const m = render(makeDocx({ body: p(omml) }));
  assert.match(m.blocks[0].h, /<math[^>]*>.*<mfrac>/);
});

test('errors: not a Word document, corrupt and empty files', async () => {
  const notWord = writeZip([{ name: 'hello.txt', data: Buffer.from('hi') }]);
  assert.throws(() => render(notWord), (e) => e.code === 'NODOCUMENT');
  assert.throws(() => render(Buffer.from('definitely not a zip file at all, just some text bytes')), (e) => !!e.code);
  await assert.rejects(new DocumentRenderer().renderFile({ bytes: new Uint8Array(0) }), (e) => e.code === 'EMPTY');
});

test('render core: bytes input, unchanged detection and media delivery', async () => {
  const buf = fs.readFileSync(FIXTURE);
  const rc = new DocumentRenderer();
  const first = await rc.renderFile({ bytes: new Uint8Array(buf) });
  assert.equal(first.unchanged, false);
  assert.ok(first.model.blocks.length > 30);
  const again = await rc.renderFile({ bytes: new Uint8Array(buf) });
  assert.equal(again.unchanged, true);
  const forced = await rc.renderFile({ fsPath: FIXTURE, force: true });
  assert.equal(forced.unchanged, false);
  assert.equal(forced.newMedia.length, 0, 'image bytes are sent once');
  assert.ok(first.newMedia.length >= 1 && first.newMedia.every((x) => x.bytes.length > 0));
});

test('i18n: every language has every message', () => {
  const keys = Object.keys(I18n.MESSAGES.en);
  for (const l of I18n.LANGUAGES) {
    const missing = keys.filter((k) => I18n.MESSAGES[l.code][k] === undefined);
    assert.deepEqual(missing, [], `${l.code} is missing keys`);
  }
  assert.equal(I18n.resolve('auto', 'pt-br'), 'pt');
  assert.equal(I18n.t('pt', 'pageOf', { n: 2, total: 5 }), 'Página 2 de 5');
});
