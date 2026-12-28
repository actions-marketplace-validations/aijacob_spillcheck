// Files made to crash, stall or trick the checker.
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { clean, scan } from '../src/index.js';
import { docx, pack, part, pdf, rels, sample, xlsx } from './helpers.js';
import { elements, parseXml, serialize } from '../src/xml.js';

const bin = fileURLToPath(new URL('../bin/spillcheck.js', import.meta.url));
const run = (args, cwd, gh = '') => spawnSync(process.execPath, [bin, ...args], { cwd, encoding: 'utf8', env: { ...process.env, GITHUB_ACTIONS: gh } });
const dir = () => mkdtempSync(join(tmpdir(), 'spill-hostile-'));

test('a small Word file with millions of parts is refused, not a crash', async () => {
  const r = scan(await docx('<w:p/>'.repeat(8e6)));
  assert.equal(r.status, 'blocked'); assert.equal(r.reason, 'big');
});
test('many parts that are each fine still count together', async () => {
  const part = `<x>${'<a/>'.repeat(3e6)}</x>`, parts = {};
  for (let i = 0; i < 5; i++) parts[`word/header${i}.xml`] = part;
  const r = scan(await docx('<w:p/>', parts));
  assert.equal(r.reason, 'big');
  assert.notEqual(scan(sample('proposal-harbour-cafe.docx')).status, 'blocked', 'the count starts again for the next file');
});
test('zips inside zips share one limit', async () => {
  const inner = await pack({ 'a.txt': new Uint8Array(3e8) }), outer = {};
  for (let i = 0; i < 14; i++) outer[`${i}.zip`] = inner;
  const t = Date.now(), r = scan(await pack(outer));
  assert.ok(r.status === 'blocked' || r.warnings.length, 'it says that not everything was checked');
  assert.ok(Date.now() - t < 90000);
});
test('a PDF page with too much on it is reported as partly checked, never as clean', async () => {
  for (const page of [`BT /F1 9 Tf 10 10 Td ${'(AAAAAAAAAAAAAAAAAAAA)Tj '.repeat(1e5)}ET`, '1 1 9 9 re f '.repeat(1.6e6)]) {
    const f = pdf(page, { compress: true }), r = scan(f);
    assert.match(r.warnings.join(), /Page 1 has too much on it/);
    await assert.rejects(clean(f), /cleaned safely/);
  }
});
test('file names and hidden text cannot send commands to a terminal or a build log', { skip: process.platform === 'win32' }, async () => {
  const d = dir(), hidden = '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>secret&#10;::add-mask::x \u009b31m</w:t></w:r></w:p>';
  writeFileSync(join(d, 'a\n::error::x\u001b[2J.docx'), await docx(hidden));
  const o = run(['.'], d, 'true').stdout;
  assert.match(o, /secret/);
  assert.ok(!/^::(add-mask|error::x)/m.test(o), o);
  assert.ok(!/[\u001b\u009b]/.test(o));
});
test('broken and circular shortcuts do not stop a folder', { skip: process.platform === 'win32' }, () => {
  const d = dir();
  mkdirSync(join(d, 'sub'));
  symlinkSync(d, join(d, 'sub', 'loop')); symlinkSync(join(d, 'gone.pdf'), join(d, 'broken.pdf'));
  writeFileSync(join(d, 'quote.xlsx'), sample('quote-harbour-cafe.xlsx'));
  const r = run(['.'], d);
  assert.equal(r.status, 1); assert.match(r.stdout, /1 file checked/);
});
test('a small file that is broken at the end cannot keep it busy', () => {
  // unclosed tags and comments after the last ">" used to take hours
  for (const junk of ['<', '<!--', '<a ', '<a b="', '<![CDATA[', '<?x ', '</a ']) {
    const src = `<a><b c="1">Total 5</b></a>${junk.repeat(Math.ceil(300_000 / junk.length))}`, t = Date.now(), root = parseXml(src);
    assert.ok(Date.now() - t < 10_000, junk);
    assert.equal(root.children[0].children[0].children[0].text, 'Total 5');
    assert.equal(serialize(root), src, junk);
  }
});

/* Text that is opened and never closed used to be searched again from every place it was opened. A 2 KB file could keep the check busy for ever. */
const MANY = 100000, ODD = ['<a ', '<a b="', '<!--', '<![CDATA[', '<?', '</', '<a>', '</b>', '&'];
const quick = async (what, fn) => { const t = Date.now(), r = await fn(); assert.ok(Date.now() - t < 15000, `${what} took ${Date.now() - t} ms`); return r; };
const both = async (what, bytes) => { const r = await quick(`checking ${what}`, () => scan(bytes)); if (r.status !== 'blocked') await quick(`cleaning ${what}`, () => clean(bytes)); return r; };

test('damaged Word files do not freeze it', async () => {
  const core = [['c', 'custom-properties', 'docProps/custom.xml'], ['rId1', 'officeDocument', 'word/document.xml']];
  for (const s of [...ODD, '<w:p>', '<w:r ', '<w:ins w:author="']) await both(`${s} in the text`, await docx('', { 'word/document.xml': `<w:document><w:body>${s.repeat(MANY)}` }));
  for (const s of [...ODD, '<property ', '<property name="a">']) await both(`${s} in the properties`, await docx('<w:p/>', { '_rels/.rels': rels(core), 'docProps/custom.xml': s.repeat(MANY), 'docProps/core.xml': s.repeat(MANY) }));
  for (const s of ['<Relationship ', '<Relationship Id="', "<Relationship Id='"]) await both(`${s} in the links`, await docx('<w:p/>', { 'word/_rels/document.xml.rels': s.repeat(MANY) }));
});
test('damaged Excel files do not freeze it', async () => {
  const open = ['<row ', '<row>', '<x:row>', '<row r="1"><c ', '<row r="1"><c r="A1"><v>', '<col ', '<autoFilter>', '<f>', '<sheetFormatPr '], one = (more) => xlsx([{ name: 'A', xml: '<sheetData><row r="1"><c r="A1"><f>H!A1</f><v>1</v></c></row></sheetData>' }, { name: 'H', state: 'hidden', xml: '' }], more);
  for (const s of [...ODD, ...open]) await both(`${s} in a sheet`, await one({ parts: { 'xl/worksheets/sheet1.xml': `<worksheet><sheetData>${s.repeat(MANY)}` } }));
  await both('a sheet where every row starts differently', await one({ parts: { 'xl/worksheets/sheet1.xml': `<worksheet>${Array.from({ length: MANY }, (_, i) => `<n${i}:row>`).join('')}` } }));
  await both('rows inside cells', await one({ parts: { 'xl/worksheets/sheet1.xml': `<worksheet>${'<row><c>'.repeat(MANY)}${'</c></row>'.repeat(MANY)}</worksheet>` } }));
  for (const s of [...ODD, '<si>', '<si ', '<si><rPh ', '<fonts>', '<font ', '<cellXfs><xf ', '<numFmts>']) await both(`${s} in the strings and styles`, await one({ book: [['st', 'styles', 'styles.xml']], parts: { 'xl/sharedStrings.xml': s.repeat(MANY), 'xl/styles.xml': s.repeat(MANY) } }));
  for (const s of ["'", "''", "'a", 'a', '1', '"', '[1]', 'a:', '#REF!']) await both(`${s} in a formula`, await xlsx([{ name: 'A', xml: `<sheetData><row r="1"><c r="A1"><f>${s.repeat(MANY)}</f><v>1</v></c></row></sheetData>` }, { name: 'H', state: 'hidden', xml: '' }], { workbook: `<definedNames><definedName name="n">${s.repeat(MANY)}</definedName></definedNames>` }));
});
test('names that lead to other names are followed once', async () => {
  const names = [0, 1, 2, 3, 4, 5].map((k) => `<definedName name="n${k}">${`n${k + 1}+`.repeat(100)}1</definedName>`).join(''), sheets = [{ name: 'A', xml: '<sheetData><row r="1"><c r="A1"><f>n0</f><v>1</v></c><c r="B1"><f>far</f><v>2</v></c></row></sheetData>' }, { name: 'H', state: 'hidden', xml: '' }];
  const file = await xlsx(sheets, { workbook: `<definedNames>${names}<definedName name="far">near*2</definedName><definedName name="near">H!$A$1</definedName></definedNames>` }), x = part((await quick('cleaning', () => clean(file))).bytes, 'xl/worksheets/sheet1.xml');
  assert.match(x, /<f>n0<\/f>/); assert.doesNotMatch(x, /<f>far<\/f>/, 'a name that ends at a removed sheet still counts');
});
test('a link name cannot smuggle in a slow search pattern', async () => {
  const id = '(a+)+$', file = await xlsx([{ name: 'A', xml: `<legacyDrawing r:id="${id}"/><legacyDrawing r:id="${'a'.repeat(40)}!"/>`, rels: [[id, 'vmlDrawing', '../drawings/v.vml']] }, { name: 'H', state: 'hidden', xml: '' }], { parts: { 'xl/drawings/v.vml': '<xml/>' } });
  await quick('cleaning', () => clean(file));
});
test('long lists of changes are cleaned in one go', async () => {
  const lines = '<w:p><w:pPr><w:rPr><w:del w:author="b"/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>'.repeat(40000), row = '<w:tr><w:trPr><w:del w:author="b"/></w:trPr><w:tc><w:p/></w:tc></w:tr>'.repeat(40000);
  await both('deleted line ends', await docx(`${lines}<w:p/>`));
  await both('deleted rows', await docx(`<w:tbl>${row}<w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`));
  await both('changes in one line', await docx(`<w:p>${'<w:ins w:author="a"><w:r><w:t>a</w:t></w:r></w:ins><w:del w:author="b"><w:r><w:delText>b</w:delText></w:r></w:del>'.repeat(40000)}</w:p>`));
});
test('text inside text inside text is refused past any real depth', async () => {
  assert.equal((await both('900 levels', await docx('<w:r>'.repeat(900) + '<w:t>a</w:t>'.repeat(MANY) + '</w:r>'.repeat(900)))).reason, 'big');
  assert.equal((await both('5,000 levels', await docx('<w:p>'.repeat(5000)))).reason, 'big');
});
test('damaged PDFs and pictures do not freeze it', async () => {
  const font = (map) => pdf('BT /F1 9 Tf 10 10 Td <0041> Tj ET', { extra: [`<</Length ${map.length}>>\nstream\n${map}\nendstream`] }), at = (b, text) => { const t = Buffer.from(b).toString('latin1').replace('/Subtype/Type1/BaseFont/Helvetica', '/Subtype/Type0/Encoding/Identity-H/ToUnicode 6 0 R'); return new Uint8Array(Buffer.from(text ? text(t) : t, 'latin1')); };
  for (const s of ['beginbfchar', 'beginbfrange', 'beginbfrange <1> <2> [', 'beginbfchar <1> < ']) await both(`${s} in a font`, at(font(s.repeat(MANY))));
  await both('a font that fills the same table again and again', at(font(`beginbfrange ${'<0000><ffff><0041>'.repeat(MANY)} endbfrange`)));
  for (const s of ['trailer<<', '1 0 obj<</Type/XRef', '1 0 obj[']) await both(`${s} without an index`, at(font(''), (t) => t.slice(0, t.indexOf('xref\n')) + s.repeat(MANY)));
  for (const s of ['<dc:creator>', '<metadata>', '<!--', '<dc:rights>']) await both(`${s} in a drawing`, new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg">${s.repeat(MANY)}</svg>`));
});
test('the one-pass reader finds the same elements as a pattern would, and loses nothing', () => {
  const list = (s) => elements(s, 'row').map((e) => [e.attrs, e.body]);
  assert.deepEqual(list('<row/><row r="1"/><row r="2"></row><rows><x:row>a<row>b</row></x:row></rows>'), [['', ''], [' r="1"', ''], [' r="2"', ''], ['', 'a<row>b</row>']]);
  assert.deepEqual(list('<y:row>lost<row>kept</row><row>open'), [['', 'kept']]);
  for (const s of ['<a b="1">x<y/></a>', '<a>1 < 2</a>', '<a><!-- <b> --><![CDATA[<c>]]></a>', "<a b='>'/>", '<a><b', '<a>\u0000 &amp;</a>']) assert.ok(serialize(parseXml(s)).startsWith(s.replace('<a><b', '<a>')), s);
});
