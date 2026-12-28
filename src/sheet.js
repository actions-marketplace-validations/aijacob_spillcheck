// A light model of an Excel workbook: enough to know which cells hold data and which of them can be seen.
import { attr, elements, swap, unescapeXml } from './xml.js';

export const colNum = (s) => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n; };
export const colName = (n) => { let s = ''; while (n > 0) { s = String.fromCharCode(65 + ((n - 1) % 26)) + s; n = Math.floor((n - 1) / 26); } return s; };
const yes = (v) => v === '1' || v === 'true';
const plain = (x) => unescapeXml([...(x.includes('rPh') ? swap(x, 'rPh', () => '') : x).matchAll(/<(?:\w+:)?t(?:\s[^<>]*)?>([^<]*)</g)].map((m) => m[1]).join(''));

const COL = /<(?:\w+:)?col\s([^<>]*?)\/?>/g;

class Sheet {
  constructor(pkg, model, info) { Object.assign(this, info); this.pkg = pkg; this.model = model; }
  get xml() { return this.pkg.text(this.path); }

  hidden() {
    if (this._h) return this._h;
    const x = this.xml, rows = new Set(), cols = [];
    for (const m of x.matchAll(COL)) if (yes(attr(m[1], 'hidden')) || attr(m[1], 'width') === '0') cols.push([+attr(m[1], 'min'), +attr(m[1], 'max')]);
    let last = 0;
    for (const m of x.matchAll(/<(?:\w+:)?row(\s[^<>]*?)?\/?>/g)) { const r = +(attr(m[1] ?? '', 'r') ?? last + 1); last = r; if (yes(attr(m[1] ?? '', 'hidden')) || attr(m[1] ?? '', 'ht') === '0') rows.add(r); }
    const zero = yes(attr(/<(?:\w+:)?sheetFormatPr\s([^<>]*)>/.exec(x)?.[1] ?? '', 'zeroHeight'));
    const filter = x.search(/<(?:\w+:)?autoFilter/);
    this.filtered = (filter >= 0 && /<(?:\w+:)?filterColumn/.test(x.slice(filter))) || this.pkg.rels(this.path).some((r) => r.type === 'table' && /filterColumn/.test(this.pkg.text(r.path)));
    return (this._h = { rows, cols, zero });
  }
  colHidden(c) { return this.hidden().cols.some(([a, b]) => c >= a && c <= b); }
  isHidden(c) { return this.hidden().rows.has(c.row) || this.colHidden(c.col); }

  cells() {
    if (this._c) return this._c;
    const out = [];
    let row = 0;
    for (const r of elements(this.xml, 'row')) {
      row = +(attr(r.attrs, 'r') ?? row + 1);
      let col = 0;
      for (const { attrs: a, body } of elements(r.body, 'c')) {
        const ref = attr(a, 'r');
        col = ref ? colNum(ref.replace(/\d+/g, '').toUpperCase()) : col + 1;
        const type = attr(a, 't') ?? 'n', v = /<(?:\w+:)?v(?:\s[^<>]*)?>([^<]*)</.exec(body)?.[1];
        let value = type === 's' ? this.model.strings[+v] ?? '' : type === 'inlineStr' ? plain(body) : unescapeXml(v ?? '');
        if (type === 'b') value = value === '1' ? 'TRUE' : 'FALSE';
        out.push({ row, col, ref: ref ?? `${colName(col)}${row}`, value: value.trim(), style: +(attr(a, 's') ?? 0), string: type === 's' ? +v : -1, formula: /<(?:\w+:)?f[\s>/]/.test(body) });
      }
    }
    return (this._c = out);
  }
}

function styles(x) {
  const part = (n) => elements(x, n)[0]?.body ?? '';
  const items = (src, n) => elements(src, n).map((e) => ({ a: e.attrs, b: e.body }));
  const fmts = new Map(items(part('numFmts'), 'numFmt').map((f) => [attr(f.a, 'numFmtId'), attr(f.a, 'formatCode')]));
  const fonts = items(part('fonts'), 'font').map((f) => { const c = /<(?:\w+:)?color\s([^<>]*)>/.exec(f.b)?.[1] ?? ''; return /^FFFFFFFF$/i.test(attr(c, 'rgb') ?? '') || (attr(c, 'theme') === '0' && !(+attr(c, 'tint') < 0)); });
  const fills = items(part('fills'), 'fill').map((f) => !/patternType\s*=\s*"(?!none")/.test(f.b) && !/gradientFill/.test(f.b));
  const list = items(part('cellXfs'), 'xf');
  const blank = list.map((f) => /^\s*;;;?\s*$/.test(fmts.get(attr(f.a, 'numFmtId')) ?? ''));
  const white = list.map((f) => fonts[+attr(f.a, 'fontId')] && fills[+(attr(f.a, 'fillId') ?? 0)]);
  // Tables and conditional formats can colour the background, so a workbook that uses them gets the benefit of the doubt for white text.
  const BUILTIN = { 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm' };
  const code = (i) => { const id = attr(list[i]?.a ?? '', 'numFmtId'); return fmts.get(id) ?? BUILTIN[id] ?? 'General'; };
  return { code, invisible: (i) => !!(blank[i] || white[i]), onlyFormat: (i) => !!blank[i] };
}

export function sheetModel(pkg) {
  const main = pkg.main() ?? 'xl/workbook.xml', wb = pkg.text(main), rels = new Map(pkg.rels(main).map((r) => [r.id, r]));
  const sst = [...rels.values()].find((r) => r.type === 'sharedStrings')?.path ?? 'xl/sharedStrings.xml';
  const model = { main, sst };
  model.strings = elements(pkg.text(sst), 'si').map((e) => plain(e.body));
  model.sheets = [...wb.matchAll(/<(?:\w+:)?sheet\s([^<>]*?)\/?>/g)].map((m) => {
    const rel = rels.get(attr(m[1], 'r:id') ?? /\w+:id\s*=\s*"([^"]*)"/.exec(m[1])?.[1]);
    const ok = rel && rel.type === 'worksheet' && pkg.has(rel.path);
    return new Sheet(pkg, model, { name: attr(m[1], 'name') ?? '', state: attr(m[1], 'state') ?? 'visible', rid: rel?.id, path: ok ? rel.path : null, chart: rel?.type === 'chartsheet' });
  });
  const st = styles(pkg.text([...rels.values()].find((r) => r.type === 'styles')?.path ?? 'xl/styles.xml'));
  const tinted = new Map();
  model.styles = st;
  model.tinted = (s) => { if (!tinted.has(s)) tinted.set(s, /<(?:\w+:)?conditionalFormatting/.test(s.xml) || pkg.rels(s.path).some((r) => r.type === 'table')); return tinted.get(s); };
  model.unusedStrings = () => {
    const used = new Set();
    for (const s of model.sheets) if (s.path) for (const c of s.cells()) if (c.string >= 0) used.add(c.string);
    return model.strings.filter((t, i) => !used.has(i) && t.trim());
  };
  return model;
}
