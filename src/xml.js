import { TooBig, spend } from './inflate.js';

// A small lossless XML tree. Attributes stay as raw text, so an untouched node serialises back byte for byte.

const ENT = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
export const unescapeXml = (s) => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, e) => {
  if (e[0] !== '#') return ENT[e] ?? m;
  const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
  return n > 0 && n < 0x110000 ? String.fromCodePoint(n) : '';
});
export const escapeXml = (s) => s.replace(/[<>&"]/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' }[c]));

/**
 * Walk through XML once, from left to right, and call back for every piece.
 * Every character is looked at a fixed number of times, so damaged or hostile files cannot make it slow.
 * What cannot be understood is handed on as text, never dropped.
 */
function pieces(src, { open, close, text }) {
  const end = src.length, missing = new Map();
  // What is not found from one place on is not found further on either, so nothing is searched for twice.
  const find = (what, from) => { if (from >= (missing.get(what) ?? Infinity)) return -1; const i = src.indexOf(what, from); if (i < 0) missing.set(what, from); return i; };
  let i = 0;
  const raw = (to) => { text(src.slice(i, to)); i = to; };
  while (i < end) {
    if (src.charCodeAt(i) !== 60) { const j = find('<', i); raw(j < 0 ? end : j); continue; }
    const c = src.charCodeAt(i + 1);
    if (c === 33 || c === 63) { // <!-- -->, <![CDATA[ ]]>, <!DOCTYPE >, <? ?>
      const stop = c === 63 ? '?>' : src.startsWith('<!--', i) ? '-->' : src.startsWith('<![CDATA[', i) ? ']]>' : '>', j = find(stop, i + 2);
      raw(j < 0 ? end : j + stop.length);
      continue;
    }
    if (c === 47) {
      const j = find('>', i + 2);
      if (j < 0) { raw(end); continue; }
      close(src.slice(i + 2, j).trimEnd());
      i = j + 1;
      continue;
    }
    let j = i + 1;
    for (; j < end; j++) {
      const q = src.charCodeAt(j);
      if (q === 62) break;
      if (q === 34 || q === 39) { const k = find(q === 34 ? '"' : "'", j + 1); if (k < 0) { j = find('>', j); if (j < 0) j = end; break; } j = k; }
    }
    if (j >= end) { raw(end); continue; }
    let k = i + 1;
    while (k < j) { const x = src.charCodeAt(k); if (x === 47 || x <= 32) break; k++; }
    if (k === i + 1) { raw(i + 1); continue; } // a lone "<"
    const self = src.charCodeAt(j - 1) === 47 && j - 1 >= k;
    open(src.slice(i + 1, k), src.slice(k, self ? j - 1 : j), self);
    i = j + 1;
  }
}

const MAX_NODES = 5e6; // a 500 page book has about 300,000
const MAX_DEPTH = 1000; // the deepest real document out of 6,600 had 64 levels

export const parseXml = (src) => {
  const root = { name: '#root', attrs: '', children: [], parent: null }, inside = new Map();
  let cur = root, count = 0, depth = 0;
  const more = () => { if (++count > MAX_NODES) throw new TooBig('This file has too many parts'); };
  pieces(src, {
    open(name, attrs, self) {
      more();
      const el = { name, attrs, children: [], parent: cur };
      cur.children.push(el);
      if (self) return;
      if (++depth > MAX_DEPTH) throw new TooBig('This file is nested too deeply');
      cur = el; inside.set(name, (inside.get(name) ?? 0) + 1);
    },
    close(name) {
      more();
      if (!inside.get(name)) return; // closes something that was never opened
      while (cur !== root) { const was = cur.name; inside.set(was, inside.get(was) - 1); cur = cur.parent; depth--; if (was === name) break; }
    },
    text(t) { more(); cur.children.push({ text: t, parent: cur }); },
  });
  spend('nodes', count);
  return root;
};

/**
 * Every element with this name, whatever its prefix, as { ns, attrs, body, from, to }. An element ends at the first closing tag
 * with the same name, and one that is never closed is left out. This is a pattern like <row>...</row> that cannot be made slow:
 * the text is read once, and once more if something in it was never closed.
 */
const tags = new Map();
export const elements = (src, name) => {
  if (!tags.has(name)) tags.set(name, [new RegExp(`<(/?)((?:[\\w.-]+:)?)${name}(?=[\\s/>])`, 'g'), new RegExp(`</((?:[\\w.-]+:)?)${name}\\s*>`, 'g')]);
  const [tag, close] = tags.get(name), out = [];
  let open = null, last = null;
  tag.lastIndex = 0;
  for (;;) {
    const m = tag.exec(src);
    if (!m) {
      if (!open || last) return out;
      last = new Map(); // where each closing tag is seen for the last time
      for (const c of src.matchAll(close)) last.set(c[1], c.index);
      tag.lastIndex = open.at; open = null;
      continue;
    }
    const ns = m[2];
    if (open ? !m[1] || open.ns !== ns : m[1]) continue;
    const from = tag.lastIndex, to = src.indexOf('>', from);
    if (to < 0) return out;
    tag.lastIndex = to + 1;
    if (open) { out.push({ ns, attrs: open.attrs, body: src.slice(open.at, m.index), from: open.from, to: to + 1 }); open = null; continue; }
    const self = src[to - 1] === '/', attrs = src.slice(from, self ? to - 1 : to);
    if (self) out.push({ ns, attrs, body: '', from: m.index, to: to + 1 });
    else if (!last || (last.get(ns) ?? -1) > to) open = { ns, attrs, from: m.index, at: to + 1 };
  }
};
/** The text with every element of this name replaced by what the function returns. */
export const swap = (src, name, fn) => {
  const out = [];
  let at = 0;
  for (const e of elements(src, name)) { out.push(src.slice(at, e.from), fn(e, src.slice(e.from, e.to))); at = e.to; }
  return at ? out.join('') + src.slice(at) : src;
};

export const serialize = (n) => {
  if (n.text !== undefined) return n.text;
  const inner = n.children.map(serialize).join('');
  if (n.name === '#root') return inner;
  return inner ? `<${n.name}${n.attrs}>${inner}</${n.name}>` : `<${n.name}${n.attrs}/>`;
};

export const attr = (n, name) => {
  const src = typeof n === 'string' ? n : n.attrs;
  const m = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(src);
  return m ? unescapeXml(m[1] ?? m[2]) : undefined;
};
export const dropAttr = (attrs, pattern) =>
  attrs.replace(new RegExp(`\\s(?:${pattern})\\s*=\\s*(?:"[^"]*"|'[^']*')`, 'g'), '');

export const local = (n) => (n.name ? n.name.slice(n.name.indexOf(':') + 1) : '');

/** Depth-first walk. Return false from the visitor to skip a node's children. */
export const walk = (n, fn) => {
  spend('work', 1);
  if (n.text !== undefined) return;
  if (n.name !== '#root' && fn(n) === false) return;
  for (const c of [...n.children]) walk(c, fn);
};
export const find = (n, name) => {
  const out = [];
  walk(n, (x) => { if (x.name === name) out.push(x); });
  return out;
};
export const child = (n, name) => n.children.find((c) => c.name === name);
/** Is there an element with this name inside? Stops at the first one. */
export const holds = (n, name) => n.children.some((c) => c.name && (c.name === name || holds(c, name)));
/** Take an element out. It stays in the list as empty text, so taking out 100,000 of them does not move the rest 100,000 times. */
export const detach = (n) => { n.name = undefined; n.text = ''; };
/** Put another element in the place of this one. */
export const become = (n, other) => { n.name = other.name; n.attrs = other.attrs; n.children = other.children; for (const c of n.children) c.parent = n; };
/** Remove every element the test picks, but keep what is inside it. */
export const unwrap = (t, test) => {
  const open = (list, parent, out) => { for (const c of list) { if (c.name && test(c)) open(c.children, parent, out); else { c.parent = parent; out.push(c); } } return out; };
  const each = (n) => { if (n.children.some((c) => c.name && test(c))) n.children = open(n.children, n, []); for (const c of n.children) if (c.name) each(c); };
  each(t);
};
export const textOf = (n) => (spend('work', 1), n.text !== undefined ? (n.text[0] === '<' ? '' : unescapeXml(n.text)) : n.children.map(textOf).join(''));

/** Quick value lookup in small property files. */
export const tagText = (src, name) => {
  const m = new RegExp(`<(?:[\\w.-]+:)?${name}(?:\\s[^<>]*)?>([^<]*)<`).exec(src);
  return m ? unescapeXml(m[1]).trim() : '';
};
