// A small spreadsheet engine: it computes the same formulas that are written to Excel,
// so the numbers on the page and the values stored in the file come from one place.
globalThis.VG = globalThis.VG || {};
{
const VG = globalThis.VG;
const letter = n => { let s = ''; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
const colOf = s => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };
class XErr extends Error { constructor(c) { super(c); this.code = c; } }
const TOK = /\s*(?:("(?:[^"]|"")*")|((?:'[^']+'|[A-Za-z_][A-Za-z0-9_]*)!)|(\$?[A-Z]{1,3}\$?\d+)(?![A-Za-z0-9_(])|(\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+)|(TRUE|FALSE)(?!\w)|([A-Z][A-Z0-9.]*)\(|(<=|>=|<>|[-+*\/^&=<>%(),:{};]))/y;
function lex(f) { const o = []; TOK.lastIndex = 0; while (TOK.lastIndex < f.length) { const i = TOK.lastIndex, m = TOK.exec(f); if (!m) { if (/^\s*$/.test(f.slice(i))) break; throw new Error('Cannot read formula: ' + f); }
  o.push(m[1] ? ['s', m[1].slice(1, -1).replace(/""/g, '"')] : m[2] ? ['sh', m[2].slice(0, -1).replace(/^'|'$/g, '')] : m[3] ? ['r', m[3].replace(/\$/g, '')] : m[4] ? ['n', +m[4]] : m[5] ? ['b', m[5] === 'TRUE'] : m[6] ? ['f', m[6]] : ['o', m[7]]); } return o; }
function parse(f) {
  const t = lex(f); let i = 0; const is = x => t[i] && t[i][0] === 'o' && t[i][1] === x, eat = x => { if (!is(x)) throw new Error('Expected ' + x + ' in ' + f); i++; };
  const bin = (next, ops) => () => { let a = next(); while (t[i] && t[i][0] === 'o' && ops.includes(t[i][1])) { const o = t[i++][1]; a = ['bin', o, a, next()]; } return a; };
  const prim = () => { const k = t[i++]; if (!k) throw new Error('Unexpected end in ' + f);
    if (k[0] === 'n' || k[0] === 's' || k[0] === 'b') return ['c', k[1]];
    if (k[0] === 'sh' || k[0] === 'r') { const sh = k[0] === 'sh' ? k[1] : null, a = sh ? t[i++][1] : k[1]; if (is(':')) { i++; return ['rng', sh, a, t[i++][1]]; } return ['ref', sh, a]; }
    if (k[0] === 'f') { const a = []; if (!is(')')) for (;;) { a.push(is(',') || is(')') ? ['c', 0] : cmp()); if (is(',')) i++; else break; } eat(')'); return ['fn', k[1], a]; }
    if (k[1] === '(') { const a = cmp(); eat(')'); return a; }
    if (k[1] === '{') { const a = []; while (!is('}')) { a.push(t[i++][1]); if (is(',')) i++; } i++; return ['arr', a]; }
    throw new Error('Unexpected ' + k[1] + ' in ' + f); };
  const post = () => { let a = prim(); while (is('%')) { i++; a = ['bin', '/', a, ['c', 100]]; } return a; };
  const un = () => { if (is('-')) { i++; return ['neg', un()]; } if (is('+')) { i++; return un(); } return post(); };
  const pow = bin(un, ['^']), mul = bin(pow, ['*', '/']), add = bin(mul, ['+', '-']), cat = bin(add, ['&']), cmp = bin(cat, ['=', '<>', '<', '>', '<=', '>=']);
  const r = cmp(); if (i < t.length) throw new Error('Trailing text in ' + f); return r;
}
const cache = new Map(), ast = f => { let a = cache.get(f); if (!a) { a = parse(f); cache.set(f, a); } return a; };
const N = v => { if (v === null || v === undefined || v === '') return 0; if (typeof v === 'number') return v; if (typeof v === 'boolean') return +v; const n = +v; if (isNaN(n)) throw new XErr('#VALUE!'); return n; };
const serial = d => Math.round(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)) / 864e5) + 25569;
const MON = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
const fmtDate = n => { const d = new Date((n - 25569) * 864e5); return String(d.getUTCDate()).padStart(2, '0') + ' ' + MON[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); };
function calculate(wb) {
  const S = {}; for (const s of wb.sheets) S[s.name] = s.cells; const memo = new Map(), busy = new Set();
  const val = (sh, ref) => { const c = S[sh]?.[ref]; if (!c) return null; if (c.f === undefined) return c.v ?? null; const k = sh + '!' + ref; if (memo.has(k)) { const v = memo.get(k); if (v instanceof XErr) throw v; return v; }
    if (busy.has(k)) throw new Error('Circular reference at ' + k); busy.add(k); let v; try { v = ev(ast(c.f), sh); if (Array.isArray(v)) v = v[0][0]; if (typeof v === 'number' && !isFinite(v)) v = new XErr('#DIV/0!'); } catch (e) { if (!(e instanceof XErr)) { e.message += ' at ' + k; throw e; } v = e; } busy.delete(k); memo.set(k, v); if (v instanceof XErr) throw v; return v; };
  const rng = (sh, a, b) => { const p = /([A-Z]+)(\d+)/, x = p.exec(a), y = p.exec(b), o = []; for (let r = +x[2]; r <= +y[2]; r++) { const w = []; for (let c = colOf(x[1]); c <= colOf(y[1]); c++) w.push(val(sh, letter(c) + r)); o.push(w); } return o; };
  const op = (o, a, b) => { switch (o) { case '+': return N(a) + N(b); case '-': return N(a) - N(b); case '*': return N(a) * N(b); case '/': if (N(b) === 0) throw new XErr('#DIV/0!'); return N(a) / N(b); case '^': return N(a) ** N(b); case '&': return String(a ?? '') + String(b ?? '');
    default: { if (typeof a !== typeof b) { if (a === null || a === undefined) a = typeof b === 'string' ? '' : 0; if (b === null || b === undefined) b = typeof a === 'string' ? '' : 0; } if (typeof a === 'string' && typeof b === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); } return o === '=' ? a === b : o === '<>' ? a !== b : typeof a !== typeof b ? (o[0] === '>') === (typeof a === 'string') : o === '<' ? a < b : o === '>' ? a > b : o === '<=' ? a <= b : a >= b; } } };
  const each = (o, a, b) => { if (!Array.isArray(a) && !Array.isArray(b)) return op(o, a, b); const A = Array.isArray(a) ? a : [[a]], B = Array.isArray(b) ? b : [[b]], R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length), g = (m, r, c) => m[m.length === 1 ? 0 : r][m[0].length === 1 ? 0 : c]; return Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => op(o, g(A, r, c), g(B, r, c)))); };
  const one = v => Array.isArray(v) ? v[0][0] : v;
  const ev = (n, sh) => { switch (n[0]) { case 'c': return n[1]; case 'ref': return val(n[1] || sh, n[2]); case 'rng': return rng(n[1] || sh, n[2], n[3]); case 'arr': return [n[1]]; case 'neg': { const v = ev(n[1], sh); return Array.isArray(v) ? v.map(r => r.map(x => -N(x))) : -N(v); } case 'bin': return each(n[1], ev(n[2], sh), ev(n[3], sh)); case 'fn': return fn(n[1], n[2], sh); } };
  const nums = (a, sh) => { const o = []; for (const x of a) { const v = ev(x, sh); if (Array.isArray(v)) { for (const r of v) for (const c of r) if (typeof c === 'number') o.push(c); } else if (v !== null) o.push(N(v)); } return o; };
  const qt = (a, q) => { if (!a.length) throw new XErr('#NUM!'); a.sort((x, y) => x - y); const p = (a.length - 1) * q, l = Math.floor(p); return a[l] + (p - l) * ((a[l + 1] ?? a[l]) - a[l]); };
  const crit = (v, c) => typeof c === 'string' ? String(v ?? '').toLowerCase() === c.toLowerCase() : v === c;
  const fn = (f, a, sh) => { const e = i => ev(a[i], sh), s = i => one(e(i));
    switch (f) {
      case 'SUM': return nums(a, sh).reduce((x, y) => x + y, 0); case 'MAX': { const v = nums(a, sh); return v.length ? Math.max(...v) : 0; } case 'MIN': { const v = nums(a, sh); return v.length ? Math.min(...v) : 0; }
      case 'AVERAGE': { const v = nums(a, sh); if (!v.length) throw new XErr('#DIV/0!'); return v.reduce((x, y) => x + y, 0) / v.length; } case 'MEDIAN': return qt(nums(a, sh), .5); case 'QUARTILE': return qt(nums([a[0]], sh), s(1) / 4); case 'COUNT': return nums(a, sh).length;
      case 'ABS': return Math.abs(N(s(0))); case 'ROUND': { const m = 10 ** N(s(1)), x = N(s(0)); return Math.sign(x) * Math.round(Math.abs(x) * m + 1e-9) / m; }
      case 'IF': return N(s(0)) ? s(1) : a.length > 2 ? s(2) : false; case 'IFERROR': try { return s(0); } catch (x) { if (x instanceof XErr) return s(1); throw x; } case 'AND': return a.every((_, i) => !!s(i)); case 'OR': return a.some((_, i) => !!s(i)); case 'NOT': return !s(0);
      case 'INDEX': { const m = e(0), i = N(s(1)), j = a.length > 2 ? N(s(2)) : 1, v = m.length === 1 && a.length < 3 ? m[0][i - 1] : m[i - 1]?.[j - 1]; if (v === undefined) throw new XErr('#REF!'); return v; }
      case 'SUMIF': { const r = e(0), c = s(1), v = e(2); let t = 0; for (let i = 0; i < r.length; i++) if (crit(r[i][0], c) && typeof v[i][0] === 'number') t += v[i][0]; return t; }
      case 'COUNTIF': { const c = s(1); return e(0).flat().filter(v => crit(v, c)).length; } case 'SUMPRODUCT': { let p = null; for (let i = 0; i < a.length; i++) p = p === null ? e(i) : each('*', p, e(i)); return Array.isArray(p) ? p.flat().reduce((x, y) => x + (typeof y === 'number' ? y : 0), 0) : N(p); }
      case 'DATE': return Math.round(Date.UTC(N(s(0)), N(s(1)) - 1, N(s(2))) / 864e5) + 25569; case 'TEXT': { const x = s(0), p = s(1); if (/yy/.test(p)) return fmtDate(N(x)); if (/%/.test(p)) return (N(x) * 100).toFixed((/\.(0+)/.exec(p) || ['', ''])[1].length) + '%'; return N(x).toFixed((/\.(0+)/.exec(p) || ['', ''])[1].length).replace(/\B(?=(\d{3})+(?!\d))/g, /,/.test(p) ? ',' : ''); }
      case 'ISNUMBER': try { return typeof s(0) === 'number'; } catch { return false; } default: throw new Error('Function ' + f + ' is not supported'); } };
  const res = { errors: [], count: 0, get: (sh, ref) => { try { return val(sh, ref); } catch (e) { if (e instanceof XErr) return e.code; throw e; } } };
  for (const s of wb.sheets) for (const ref in s.cells) { const c = s.cells[ref]; if (c.f === undefined) continue; res.count++; const v = res.get(s.name, ref); c.r = v; if (typeof v === 'string' && /^#(DIV|VALUE|REF|NUM|N\/A)/.test(v)) res.errors.push(s.name + '!' + ref + ' ' + v); }
  return res;
}
Object.assign(VG, { calculate, letter, colOf, serial, fmtDate });
}
