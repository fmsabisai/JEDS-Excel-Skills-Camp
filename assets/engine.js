/* A small Excel-compatible formula engine for the practice labs.
   No dependencies. Works in the browser and in Node (for the tests). */
(function (root) {
'use strict';
class XlErr { constructor(c) { this.c = c; } toString() { return this.c; } }
const E = c => new XlErr(c), isErr = v => v instanceof XlErr;
const NA = E('#N/A'), VAL = E('#VALUE!'), DIV = E('#DIV/0!'), NUM = E('#NUM!'), REF = E('#REF!'), NAME = E('#NAME?');
const isArr = Array.isArray; // arrays are always 2-D: [[..],[..]]

const colNum = s => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n; };
const colName = n => { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; };
const parseAddr = a => { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(a); return m && { c: colNum(m[1]), r: +m[2] }; };
const addr = (r, c) => colName(c) + r;
function expand(range) {
  const [a, b] = range.split(':'); const p = parseAddr(a), q = parseAddr(b || a), out = [];
  for (let r = Math.min(p.r, q.r); r <= Math.max(p.r, q.r); r++)
    for (let c = Math.min(p.c, q.c); c <= Math.max(p.c, q.c); c++) out.push(addr(r, c));
  return out;
}
/* Copy a formula by dr rows and dc columns, the way Excel's fill handle does. */
function translate(f, dr, dc) {
  return f.split(/("[^"]*")/).map((part, i) => i % 2 ? part :
    part.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(.])/g, (m, d1, c, d2, r, pos, str) => {
      if (pos && /[\w.]/.test(str[pos - 1])) return m;
      const nc = d1 ? colNum(c.toUpperCase()) : colNum(c.toUpperCase()) + dc, nr = d2 ? +r : +r + dr;
      return nc < 1 || nr < 1 ? '#REF!' : d1 + colName(nc) + d2 + nr;
    })).join('');
}

/* ---------- parser ---------- */
function tokenize(s) {
  const t = []; let i = 0;
  while (i < s.length) {
    const rest = s.slice(i); let m;
    if ((m = /^\s+/.exec(rest))) { i += m[0].length; continue; }
    if ((m = /^"((?:[^"]|"")*)"/.exec(rest))) t.push({ k: 's', v: m[1].replace(/""/g, '"') });
    else if ((m = /^#(REF!|N\/A|VALUE!|DIV\/0!|NUM!|NAME\?)/.exec(rest))) t.push({ k: 'e', v: m[0] });
    else if ((m = /^(\d+\.?\d*|\.\d+)(E[+-]?\d+)?/i.exec(rest))) t.push({ k: 'n', v: parseFloat(m[0]) });
    else if ((m = /^([A-Za-z_][\w.]*)\s*\(/.exec(rest))) { t.push({ k: 'f', v: m[1].toUpperCase() }); i += m[0].length; continue; }
    else if ((m = /^\$?[A-Za-z]{1,3}\$?\d+(?![\w.])/.exec(rest))) t.push({ k: 'r', v: m[0].replace(/\$/g, '').toUpperCase() });
    else if ((m = /^[A-Za-z_][\w.]*/.exec(rest))) t.push({ k: 'i', v: m[0].toUpperCase() });
    else if ((m = /^(<>|<=|>=|[-+*/^&=<>%(),:;{}])/.exec(rest))) t.push({ k: 'o', v: m[0] });
    else throw new Error('Unexpected character: ' + rest[0]);
    i += m[0].length;
  }
  return t;
}
function parse(src) {
  const t = tokenize(src.replace(/^=/, '').replace(/[−–]/g, '-').replace(/×/g, '*')); let p = 0;
  const is = v => t[p] && t[p].k === 'o' && t[p].v === v;
  const eat = v => { if (!is(v)) throw new Error(t[p] ? `Expected ${v}` : `Missing ${v}`); p++; };
  const bin = (next, ops) => () => { let l = next(); while (t[p] && t[p].k === 'o' && ops.includes(t[p].v)) { const o = t[p++].v; l = { t: 'b', o, l, r: next() }; } return l; };
  function prim() {
    const k = t[p++]; if (!k) throw new Error('The formula is incomplete');
    if (k.k === 'n') return { t: 'n', v: k.v };
    if (k.k === 's') return { t: 'n', v: k.v };
    if (k.k === 'e') return { t: 'n', v: E(k.v) };
    if (k.k === 'r') {
      if (is(':')) { p++; const b = t[p++]; if (!b || b.k !== 'r') throw new Error('Incomplete range'); return { t: 'g', a: k.v, b: b.v }; }
      return { t: 'g', a: k.v, b: k.v };
    }
    if (k.k === 'i') return k.v === 'TRUE' || k.v === 'FALSE' ? { t: 'n', v: k.v === 'TRUE' } : { t: 'i', v: k.v };
    if (k.k === 'f') {
      const a = [];
      if (!is(')')) for (;;) { a.push(is(',') || is(';') || is(')') ? { t: 'n', v: null } : expr()); if (is(',') || is(';')) p++; else break; }
      eat(')'); return { t: 'f', n: k.v, a };
    }
    if (k.v === '(') { const e = expr(); eat(')'); return e; }
    if (k.v === '{') {
      const rows = [[]];
      for (;;) { const x = unary(); rows[rows.length - 1].push(x); if (is(',')) p++; else if (is(';')) { p++; rows.push([]); } else break; }
      eat('}'); return { t: 'a', rows };
    }
    throw new Error('Unexpected ' + k.v);
  }
  const post = () => { let e = prim(); while (is('%')) { p++; e = { t: 'b', o: '/', l: e, r: { t: 'n', v: 100 } }; } return e; };
  // Excel quirk: unary minus binds tighter than ^, so =-2^2 is 4
  function unary() { if (is('-')) { p++; return { t: 'u', e: unary() }; } if (is('+')) { p++; return unary(); } return post(); }
  const pow = bin(unary, ['^']), mul = bin(pow, ['*', '/']), add = bin(mul, ['+', '-']), cat = bin(add, ['&']);
  const expr = bin(cat, ['=', '<>', '<', '>', '<=', '>=']);
  const e = expr(); if (p < t.length) throw new Error('Unexpected ' + t[p].v); return e;
}

/* ---------- values ---------- */
const num = v => { if (isErr(v)) return v; if (v === null || v === '') return v === '' ? VAL : 0; if (typeof v === 'number') return v; if (typeof v === 'boolean') return +v; const n = Number(String(v).trim()); return isNaN(n) || String(v).trim() === '' ? VAL : n; };
const str = v => v === null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(+v.toPrecision(15)) : String(v);
const mat = v => isArr(v) ? v : [[v]], flat = v => mat(v).flat();
const fin = x => typeof x === 'number' && !isFinite(x) ? NUM : x;
function cast(fn, ...vs) { // broadcast scalars and arrays, element by element
  if (!vs.some(isArr)) return fn(...vs);
  const ms = vs.map(mat), R = Math.max(...ms.map(m => m.length)), C = Math.max(...ms.map(m => m[0].length));
  return Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => fn(...ms.map(m => { const row = m[m.length === 1 ? 0 : r]; const v = row && row[row.length === 1 ? 0 : c]; return v === undefined ? NA : v; }))));
}
const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
function cmp(a, b) {
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
  return a < b ? -1 : a > b ? 1 : 0;
}
function op(o, a, b) {
  if (isErr(a)) return a; if (isErr(b)) return b;
  if (o === '&') return str(a) + str(b);
  if ('=<>'.includes(o[0])) { const c = cmp(a, b); return { '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 }[o]; }
  a = num(a); b = num(b); if (isErr(a)) return a; if (isErr(b)) return b;
  if (o === '/') return b === 0 ? DIV : a / b;
  return fin(o === '+' ? a + b : o === '-' ? a - b : o === '*' ? a * b : Math.pow(a, b));
}
const nums = args => { const out = []; for (const a of args) { if (isArr(a)) { for (const v of a.flat()) { if (isErr(v)) throw v; if (typeof v === 'number') out.push(v); } } else { const n = num(a); if (isErr(n)) throw n; out.push(n); } } return out; };
const N = v => { const n = num(isArr(v) ? v[0][0] : v); if (isErr(n)) throw n; return n; };
const sum = a => a.reduce((x, y) => x + y, 0), mean = a => { if (!a.length) throw DIV; return sum(a) / a.length; };
const dev = (a, d) => { if (a.length - d <= 0) throw DIV; const m = mean(a); return sum(a.map(x => (x - m) ** 2)) / (a.length - d); };
const math1 = f => a => cast(v => { const n = num(v); return isErr(n) ? n : fin(f(n)); }, a);
const math2 = f => (a, b = 0) => cast((x, y) => { x = num(x); y = num(y); return isErr(x) ? x : isErr(y) ? y : fin(f(x, y)); }, a, b);
const snap = x => +x.toPrecision(15);
const round = (x, d) => { const s = Math.sign(x), p = 10 ** d; return s * Math.round(snap(Math.abs(x) * p)) / p; };
function pairs(ys, xs) { const y = flat(ys), x = flat(xs); if (y.length !== x.length) throw NA; const P = x.map((v, i) => [v, y[i]]).filter(q => typeof q[0] === 'number' && typeof q[1] === 'number'); if (P.length < 2) throw DIV; return P; }
function fit(ys, xs) { const P = pairs(ys, xs), mx = mean(P.map(q => q[0])), my = mean(P.map(q => q[1])); let sxy = 0, sxx = 0, syy = 0; for (const [x, y] of P) { sxy += (x - mx) * (y - my); sxx += (x - mx) ** 2; syy += (y - my) ** 2; } if (!sxx) throw DIV; const m = sxy / sxx; return { m, b: my - m * mx, r: sxy / Math.sqrt(sxx * syy) }; }
function criterion(c) {
  if (typeof c !== 'string') return v => v !== null && cmp(v, c) === 0;
  const m = /^(<>|<=|>=|=|<|>)?(.*)$/s.exec(c), o = m[1] || '=', raw = m[2], n = raw.trim() !== '' && !isNaN(raw) ? +raw : null;
  if (n !== null) return v => typeof v === 'number' ? op(o, v, n) : o === '<>';
  const re = new RegExp('^' + raw.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i');
  if (o === '=') return v => typeof v === 'string' && re.test(v);
  if (o === '<>') return v => !(typeof v === 'string' && re.test(v));
  return v => typeof v === 'string' && op(o, v, raw);
}
function filterIfs(target, args) { const T = flat(target); let keep = T.map(() => true); for (let i = 0; i < args.length; i += 2) { const R = flat(args[i]); if (R.length !== T.length) throw VAL; const f = criterion(isArr(args[i + 1]) ? args[i + 1][0][0] : args[i + 1]); keep = keep.map((k, j) => k && f(R[j])); } return T.filter((v, j) => keep[j]); }
const onlyNums = a => a.filter(v => typeof v === 'number');
function lookupIdx(v, list, mode) { // 0 exact, -1 exact or next smaller, 1 exact or next larger
  let best = -1; for (let i = 0; i < list.length; i++) { if (list[i] === null || rank(list[i]) !== rank(v)) continue; const c = cmp(list[i], v); if (c === 0) return i; if (mode === -1 && c < 0 && (best < 0 || cmp(list[i], list[best]) > 0)) best = i; if (mode === 1 && c > 0 && (best < 0 || cmp(list[i], list[best]) < 0)) best = i; } return best;
}
function lu(M) { // returns {det, inv}
  const n = M.length; if (M.some(r => r.length !== n)) throw VAL;
  const A = M.map((r, i) => [...r.map(N), ...r.map((_, j) => +(i === j))]); let det = 1;
  for (let i = 0; i < n; i++) { let p = i; for (let r = i + 1; r < n; r++) if (Math.abs(A[r][i]) > Math.abs(A[p][i])) p = r; if (Math.abs(A[p][i]) < 1e-13) return { det: 0 }; if (p !== i) { [A[p], A[i]] = [A[i], A[p]]; det = -det; } const d = A[i][i]; det *= d; A[i] = A[i].map(v => v / d); for (let r = 0; r < n; r++) if (r !== i) { const k = A[r][i]; if (k) A[r] = A[r].map((v, c) => v - k * A[i][c]); } }
  return { det, inv: A.map(r => r.slice(n)) };
}
const erf = x => { const z = Math.abs(x); if (z > 6) return Math.sign(x); let s = z, t = z; for (let n = 1; n < 200; n++) { t *= -z * z / n; const a = t / (2 * n + 1); s += a; if (Math.abs(a) < 1e-17) break; } return Math.sign(x) * 2 / Math.sqrt(Math.PI) * s; };
const phi = z => 0.5 * (1 + erf(z / Math.SQRT2));
const ncdf = (x, m, s) => phi((x - m) / s);
const ninv = p => { if (p <= 0 || p >= 1) throw NUM; let a = -9, b = 9; for (let i = 0; i < 200; i++) { const c = (a + b) / 2; if (phi(c) < p) a = c; else b = c; } return (a + b) / 2; };
const npv = (r, f) => sum(f.map((v, i) => v / (1 + r) ** (i + 1)));
const U = { m: ['L', 1], mm: ['L', 1e-3], cm: ['L', 1e-2], km: ['L', 1e3], ft: ['L', .3048], in: ['L', .0254], yd: ['L', .9144], mi: ['L', 1609.344], g: ['M', 1], kg: ['M', 1e3], lbm: ['M', 453.59237], N: ['F', 1], kN: ['F', 1e3], lbf: ['F', 4.4482216152605], Pa: ['P', 1], kPa: ['P', 1e3], MPa: ['P', 1e6], GPa: ['P', 1e9], atm: ['P', 101325], psi: ['P', 6894.757293168361], J: ['E', 1], kJ: ['E', 1e3], MJ: ['E', 1e6], Wh: ['E', 3600], kWh: ['E', 3.6e6], BTU: ['E', 1055.05585262], W: ['W', 1], kW: ['W', 1e3], MW: ['W', 1e6], HP: ['W', 745.69987158227], l: ['V', 1e-3], L: ['V', 1e-3], m3: ['V', 1], gal: ['V', .003785411784], hr: ['T', 3600], mn: ['T', 60], min: ['T', 60], sec: ['T', 1], s: ['T', 1], day: ['T', 86400] };
const toC = { C: x => x, F: x => (x - 32) / 1.8, K: x => x - 273.15 }, fromC = { C: x => x, F: x => x * 1.8 + 32, K: x => x + 273.15 };

const F = {
  SUM: (...a) => sum(nums(a)), PRODUCT: (...a) => nums(a).reduce((x, y) => x * y, 1), AVERAGE: (...a) => mean(nums(a)),
  MIN: (...a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; }, MAX: (...a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (...a) => onlyNums(a.flatMap(flat)).length, COUNTA: (...a) => a.flatMap(flat).filter(v => v !== null).length,
  MEDIAN: (...a) => { const n = nums(a).sort((x, y) => x - y), k = n.length >> 1; if (!n.length) throw NUM; return n.length % 2 ? n[k] : (n[k - 1] + n[k]) / 2; },
  'STDEV.S': (...a) => Math.sqrt(dev(nums(a), 1)), 'STDEV.P': (...a) => Math.sqrt(dev(nums(a), 0)), 'VAR.S': (...a) => dev(nums(a), 1), 'VAR.P': (...a) => dev(nums(a), 0),
  SUMSQ: (...a) => sum(nums(a).map(x => x * x)),
  PI: () => Math.PI, SQRT: math1(Math.sqrt), ABS: math1(Math.abs), EXP: math1(Math.exp), LOG10: math1(x => x <= 0 ? NaN : Math.log10(x)), LN: math1(x => x <= 0 ? NaN : Math.log(x)),
  LOG: (a, b = 10) => math2((x, y) => x <= 0 ? NaN : y === 10 ? Math.log10(x) : Math.log(x) / Math.log(y))(a, b),
  SIN: math1(Math.sin), COS: math1(Math.cos), TAN: math1(Math.tan), ASIN: math1(Math.asin), ACOS: math1(Math.acos), ATAN: math1(Math.atan), SINH: math1(Math.sinh), COSH: math1(Math.cosh), TANH: math1(Math.tanh),
  RADIANS: math1(x => x * Math.PI / 180), DEGREES: math1(x => x * 180 / Math.PI), INT: math1(Math.floor), SIGN: math1(Math.sign), POWER: math2(Math.pow),
  ATAN2: math2((x, y) => Math.atan2(y, x)), MOD: math2((a, b) => a - b * Math.floor(a / b)),
  ROUND: math2(round), ROUNDUP: math2((x, d) => Math.sign(x) * Math.ceil(snap(Math.abs(x) * 10 ** d)) / 10 ** d), ROUNDDOWN: math2((x, d) => Math.sign(x) * Math.floor(snap(Math.abs(x) * 10 ** d)) / 10 ** d),
  CEILING: math2((x, s) => s ? Math.ceil(snap(x / s)) * s : 0), 'CEILING.MATH': (x, s = 1) => math2((a, b) => Math.ceil(snap(a / b)) * b)(x, s), FLOOR: math2((x, s) => Math.floor(snap(x / s)) * s), MROUND: math2((x, s) => Math.round(snap(x / s)) * s),
  CONVERT: (x, a, b) => { x = N(x); if (toC[a] && fromC[b]) return fromC[b](toC[a](x)); const p = U[a], q = U[b]; if (!p || !q || p[0] !== q[0]) throw NA; return x * p[1] / q[1]; },
  AND: (...a) => { const v = a.flatMap(flat).filter(x => x !== null && typeof x !== 'string'); v.forEach(x => { if (isErr(x)) throw x; }); return v.every(Boolean); },
  OR: (...a) => { const v = a.flatMap(flat).filter(x => x !== null && typeof x !== 'string'); v.forEach(x => { if (isErr(x)) throw x; }); return v.some(Boolean); },
  NOT: a => cast(v => isErr(v) ? v : !v, a), NA: () => NA, ISNUMBER: a => cast(v => typeof v === 'number', a), ISBLANK: a => cast(v => v === null, a), ISERROR: a => cast(isErr, a),
  SUMPRODUCT: (...a) => { const m = a.map(mat); m.forEach(x => { if (x.length !== m[0].length || x[0].length !== m[0][0].length) throw VAL; }); const f = m.map(x => x.flat()); return sum(f[0].map((_, i) => f.reduce((p, x) => { if (isErr(x[i])) throw x[i]; return p * (typeof x[i] === 'number' ? x[i] : 0); }, 1))); },
  SUMIFS: (t, ...a) => sum(onlyNums(filterIfs(t, a))), COUNTIFS: (...a) => filterIfs(a[0], a).length, AVERAGEIFS: (t, ...a) => mean(onlyNums(filterIfs(t, a))),
  MAXIFS: (t, ...a) => Math.max(0, ...onlyNums(filterIfs(t, a))), MINIFS: (t, ...a) => { const v = onlyNums(filterIfs(t, a)); return v.length ? Math.min(...v) : 0; },
  SUMIF: (r, c, t) => sum(onlyNums(filterIfs(t || r, [r, c]))), COUNTIF: (r, c) => filterIfs(r, [r, c]).length, AVERAGEIF: (r, c, t) => mean(onlyNums(filterIfs(t || r, [r, c]))),
  MATCH: (v, l, m = 1) => { const L = flat(l); let i; if (N(m) === 0) { const f = criterion(v); i = L.findIndex(x => f(x)); } else if (N(m) > 0) { i = -1; for (let k = 0; k < L.length; k++) { if (L[k] === null || rank(L[k]) !== rank(v)) continue; if (cmp(L[k], v) <= 0) i = k; else break; } } else { i = -1; for (let k = 0; k < L.length; k++) if (cmp(L[k], v) >= 0) i = k; else break; } if (i < 0) throw NA; return i + 1; },
  INDEX: (m, r, c) => { m = mat(m); r = r === null || r === undefined ? 0 : N(r); if (c === undefined && m.length === 1) { c = r; r = 1; } c = c === undefined || c === null ? (m[0].length === 1 ? 1 : 0) : N(c); if (r > m.length || c > m[0].length || r < 0 || c < 0) throw REF; if (!r && !c) return m; if (!c) return [m[r - 1]]; if (!r) return m.map(x => [x[c - 1]]); return m[r - 1][c - 1]; },
  XLOOKUP: (v, l, ret, nf, mode = 0) => { const L = flat(l), R = mat(ret); return cast(x => { const i = lookupIdx(x, L, N(mode || 0)); if (i < 0) return nf === undefined || nf === null ? NA : nf; return mat(l).length > 1 ? (R[i].length === 1 ? R[i][0] : R[i][0]) : R[0][i]; }, v); },
  VLOOKUP: (v, t, c, ap = true) => { const T = mat(t), L = T.map(r => r[0]); let i; if (ap === false || ap === 0) i = L.findIndex(criterion(v)); else { i = -1; for (let k = 0; k < L.length; k++) { if (cmp(L[k], v) <= 0) i = k; else break; } } if (i < 0) throw NA; if (N(c) > T[0].length) throw REF; return T[i][N(c) - 1]; },
  SLOPE: (y, x) => fit(y, x).m, INTERCEPT: (y, x) => fit(y, x).b, CORREL: (y, x) => fit(y, x).r, RSQ: (y, x) => fit(y, x).r ** 2, 'FORECAST.LINEAR': (v, y, x) => { const f = fit(y, x); return f.m * N(v) + f.b; },
  LINEST: (y, x) => { const f = fit(y, x); return [[f.m, f.b]]; },
  'NORM.DIST': (x, m, s, c) => { x = N(x); m = N(m); s = N(s); return N(c) ? ncdf(x, m, s) : Math.exp(-((x - m) ** 2) / (2 * s * s)) / (s * Math.sqrt(2 * Math.PI)); }, 'NORM.S.DIST': (z, c) => N(c) ? phi(N(z)) : Math.exp(-(N(z) ** 2) / 2) / Math.sqrt(2 * Math.PI), 'NORM.S.INV': p => ninv(N(p)), 'NORM.INV': (p, m, s) => N(m) + N(s) * ninv(N(p)),
  PMT: (r, n, pv, fv = 0, ty = 0) => { r = N(r); n = N(n); pv = N(pv); fv = N(fv); if (!r) return -(pv + fv) / n; const k = (1 + r) ** n; return -(pv * k + fv) * r / ((k - 1) * (1 + r * N(ty))); },
  PV: (r, n, pmt, fv = 0) => { r = N(r); n = N(n); if (!r) return -(N(pmt) * n + N(fv)); const k = (1 + r) ** n; return -(N(pmt) * (k - 1) / r + N(fv)) / k; },
  FV: (r, n, pmt, pv = 0) => { r = N(r); n = N(n); if (!r) return -(N(pv) + N(pmt) * n); const k = (1 + r) ** n; return -(N(pv) * k + N(pmt) * (k - 1) / r); },
  NPV: (r, ...f) => npv(N(r), nums(f)),
  IRR: f => { const v = nums([f]), g = r => v.reduce((s, x, i) => s + x / (1 + r) ** i, 0); let a = -.99, b = 10; if (g(a) * g(b) > 0) throw NUM; for (let i = 0; i < 300; i++) { const c = (a + b) / 2; if (g(a) * g(c) <= 0) b = c; else a = c; } return (a + b) / 2; },
  SLN: (c, s, n) => (N(c) - N(s)) / N(n), SYD: (c, s, n, p) => (N(c) - N(s)) * (N(n) - N(p) + 1) * 2 / (N(n) * (N(n) + 1)),
  MMULT: (a, b) => { a = mat(a); b = mat(b); if (a[0].length !== b.length) throw VAL; return a.map(r => b[0].map((_, j) => sum(r.map((v, k) => N(v) * N(b[k][j]))))); },
  MINVERSE: a => { const r = lu(mat(a)); if (!r.inv) throw NUM; return r.inv; }, MDETERM: a => lu(mat(a)).det, TRANSPOSE: a => { a = mat(a); return a[0].map((_, j) => a.map(r => r[j])); },
  SEQUENCE: (r, c = 1, s = 1, d = 1) => { r = N(r); c = N(c ?? 1); s = N(s ?? 1); d = N(d ?? 1); return Array.from({ length: r }, (_, i) => Array.from({ length: c }, (_, j) => s + d * (i * c + j))); },
  LEN: a => cast(v => str(v).length, a), LEFT: (a, n = 1) => cast(v => str(v).slice(0, N(n)), a), RIGHT: (a, n = 1) => cast(v => N(n) ? str(v).slice(-N(n)) : '', a), MID: (a, s, n) => cast(v => str(v).substr(N(s) - 1, N(n)), a),
  TRIM: a => cast(v => isErr(v) ? v : str(v).trim().replace(/ +/g, ' '), a), UPPER: a => cast(v => str(v).toUpperCase(), a), LOWER: a => cast(v => str(v).toLowerCase(), a), PROPER: a => cast(v => str(v).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (m, x, y) => x + y.toUpperCase()), a),
  VALUE: a => cast(v => num(v), a), SUBSTITUTE: (a, o, n) => cast(v => isErr(v) ? v : str(v).split(str(o)).join(str(n)), a), CONCAT: (...a) => a.flatMap(flat).map(str).join(''), CONCATENATE: (...a) => a.map(str).join(''),
  FIND: (f, t, s = 1) => { const i = str(isArr(t) ? t[0][0] : t).indexOf(str(f), N(s) - 1); if (i < 0) throw VAL; return i + 1; },
};
F.STDEV = F['STDEV.S']; F.FORECAST = F['FORECAST.LINEAR'];

/* ---------- worksheet ---------- */
class Sheet {
  constructor(cells) { this.raw = Object.assign({}, cells); this.recalc(); }
  recalc() {
    this.spill = {}; this.busy = new Set();
    for (let pass = 0; pass < 5; pass++) { // a spilled result can feed another one, so repeat until stable
      this.memo = {}; const spills = {};
      for (const a in this.raw) { const v = this.formula(a) ? this.full(a) : null; if (isArr(v)) { const o = parseAddr(a); v.forEach((r, i) => r.forEach((x, j) => { if (i || j) spills[addr(o.r + i, o.c + j)] = x; })); } }
      const same = String(Object.entries(spills)) === String(Object.entries(this.spill));
      this.spill = spills; if (same) break;
    }
    this.memo = {};
  }
  formula(a) { const r = this.raw[a]; return typeof r === 'string' && r[0] === '=' && r.length > 1; }
  full(a) {
    if (a in this.memo) return this.memo[a];
    if (this.busy.has(a)) return E('#CIRC!');
    this.busy.add(a); let v;
    try { v = this.ev(parse(this.raw[a]), {}); if (v === null) v = 0; } catch (e) { v = isErr(e) ? e : NAME; if (!isErr(e)) this.lastError = e.message; }
    this.busy.delete(a); return this.memo[a] = v;
  }
  get(a) {
    const r = this.raw[a];
    if (r === undefined || r === null || r === '') return a in this.spill ? this.spill[a] : null;
    if (!this.formula(a)) return r;
    const v = this.full(a); return isArr(v) ? v[0][0] : v;
  }
  ev(n, env) {
    switch (n.t) {
      case 'n': return n.v;
      case 'i': if (n.v in env) return env[n.v]; throw NAME;
      case 'g': { if (n.a === n.b) return this.get(n.a); const p = parseAddr(n.a), q = parseAddr(n.b), out = []; for (let r = Math.min(p.r, q.r); r <= Math.max(p.r, q.r); r++) { const row = []; for (let c = Math.min(p.c, q.c); c <= Math.max(p.c, q.c); c++) row.push(this.get(addr(r, c))); out.push(row); } return out; }
      case 'a': return n.rows.map(r => r.map(x => this.ev(x, env)));
      case 'u': return cast(v => { v = num(v); return isErr(v) ? v : -v; }, this.ev(n.e, env));
      case 'b': return cast((a, b) => op(n.o, a, b), this.ev(n.l, env), this.ev(n.r, env));
      case 'f': return this.call(n, env);
    }
  }
  call(n, env) {
    const a = n.a, ev = i => this.ev(a[i], env);
    const truth = v => { v = isArr(v) ? v[0][0] : v; if (isErr(v)) throw v; if (typeof v === 'string') throw VAL; return !!v; };
    if (n.n === 'IF') {
      if (a.length < 2) throw NAME;
      const c = ev(0);
      if (isArr(c)) return cast((x, y, z) => isErr(x) ? x : x ? y : z, c, ev(1), a.length > 2 ? ev(2) : false);
      return truth(c) ? ev(1) : a.length > 2 ? ev(2) : false;
    }
    if (n.n === 'IFS') { for (let i = 0; i + 1 < a.length; i += 2) if (truth(ev(i))) return ev(i + 1); throw NA; }
    if (n.n === 'IFERROR' || n.n === 'IFNA') { let v; try { v = ev(0); } catch (e) { if (!isErr(e)) throw e; v = e; } return cast(x => isErr(x) && (n.n === 'IFERROR' || x.c === '#N/A') ? ev(1) : x, v); }
    if (n.n === 'LET') { const e2 = Object.assign({}, env); for (let i = 0; i + 1 < a.length; i += 2) { if (a[i].t !== 'i') throw NAME; e2[a[i].v] = this.ev(a[i + 1], e2); } return this.ev(a[a.length - 1], e2); }
    if (n.n === 'ISERROR') { let v; try { v = ev(0); } catch (e) { v = e; } return cast(isErr, v); }
    const f = F[n.n.replace(/^_XLFN\./, '')]; if (!f) throw NAME;
    const args = a.map((_, i) => ev(i)); for (const x of args) if (isErr(x) && n.n !== 'COUNT') throw x;
    return fin(f(...args));
  }
}

const near = (a, b) => { if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.c === b.c; if (typeof b === 'number') return typeof a === 'number' && Math.abs(a - b) <= 1e-6 * Math.abs(b) + 1e-10; if (typeof b === 'string') return typeof a === 'string' && a.trim().toLowerCase() === b.trim().toLowerCase(); return a === b; };
function fillCells(cells, target, f) { // write f in target.cell, copied over target.fill
  if (!target.fill) { cells[target.cell] = f; return; }
  const o = parseAddr(target.cell);
  for (const a of expand(target.fill)) { const p = parseAddr(a); cells[a] = typeof f === 'string' && f[0] === '=' ? translate(f, p.r - o.r, p.c - o.c) : f; }
}
/* Marks one target. The formula is run on the visible inputs and again on changed inputs,
   so a typed-in number or a wrong $ reference is caught. */
function grade(lab, target, input) {
  if (input === '' || input === undefined || input === null) return { ok: false, why: 'empty' };
  if (typeof input === 'string' && input[0] === '=') { try { parse(input); } catch (e) { return { ok: false, why: 'syntax', msg: e.message }; } }
  const zone = expand(target.spill || target.fill || target.cell), trials = [lab.cells];
  const vary = lab.vary || [];
  [[1.13, .07], [.79, .05]].forEach(([k, d], t) => { const c = Object.assign({}, lab.cells); vary.forEach((a, i) => { if (typeof c[a] === 'number') c[a] = +(c[a] * (k + d * (i % 4))).toPrecision(6); }); if (lab.alts && lab.alts[t]) Object.assign(c, lab.alts[t]); trials.push(c); });
  for (let t = 0; t < trials.length; t++) {
    const k = Object.assign({}, trials[t]), s = Object.assign({}, trials[t]);
    for (const g of lab.targets) { fillCells(k, g, g.f); fillCells(s, g, g === target ? input : g.f); }
    const K = new Sheet(k), S = new Sheet(s);
    for (const a of zone) if (!near(S.get(a), K.get(a))) return { ok: false, why: t ? 'fragile' : a === target.cell || target.spill ? 'wrong' : 'copy', at: a, got: S.get(a) };
  }
  return { ok: true };
}
const api = { Sheet, parse, translate, expand, parseAddr, addr, colName, colNum, grade, fillCells, isErr, functions: Object.keys(F).concat(['IF', 'IFS', 'IFERROR', 'IFNA', 'LET']) };
if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.XL = api;
})(typeof window === 'undefined' ? globalThis : window);
