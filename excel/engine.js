/* Bộ máy tính công thức kiểu Excel. Không đụng tới giao diện, chạy được cả trong Node để kiểm thử.
   Giá trị: số, chuỗi, true/false, null (ô trống), hoặc Err. Ngày là số ngày kể từ 30/12/1899 như Excel. */
(function (root) {
"use strict";
class Err { constructor(c) { this.code = c; } toString() { return this.code; } }
const E = { NA: new Err("#N/A"), VAL: new Err("#VALUE!"), DIV: new Err("#DIV/0!"), REF: new Err("#REF!"), NAME: new Err("#NAME?"), NUM: new Err("#NUM!"), CIRC: new Err("#VÒNG!"), SYN: new Err("#LỖI!") };
const isErr = v => v instanceof Err;

/* ---------- Địa chỉ ô ---------- */
const colNum = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
const colName = n => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
const addr = (r, c) => colName(c) + r;
const parseAddr = a => { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(a); return m && { r: +m[2], c: colNum(m[1]) }; };
const parseRange = s => { const [a, b] = s.split(":"), x = parseAddr(a), y = b ? parseAddr(b) : x; return { r1: Math.min(x.r, y.r), c1: Math.min(x.c, y.c), r2: Math.max(x.r, y.r), c2: Math.max(x.c, y.c) }; };

/* ---------- Tách từ ----------
   Nhận cả hai kiểu viết: =IF(A1>0,5;1;0) của máy cài tiếng Việt và =IF(A1>0.5,1,0) của máy cài tiếng Anh. */
function tokenize(src) {
  const bare = src.replace(/"(?:[^"]|"")*"/g, '""'), semi = bare.includes(";");
  const out = []; let i = 0; const stack = [];
  const push = (t, v, s) => out.push({ t, v, s, e: i });
  while (i < src.length) {
    const ch = src[i], s = i;
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let v = ""; i++;
      for (;;) { if (i >= src.length) throw E.SYN; if (src[i] === '"') { if (src[i + 1] === '"') { v += '"'; i += 2; continue; } i++; break; } v += src[i++]; }
      push("str", v, s); continue;
    }
    let m = /^(\$?[A-Za-z]{1,3}\$?\d+)(?![\w(.])/.exec(src.slice(i));
    if (m) { i += m[0].length; push("ref", m[1].toUpperCase(), s); continue; }
    m = /^(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})(?![\w$(])/.exec(src.slice(i));
    if (m) { i += m[0].length; push("cols", [m[1], m[2]].map(x => x.replace("$", "").toUpperCase()), s); continue; }
    const inFn = stack.some(x => x);
    m = (semi || !inFn ? /^(\d+(?:[.,]\d+)?|[.,]\d+)(?:[eE][+-]?\d+)?/ : /^(\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?/).exec(src.slice(i));
    if (m) { i += m[0].length; push("num", parseFloat(m[0].replace(",", ".")), s); continue; }
    m = /^[A-Za-z_À-ỹ][\wÀ-ỹ.]*/.exec(src.slice(i));
    if (m) { i += m[0].length; push("name", m[0].toUpperCase(), s); continue; }
    m = /^(<=|>=|<>|≤|≥|≠|[-+*\/^&=<>%(),;:×÷−–])/.exec(src.slice(i));
    if (!m) throw E.SYN;
    i += m[0].length;
    const op = { "×": "*", "÷": "/", "−": "-", "–": "-", "≤": "<=", "≥": ">=", "≠": "<>" }[m[0]] || m[0];
    if (op === "(") stack.push(out.length && out[out.length - 1].t === "name");
    if (op === ")") stack.pop();
    push("op", op, s);
  }
  return out;
}

/* ---------- Cú pháp ---------- */
const astCache = new Map();
function parse(f) {
  if (astCache.has(f)) return astCache.get(f);
  let ast; try { ast = parseRaw(f.replace(/^=/, "")); } catch (e) { ast = { k: "err", v: isErr(e) ? e : E.SYN }; }
  astCache.set(f, ast); return ast;
}
function parseRaw(src) {
  const T = tokenize(src); let p = 0;
  const op = (...v) => T[p] && T[p].t === "op" && v.includes(T[p].v);
  const need = v => { if (!op(v)) throw E.SYN; p++; };
  const bin = (next, ...ops) => () => { let l = next(); while (op(...ops)) { const o = T[p++].v; l = { k: "bin", o, l, r: next() }; } return l; };
  const prim = () => {
    const t = T[p]; if (!t) throw E.SYN;
    if (t.t === "num" || t.t === "str") { p++; return { k: "lit", v: t.v }; }
    if (t.t === "cols") { p++; return { k: "rng", r1: 1, c1: Math.min(...t.v.map(colNum)), r2: Infinity, c2: Math.max(...t.v.map(colNum)) }; }
    if (t.t === "ref") {
      p++; const a = parseAddr(t.v);
      if (op(":")) { p++; const u = T[p++]; if (!u || u.t !== "ref") throw E.SYN; return { k: "rng", ...parseRange(t.v + ":" + u.v) }; }
      return { k: "ref", ...a };
    }
    if (t.t === "name") {
      p++;
      if (!op("(")) { if (t.v === "TRUE" || t.v === "FALSE") return { k: "lit", v: t.v === "TRUE" }; throw E.NAME; }
      p++; const args = [];
      if (!op(")")) for (;;) { args.push(op(",", ";") ? { k: "miss" } : expr()); if (op(",", ";")) { p++; if (op(")")) args.push({ k: "miss" }); else continue; } break; }
      if (p < T.length) need(")"); // thiếu ngoặc cuối thì tự thêm như Excel
      return { k: "fn", n: t.v, a: args };
    }
    if (op("(")) { p++; const e = expr(); if (p < T.length) need(")"); return e; }
    throw E.SYN;
  };
  const post = () => { let x = prim(); while (op("%")) { p++; x = { k: "pct", x }; } return x; };
  const un = () => { if (op("-", "+")) { const o = T[p++].v; const x = un(); return o === "-" ? { k: "neg", x } : { k: "pos", x }; } return post(); };
  const pow = bin(un, "^"), mul = bin(pow, "*", "/"), add = bin(mul, "+", "-"), cat = bin(add, "&"), cmp = bin(cat, "=", "<>", "<", ">", "<=", ">=");
  const expr = () => cmp();
  if (!T.length) throw E.SYN;
  const r = expr(); if (p < T.length) throw E.SYN; return r;
}
const walk = (n, f) => { if (!n || typeof n !== "object") return; f(n); if (n.a) n.a.forEach(x => walk(x, f)); for (const k of ["l", "r", "x"]) if (n[k] && n[k].k) walk(n[k], f); };
const functionsIn = f => { const s = new Set(); walk(parse(f), n => { if (n.k === "fn") s.add(n.n); }); return s; };
const hasRef = f => { let y = false; walk(parse(f), n => { if (n.k === "ref" || n.k === "rng") y = true; }); return y; };

/* ---------- Đổi kiểu ---------- */
function parseText(s) { // chuỗi người dùng gõ → số nếu đọc được, ngược lại undefined
  let t = String(s).trim().replace(/\s*(đ|₫|vnđ)$/i, ""); if (!t) return undefined;
  let m = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec(t);
  if (m) { const d = dateSerial(+m[3], +m[2], +m[1]), b = toDate(d); return b.getUTCDate() === +m[1] && b.getUTCMonth() === m[2] - 1 ? d : undefined; }
  let k = 1; if (/%$/.test(t)) { k = .01; t = t.slice(0, -1).trim(); }
  if (/^[-+]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t) && (t.split(".").length > 2 || /,/.test(t) || /\.\d{3}$/.test(t))) t = t.replace(/\./g, "").replace(",", ".");
  else if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) t = t.replace(/,/g, "");
  else t = t.replace(",", ".");
  return /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t) ? clean(parseFloat(t) * k) : undefined;
}
const clean = n => +n.toPrecision(15);
function num(v) {
  if (isErr(v)) throw v; if (typeof v === "number") return v; if (v == null) return 0; if (typeof v === "boolean") return +v;
  const n = parseText(v); if (n === undefined) throw E.VAL; return n;
}
const str = v => { if (isErr(v)) throw v; return v == null ? "" : v === true ? "TRUE" : v === false ? "FALSE" : typeof v === "number" ? String(clean(v)).replace(".", ",") : v; };
const bool = v => { if (isErr(v)) throw v; if (typeof v === "boolean") return v; if (typeof v === "number") return v !== 0; if (v == null) return false; if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; throw E.VAL; };

/* ---------- Ngày ---------- */
const DAY = 864e5, BASE = Date.UTC(1899, 11, 30);
const dateSerial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - BASE) / DAY);
const toDate = n => new Date(BASE + Math.floor(n) * DAY);
const ymd = v => { const n = num(v); if (n < 0) throw E.NUM; const d = toDate(n); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const lastDay = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
const addMonths = (v, k) => { const [y, m, d] = ymd(v), t = y * 12 + m - 1 + Math.trunc(k), Y = Math.floor(t / 12), M = t % 12 + 1; return dateSerial(Y, M, Math.min(d, lastDay(Y, M))); };
const today = () => { const d = new Date(); return dateSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()); };

/* ---------- So sánh, điều kiện ---------- */
const rank = v => typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2;
function cmp(a, b) { // như Excel: số < chữ < TRUE/FALSE, không phân biệt hoa thường
  if (isErr(a)) throw a; if (isErr(b)) throw b;
  if (a == null) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b == null) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === "string") { a = a.toLowerCase(); b = b.toLowerCase(); return a === b ? 0 : a.localeCompare(b, "vi") || (a < b ? -1 : 1); }
  if (typeof a === "number") { const d = a - b; return Math.abs(d) <= Math.abs(a) * 1e-15 ? 0 : d; }
  return a - b;
}
const wild = s => new RegExp("^" + s.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~([*?~])/g, (_, c) => "\u0000" + c.charCodeAt(0) + ";").replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]").replace(/\u0000(\d+);/g, (_, c) => "\\" + String.fromCharCode(c)) + "$", "i");
function criterion(c) {
  if (isErr(c)) return v => isErr(v) && v.code === c.code;
  if (c == null) c = 0;
  if (typeof c !== "string") return v => v != null && !isErr(v) && rank(v) === rank(c) && cmp(v, c) === 0;
  const m = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/.exec(c), o = m[1] || "=", t = m[2], n = parseText(t);
  if (o === "=" || o === "<>") {
    let eq;
    if (t === "") eq = m[1] ? v => v == null : v => v == null || v === "";
    else if (n !== undefined) eq = v => typeof v === "number" ? cmp(v, n) === 0 : typeof v === "string" && parseText(v) === n;
    else { const re = wild(t); eq = v => typeof v === "string" && re.test(v); }
    return o === "=" ? eq : v => !eq(v);
  }
  const x = n !== undefined ? n : t;
  return v => { if (v == null || isErr(v) || rank(v) !== rank(x)) return false; const d = cmp(v, x); return o === "<" ? d < 0 : o === ">" ? d > 0 : o === "<=" ? d <= 0 : d >= 0; };
}

/* ---------- Vùng và mảng: {m: [[...]], ref?} ---------- */
const isM = v => v && typeof v === "object" && Array.isArray(v.m);
const flat = v => isM(v) ? v.m.flat() : [v];
const one = v => isM(v) ? (v.m[0] && v.m[0][0] !== undefined ? v.m[0][0] : null) : v;
const zip = (a, b, f) => {
  if (!isM(a) && !isM(b)) return f(a, b);
  const A = isM(a) ? a.m : [[a]], B = isM(b) ? b.m : [[b]], R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
  const g = (X, i, j) => { const r = X.length === 1 ? X[0] : X[i]; if (!r) return E.NA; const v = r.length === 1 ? r[0] : r[j]; return v === undefined ? E.NA : v; };
  return { m: Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => safe(() => f(g(A, i, j), g(B, i, j))))) };
};
const safe = f => { try { return f(); } catch (e) { if (isErr(e)) return e; throw e; } };
const mapM = (v, f) => isM(v) ? { m: v.m.map(r => r.map(x => safe(() => f(x)))) } : f(v);
const nums = args => { const o = []; for (const a of args) if (isM(a)) for (const v of a.m.flat()) { if (isErr(v)) throw v; if (typeof v === "number") o.push(v); } else o.push(num(a)); return o; };

/* ---------- Làm tròn ---------- */
const fix = n => { const x = clean(n); return x; };
const round = (n, d) => { const k = 10 ** Math.trunc(d), x = fix(Math.abs(n) * k); return fix(Math.sign(n) * Math.floor(x + .5) / k); };
const roundUp = (n, d) => { const k = 10 ** Math.trunc(d); return fix(Math.sign(n) * Math.ceil(fix(Math.abs(n) * k)) / k); };
const roundDn = (n, d) => { const k = 10 ** Math.trunc(d); return fix(Math.sign(n) * Math.floor(fix(Math.abs(n) * k)) / k); };

/* ---------- Tra cứu ---------- */
function findPos(x, list, mode) { // mode 0: chính xác, 1: gần đúng tăng dần, -1: giảm dần
  if (isErr(x)) throw x;
  if (mode === 0) {
    const re = typeof x === "string" && /[*?~]/.test(x) ? wild(x) : null;
    const i = list.findIndex(v => v != null && !isErr(v) && (re ? typeof v === "string" && re.test(v) : rank(v) === rank(x == null ? 0 : x) && cmp(v, x) === 0));
    if (i < 0) throw E.NA; return i;
  }
  let k = -1; for (let i = 0; i < list.length; i++) { const v = list[i]; if (v == null || isErr(v) || rank(v) !== rank(x == null ? 0 : x)) continue; const d = cmp(v, x) * mode; if (d <= 0) k = i; else break; }
  if (k < 0) throw E.NA; return k;
}
const holidaySet = h => new Set(h === undefined ? [] : flat(h).filter(x => typeof x === "number").map(Math.floor));
function weekendTest(w) { // w: mã 1–7, 11–17 hoặc chuỗi "0000011" bắt đầu từ thứ Hai
  w = one(w); if (w == null) w = 1;
  if (typeof w === "string") { if (!/^[01]{7}$/.test(w)) throw E.VAL; return n => w[(Math.floor(n) + 5) % 7] === "1"; }
  if (w >= 1 && w <= 7) { const a = (w + 5) % 7, b = (a + 1) % 7; return n => { const d = (Math.floor(n) + 6) % 7; return d === a || d === b; }; }
  if (w >= 11 && w <= 17) return n => (Math.floor(n) + 6) % 7 === w - 11;
  throw E.NUM;
}
const countWork = (a, b, off, hol) => { a = Math.floor(a); b = Math.floor(b); const s = a <= b ? 1 : -1; let n = 0; for (let d = Math.min(a, b); d <= Math.max(a, b); d++) if (!off(d) && !hol.has(d)) n++; return n * s; };
const moveWork = (a, k, off, hol) => { a = Math.floor(a); k = Math.trunc(k); const s = Math.sign(k); let g = 0; while (k !== 0) { a += s; if (++g > 40000) throw E.NUM; if (!off(a) && !hol.has(a)) k -= s; } return a; };
const ifs = (args, from) => { const cr = []; for (let i = from; i < args.length; i += 2) cr.push([flat(args[i]), criterion(one(args[i + 1]))]); if (!cr.length) throw E.VAL; return i => cr.every(([l, f]) => { if (i >= l.length) throw E.VAL; return f(l[i]); }); };
const sameSize = (a, args, from) => { const n = flat(a).length; for (let i = from; i < args.length; i += 2) if (flat(args[i]).length !== n) throw E.VAL; };
const pick = (sum, args) => { sameSize(sum, args, 1); const t = ifs(args, 1); return flat(sum).filter((v, i) => t(i) && (isErr(v) || typeof v === "number")).map(num); };
const total = l => clean(l.reduce((s, x) => s + x, 0));
const avg = l => { if (!l.length) throw E.DIV; return total(l) / l.length; };

/* ---------- Hàm ---------- */
const F = {
  SUM: (...a) => total(nums(a)), AVERAGE: (...a) => avg(nums(a)), MIN: (...a) => { const l = nums(a); return l.length ? Math.min(...l) : 0; }, MAX: (...a) => { const l = nums(a); return l.length ? Math.max(...l) : 0; },
  PRODUCT: (...a) => nums(a).reduce((s, x) => s * x, 1), MEDIAN: (...a) => { const l = nums(a).sort((x, y) => x - y), h = l.length >> 1; if (!l.length) throw E.NUM; return l.length % 2 ? l[h] : (l[h - 1] + l[h]) / 2; },
  COUNT: (...a) => a.flatMap(x => isM(x) ? flat(x).filter(v => typeof v === "number") : typeof x === "number" || (typeof x === "string" && parseText(x) !== undefined) ? [1] : []).length,
  COUNTA: (...a) => a.flatMap(flat).filter(v => v != null).length, COUNTBLANK: r => flat(r).filter(v => v == null || v === "").length,
  COUNTIF: (r, c) => flat(r).filter(criterion(one(c))).length, COUNTIFS: (...a) => { sameSize(a[0], a, 0); const t = ifs(a, 0); return flat(a[0]).filter((_, i) => t(i)).length; },
  SUMIF: (r, c, s) => { const f = criterion(one(c)), S = flat(s === undefined ? r : s); return total(flat(r).flatMap((v, i) => f(v) && typeof S[i] === "number" ? [S[i]] : [])); },
  AVERAGEIF: (r, c, s) => { const f = criterion(one(c)), S = flat(s === undefined ? r : s); return avg(flat(r).flatMap((v, i) => f(v) && typeof S[i] === "number" ? [S[i]] : [])); },
  SUMIFS: (s, ...a) => total(pick(s, [s, ...a])), AVERAGEIFS: (s, ...a) => avg(pick(s, [s, ...a])),
  MAXIFS: (s, ...a) => { const l = pick(s, [s, ...a]); return l.length ? Math.max(...l) : 0; }, MINIFS: (s, ...a) => { const l = pick(s, [s, ...a]); return l.length ? Math.min(...l) : 0; },
  SUMPRODUCT: (...a) => { const L = a.map(flat); if (L.some(l => l.length !== L[0].length)) throw E.VAL; return total(L[0].map((_, i) => L.reduce((p, l) => { if (isErr(l[i])) throw l[i]; return p * (typeof l[i] === "number" ? l[i] : 0); }, 1))); },
  LARGE: (r, k) => { const l = nums([r]).sort((a, b) => b - a), i = num(k); if (i < 1 || i > l.length) throw E.NUM; return l[Math.ceil(i) - 1]; }, SMALL: (r, k) => { const l = nums([r]).sort((a, b) => a - b), i = num(k); if (i < 1 || i > l.length) throw E.NUM; return l[Math.ceil(i) - 1]; },
  RANK: (x, r, o) => { const l = nums([r]), v = num(x); if (!l.includes(v)) throw E.NA; return 1 + l.filter(y => o && num(o) ? y < v : y > v).length; },
  ROUND: (n, d) => round(num(n), num(d)), ROUNDUP: (n, d) => roundUp(num(n), num(d)), ROUNDDOWN: (n, d) => roundDn(num(n), num(d)), TRUNC: (n, d) => roundDn(num(n), d === undefined ? 0 : num(d)),
  INT: n => Math.floor(fix(num(n))), ABS: n => Math.abs(num(n)), MOD: (a, b) => { a = num(a); b = num(b); if (!b) throw E.DIV; return fix(a - b * Math.floor(fix(a / b))); },
  MROUND: (n, m) => { n = num(n); m = num(m); return m ? fix(round(n / m, 0) * m) : 0; }, CEILING: (n, m) => { n = num(n); m = m === undefined ? 1 : num(m); return m ? fix(Math.ceil(fix(n / m)) * m) : 0; }, FLOOR: (n, m) => { n = num(n); m = m === undefined ? 1 : num(m); if (!m) throw E.DIV; return fix(Math.floor(fix(n / m)) * m); },
  SQRT: n => { n = num(n); if (n < 0) throw E.NUM; return Math.sqrt(n); }, POWER: (a, b) => num(a) ** num(b),
  AND: (...a) => a.flatMap(x => isM(x) ? flat(x).filter(v => v != null && typeof v !== "string") : [x]).map(bool).every(Boolean), OR: (...a) => a.flatMap(x => isM(x) ? flat(x).filter(v => v != null && typeof v !== "string") : [x]).map(bool).some(Boolean), NOT: x => !bool(x), TRUE: () => true, FALSE: () => false,
  VLOOKUP: (x, t, c, ap) => { const T = tbl(t), k = Math.trunc(num(c)), i = findPos(one(x), T.map(r => r[0]), ap === undefined || bool(ap) ? 1 : 0); if (k < 1) throw E.VAL; if (k > T[0].length) throw E.REF; return T[i][k - 1]; },
  HLOOKUP: (x, t, c, ap) => { const T = tbl(t), k = Math.trunc(num(c)), i = findPos(one(x), T[0], ap === undefined || bool(ap) ? 1 : 0); if (k < 1) throw E.VAL; if (k > T.length) throw E.REF; return T[k - 1][i]; },
  XLOOKUP: (x, l, r, nf, mm) => {
    const L = flat(l), R = tbl(r), M = mm === undefined ? 0 : num(mm), v = one(x), vert = tbl(l).length > 1 || R.length === L.length; let i = -1;
    try { i = findPos(M === 2 ? v : typeof v === "string" ? v.replace(/[*?~]/g, "~$&") : v, L, 0); } catch (e) { if (e !== E.NA) throw e; }
    if (i < 0 && (M === 1 || M === -1)) { let best; L.forEach((y, j) => { if (y == null || rank(y) !== rank(v)) return; const d = cmp(y, v) * M; if (d > 0 && (best === undefined || cmp(y, best) * M < 0)) { best = y; i = j; } }); }
    if (i < 0) { if (nf !== undefined) return one(nf); throw E.NA; }
    return vert ? (R[i].length > 1 ? { m: [R[i]] } : R[i][0]) : (R.length > 1 ? { m: R.map(q => [q[i]]) } : R[0][i]);
  },
  LOOKUP: (x, l, r) => { const L = flat(l), R = r === undefined ? L : flat(r); return R[findPos(one(x), L, 1)]; },
  MATCH: (x, l, t) => findPos(one(x), flat(l), t === undefined ? 1 : Math.sign(num(t))) + 1,
  INDEX: (t, r, c) => {
    const T = tbl(t); let i = r === undefined ? 0 : Math.trunc(num(r)), j = c === undefined ? undefined : Math.trunc(num(c));
    if (j === undefined) { if (T.length === 1) { j = i; i = 1; } else j = T[0].length === 1 ? 1 : 0; }
    if (i < 0 || j < 0) throw E.VAL; if (i > T.length || j > T[0].length) throw E.REF;
    if (i && j) return T[i - 1][j - 1]; return { m: (i ? [T[i - 1]] : T).map(q => j ? [q[j - 1]] : q) };
  },
  CHOOSE: (k, ...a) => { const i = Math.trunc(num(k)); if (i < 1 || i > a.length) throw E.VAL; return a[i - 1]; },
  ROWS: r => tbl(r).length, COLUMNS: r => tbl(r)[0].length,
  LEFT: (s, n) => { n = n === undefined ? 1 : num(n); if (n < 0) throw E.VAL; return str(s).slice(0, n); }, RIGHT: (s, n) => { n = n === undefined ? 1 : Math.trunc(num(n)); if (n < 0) throw E.VAL; return n ? str(s).slice(-n) : ""; },
  MID: (s, a, n) => { a = Math.trunc(num(a)); n = num(n); if (a < 1 || n < 0) throw E.VAL; return str(s).slice(a - 1, a - 1 + Math.trunc(n)); }, LEN: s => str(s).length, TRIM: s => str(s).replace(/ +/g, " ").replace(/^ | $/g, ""),
  UPPER: s => str(s).toUpperCase(), LOWER: s => str(s).toLowerCase(), PROPER: s => str(s).toLowerCase().replace(/\p{L}+/gu, w => w[0].toUpperCase() + w.slice(1)),
  CONCAT: (...a) => a.flatMap(flat).map(str).join(""), CONCATENATE: (...a) => a.map(x => str(one(x))).join(""), TEXTJOIN: (d, ig, ...a) => { const l = a.flatMap(flat).map(str); return (bool(ig) ? l.filter(x => x !== "") : l).join(str(d)); },
  SUBSTITUTE: (s, a, b, k) => { s = str(s); a = str(a); b = str(b); if (!a) return s; if (k === undefined) return s.split(a).join(b); let i = -1, n = num(k); while (n-- > 0) { i = s.indexOf(a, i + 1); if (i < 0) return s; } return s.slice(0, i) + b + s.slice(i + a.length); },
  REPLACE: (s, a, n, t) => { s = str(s); a = num(a); n = num(n); if (a < 1 || n < 0) throw E.VAL; return s.slice(0, a - 1) + str(t) + s.slice(a - 1 + n); }, REPT: (s, n) => str(s).repeat(Math.min(1000, Math.max(0, Math.trunc(num(n))))),
  FIND: (a, s, k) => { const i = str(s).indexOf(str(a), k === undefined ? 0 : num(k) - 1); if (i < 0) throw E.VAL; return i + 1; }, SEARCH: (a, s, k) => { const o = k === undefined ? 0 : num(k) - 1, re = new RegExp(wild(str(a)).source.slice(1, -1), "i"), i = str(s).slice(o).search(re); if (i < 0) throw E.VAL; return i + o + 1; },
  EXACT: (a, b) => str(a) === str(b), VALUE: s => num(s), TEXT: (v, f) => { v = one(v); if (isErr(v)) throw v; const n = typeof v === "string" ? parseText(v) : num(v); return n === undefined ? v : textFormat(n, str(f)); },
  DATE: (y, m, d) => { const r = Math.round((Date.UTC(Math.trunc(num(y)), Math.trunc(num(m)) - 1, Math.trunc(num(d))) - BASE) / DAY); if (r < 0) throw E.NUM; return r; },
  YEAR: v => ymd(v)[0], MONTH: v => ymd(v)[1], DAY: v => ymd(v)[2], TODAY: today, NOW: () => { const d = new Date(); return today() + (d.getHours() * 60 + d.getMinutes()) / 1440; }, DAYS: (b, a) => Math.floor(num(b)) - Math.floor(num(a)),
  WEEKDAY: (v, t) => { const d = (Math.floor(num(v)) + 6) % 7; t = t === undefined ? 1 : num(t); if (t === 1) return d + 1; if (t === 2) return (d + 6) % 7 + 1; if (t === 3) return (d + 6) % 7; if (t >= 11 && t <= 17) return (d - (t - 10) + 7) % 7 + 1; throw E.NUM; },
  EDATE: (v, k) => addMonths(v, num(k)), EOMONTH: (v, k) => { const [y, m] = ymd(addMonths(dateSerial(...ymd(v).slice(0, 2), 1), num(k))); return dateSerial(y, m, lastDay(y, m)); },
  DATEDIF: (a, b, u) => {
    const A = Math.floor(num(a)), B = Math.floor(num(b)); if (A > B) throw E.NUM; const [y1, m1, d1] = ymd(A), [y2, m2, d2] = ymd(B), mo = (y2 - y1) * 12 + m2 - m1 - (d2 < d1 ? 1 : 0);
    switch (str(u).toLowerCase()) { case "d": return B - A; case "m": return mo; case "y": return Math.floor(mo / 12); case "ym": return mo % 12;
      case "md": return d2 >= d1 ? d2 - d1 : B - (dateSerial(y2, m2 - 1, 1) + Math.min(d1, lastDay(y2, m2 - 1)) - 1); case "yd": { let s = dateSerial(y2, m1, d1); if (s > B) s = dateSerial(y2 - 1, m1, d1); return B - s; } } throw E.NUM; },
  NETWORKDAYS: (a, b, h) => countWork(num(a), num(b), weekendTest(1), holidaySet(h)), "NETWORKDAYS.INTL": (a, b, w, h) => countWork(num(a), num(b), weekendTest(w), holidaySet(h)),
  WORKDAY: (a, k, h) => moveWork(num(a), num(k), weekendTest(1), holidaySet(h)), "WORKDAY.INTL": (a, k, w, h) => moveWork(num(a), num(k), weekendTest(w), holidaySet(h)),
  ISBLANK: v => one(v) == null, ISNUMBER: v => mapM(v, x => typeof x === "number"), ISTEXT: v => typeof one(v) === "string", ISERROR: v => isErr(one(v)), ISNA: v => { v = one(v); return isErr(v) && v.code === "#N/A"; }, N: v => { v = one(v); return typeof v === "number" ? v : v === true ? 1 : 0; }, NA: () => { throw E.NA; }
};
F["RANK.EQ"] = F.RANK; F["CEILING.MATH"] = F.CEILING; F["FLOOR.MATH"] = F.FLOOR;
const tbl = v => isM(v) ? v.m : [[v]];
const ARITY = { SUM: [1], AVERAGE: [1], COUNTIF: [2, 2], SUMIF: [2, 3], SUMIFS: [3], AVERAGEIFS: [3], COUNTIFS: [2], VLOOKUP: [3, 4], HLOOKUP: [3, 4], XLOOKUP: [3, 6], MATCH: [2, 3], INDEX: [2, 3], ROUND: [2, 2], ROUNDUP: [2, 2], ROUNDDOWN: [2, 2], IF: [2, 3], IFERROR: [2, 2], IFNA: [2, 2], DATEDIF: [3, 3], DATE: [3, 3], MID: [3, 3], TEXT: [2, 2], EOMONTH: [2, 2], EDATE: [2, 2], MOD: [2, 2], INT: [1, 1], YEAR: [1, 1], MONTH: [1, 1], DAY: [1, 1], LARGE: [2, 2], SMALL: [2, 2], RANK: [2, 3], LEN: [1, 1], TRIM: [1, 1], TODAY: [0, 0], WEEKDAY: [1, 2], SUBSTITUTE: [3, 4], FIND: [2, 3], SEARCH: [2, 3], NETWORKDAYS: [2, 3], "NETWORKDAYS.INTL": [2, 4], AND: [1], OR: [1], NOT: [1, 1], MIN: [1], MAX: [1] };
const RAW = new Set(["ISERROR", "ISNA", "ISBLANK", "COUNTA", "COUNT", "ISNUMBER", "ISTEXT", "COUNTIF", "COUNTBLANK"]); // hàm nhận được giá trị lỗi mà không lan lỗi

/* ---------- Tính ----------
   raw(địa chỉ) trả nội dung thô: hằng số hoặc chuỗi bắt đầu bằng "=". over: giá trị ép sẵn cho một số ô. */
class Calc {
  constructor(raw, nrow, over) { this.raw = raw; this.nrow = nrow || 200; this.over = over || null; this.memo = new Map(); this.busy = new Set(); }
  get(a) {
    if (this.memo.has(a)) return this.memo.get(a);
    if (this.over && this.over.has(a)) return this.over.get(a);
    const w = this.raw(a);
    if (typeof w !== "string" || w[0] !== "=" || w.length < 2) return w === undefined ? null : w;
    if (this.busy.has(a)) return E.CIRC;
    this.busy.add(a); const v = this.formula(w, a); this.busy.delete(a); this.memo.set(a, v); return v;
  }
  formula(f, at) { this.at = at; const v = safe(() => this.ev(parse(f))); const x = one(v); return x == null ? 0 : typeof x === "number" ? (Number.isFinite(x) ? x : E.NUM) : x; }
  ev(n) {
    switch (n.k) {
      case "lit": return n.v; case "miss": return null; case "err": throw n.v;
      case "ref": return this.get(addr(n.r, n.c));
      case "rng": { const m = []; for (let r = n.r1; r <= Math.min(n.r2, Math.max(this.nrow, n.r1)); r++) { const q = []; for (let c = n.c1; c <= n.c2; c++) q.push(this.get(addr(r, c))); m.push(q); } return { m }; }
      case "neg": return mapM(this.ev(n.x), x => -num(x)); case "pos": return this.ev(n.x); case "pct": return mapM(this.ev(n.x), x => clean(num(x) / 100));
      case "bin": return zip(this.ev(n.l), this.ev(n.r), OPS[n.o]);
      case "fn": return this.call(n);
    }
  }
  call(n) {
    const a = n.a, one1 = i => one(this.ev(a[i])), ar = ARITY[n.n];
    if (ar && (a.length < ar[0] || (ar[1] !== undefined && a.length > ar[1]))) throw E.SYN;
    switch (n.n) { // các hàm chỉ tính nhánh cần dùng
      case "IF": { const t = this.ev(a[0]); if (isM(t) && (t.m.length > 1 || t.m[0].length > 1)) { const y = this.ev(a[1]), z = a[2] ? this.ev(a[2]) : false; const p = zip(t, y, (c, v) => bool(c) ? { y: v } : null); return zip(p, z, (u, v) => u && u.y !== undefined ? u.y : isErr(u) ? u : v); } return bool(one(t)) ? this.ev(a[1]) : a[2] ? this.ev(a[2]) : false; }
      case "IFS": for (let i = 0; i + 1 < a.length; i += 2) if (bool(one1(i))) return this.ev(a[i + 1]); throw E.NA;
      case "IFERROR": { const v = safe(() => one(this.ev(a[0]))); return isErr(v) ? this.ev(a[1]) : v; }
      case "IFNA": { const v = safe(() => one(this.ev(a[0]))); return isErr(v) && v.code === "#N/A" ? this.ev(a[1]) : v; }
      case "SWITCH": { const v = one1(0); let i = 1; for (; i + 1 < a.length; i += 2) if (cmp(one1(i), v) === 0) return this.ev(a[i + 1]); if (i < a.length) return this.ev(a[i]); throw E.NA; }
      case "ROW": case "COLUMN": { const x = a[0] || parseAddr(this.at); const r = x.r1 || x.r, c = x.c1 || x.c; if (!r) throw E.VAL; return n.n === "ROW" ? r : c; }
    }
    const f = Object.prototype.hasOwnProperty.call(F, n.n) && F[n.n]; if (!f) throw E.NAME;
    const v = a.map(x => { const y = x.k === "miss" ? null : RAW.has(n.n) ? safe(() => this.ev(x)) : this.ev(x); return y; });
    return f(...v);
  }
}
const OPS = {
  "+": (a, b) => { const s = num(a) + num(b); return Math.abs(s) < 1e-15 * Math.abs(num(a)) * 4 ? 0 : s; }, "-": (a, b) => { const s = num(a) - num(b); return Math.abs(s) < 1e-15 * Math.abs(num(a)) * 4 ? 0 : s; },
  "*": (a, b) => num(a) * num(b), "/": (a, b) => { a = num(a); b = num(b); if (!b) throw E.DIV; return a / b; }, "^": (a, b) => num(a) ** num(b), "&": (a, b) => str(a) + str(b),
  "=": (a, b) => cmp(a, b) === 0, "<>": (a, b) => cmp(a, b) !== 0, "<": (a, b) => cmp(a, b) < 0, ">": (a, b) => cmp(a, b) > 0, "<=": (a, b) => cmp(a, b) <= 0, ">=": (a, b) => cmp(a, b) >= 0
};

/* ---------- Hiển thị số ---------- */
const vi = (n, lo, hi) => n.toLocaleString("vi-VN", { minimumFractionDigits: lo, maximumFractionDigits: hi, useGrouping: true });
const plain = n => { const a = Math.abs(n); if (a && (a >= 1e15 || a < 1e-9)) return String(n.toPrecision(6)).replace(".", ","); return String(+n.toPrecision(11)).replace(".", ","); };
const pad = (n, k) => String(n).padStart(k, "0");
const isDateFmt = f => /[dy]/i.test(f.replace(/"[^"]*"/g, ""));
function dateText(n, f) { const d = toDate(n), D = d.getUTCDate(), M = d.getUTCMonth() + 1, Y = d.getUTCFullYear(); return f.replace(/"([^"]*)"|yyyy|yy|mm|m|dd|d/gi, (t, q) => q !== undefined ? q : { yyyy: Y, yy: pad(Y % 100, 2), mm: pad(M, 2), m: M, dd: pad(D, 2), d: D }[t.toLowerCase()]); }
function textFormat(n, f) { // hàm TEXT: nhận "#,##0", "#.##0", "0%", "0.0", "0,0", "dd/mm/yyyy", "00000"
  const secs = f.split(";"); if (secs.length > 1 && !isDateFmt(f)) { f = n < 0 ? secs[1] : n === 0 && secs[2] !== undefined ? secs[2] : secs[0]; if (n < 0) n = Math.abs(n); }
  if (isDateFmt(f)) return dateText(n, f);
  const m = /[#0][#0.,]*/.exec(f.replace(/"[^"]*"/g, s => "\u0001".repeat(s.length))); if (!m) return f.replace(/"/g, "");
  const c = m[0], pct = /%/.test(f), g = /[#0][.,]##0/.test(c) || /[.,]000$/.test(c), dec = (g ? /[.,]##0[.,](0+)$/ : /[.,]([0#]+)$/).exec(c), k = dec ? dec[1].length : 0, lead = c.replace(/[.,].*$/, "");
  let s = g ? vi(round(pct ? n * 100 : n, k), k, k) : Math.abs(round(pct ? n * 100 : n, k)).toFixed(k).replace(".", ","); if (!g) { if (/^0+$/.test(lead)) { const [i, d] = s.split(","); s = i.padStart(lead.length, "0") + (d ? "," + d : ""); } if (n < 0) s = "-" + s; }
  return (f.slice(0, m.index) + s + f.slice(m.index + c.length)).replace(/"/g, "");
}
function show(v, fmt) {
  if (v == null) return ""; if (isErr(v)) return v.code; if (v === true) return "TRUE"; if (v === false) return "FALSE"; if (typeof v === "string") return v;
  if (!fmt) return plain(v); if (isDateFmt(fmt)) return v > 0 ? dateText(v, fmt) : "";
  if (fmt.startsWith("#,##0;")) { const r = round(v, 0); return r === 0 ? "-" : vi(r, 0, 0); }
  if (fmt.endsWith("%")) { const k = (/\.(0+)%/.exec(fmt) || ["", ""])[1].length; return vi(round(v * 100, k), k, k) + "%"; }
  if (fmt === "#,##0.##") return vi(v, 0, 2); const k = (/\.(0+)$/.exec(fmt) || ["", ""])[1].length; return vi(round(v, k), k, k);
}

/* ---------- Sửa công thức ---------- */
const outside = (f, fn) => f.replace(/("(?:[^"]|"")*")|([^"]+)/g, (_, q, t) => q || fn(t));
const REF = /(^|[^\w.$À-ỹ])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![\w(.])/g;
const shift = (f, dr, dc) => outside(f, t => t.replace(REF, (_, p, a, c, b, r) => { const C = a ? colNum(c.toUpperCase()) : colNum(c.toUpperCase()) + dc, R = b ? +r : +r + dr; return p + (C < 1 || R < 1 ? "#REF!" : a + colName(C) + b + R); }));
const pattern = (f, r0, c0) => outside(f, t => t.replace(REF, (_, p, a, c, b, r) => `${p}R${b ? r : `[${r - r0}]`}C${a ? colNum(c) : `[${colNum(c) - c0}]`}`)); // hai ô cùng mẫu khi chép xuống được từ nhau
function local(f) { // đáp án lưu kiểu tiếng Anh, hiển thị kiểu máy tiếng Việt: dấu ; và phẩy thập phân
  return outside(f, t => t.replace(/(\d)\.(\d)/g, "$1\u0001$2").replace(/,/g, "; ").replace(/\u0001/g, ","));
}
function refsIn(f) { // vị trí các tham chiếu, để tô màu trên lưới
  let T; const src = f.replace(/^=/, ""); const o = []; try { T = tokenize(src.replace(/"[^"]*$/, m => " ".repeat(m.length))); } catch (e) { return o; }
  for (let i = 0; i < T.length; i++) if (T[i].t === "ref") { if (T[i + 1] && T[i + 1].v === ":" && T[i + 2] && T[i + 2].t === "ref") { o.push({ s: T[i].s + 1, e: T[i + 2].e + 1, ...parseRange(T[i].v + ":" + T[i + 2].v) }); i += 2; } else o.push({ s: T[i].s + 1, e: T[i].e + 1, ...parseRange(T[i].v) }); }
  return o;
}

root.XL = { E, Err, isErr, Calc, parse, functionsIn, hasRef, show, textFormat, parseText, addr, parseAddr, parseRange, colName, colNum, shift, pattern, local, refsIn, cmp, F, round };
if (typeof module !== "undefined") module.exports = root.XL;
})(typeof self !== "undefined" ? self : globalThis);
