/* Chấm bài: mỗi ô được chấm hai nửa, kết quả và công thức.
   Công thức không bị so chữ với đáp án. Máy đổi số liệu đầu vào vài lần rồi tính lại: công thức viết kiểu nào cũng được, miễn vẫn ra đúng. */
(function (root) {
"use strict";
const X = root.XL || require("./engine.js"), { Calc, isErr } = X;
const isF = v => typeof v === "string" && v[0] === "=" && v.length > 1;
const cellsOf = s => { const { r1, c1, r2, c2 } = X.parseRange(s), o = []; for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) o.push(X.addr(r, c)); return o; };
const kindOf = (ex, a) => ex.cells[a] ? ex.styles[ex.cells[a][1]][0] : "";
const fmtOf = (ex, a) => ex.cells[a] ? ex.styles[ex.cells[a][1]][1] : "";
const given = (ex, a) => ex.cells[a] ? ex.cells[a][0] : null;

/* same: 2 = khớp, 1 = chỉ lệch do làm tròn, 0 = sai */
function same(a, b) {
  if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.code === b.code ? 2 : 0;
  if (a == null) a = typeof b === "number" ? 0 : ""; if (b == null) b = typeof a === "number" ? 0 : "";
  if (typeof a === "number" && typeof b === "number") { const d = Math.abs(a - b); return d <= Math.max(1e-7, Math.abs(b) * 1e-9) ? 2 : Math.abs(b) >= 1000 && d <= 1 ? 1 : 0; }
  if (typeof a !== typeof b) return 0;
  return String(a).trim().toLowerCase() === String(b).trim().toLowerCase() ? 2 : 0;
}

/* ---------- Các bộ số liệu thử ---------- */
function variant(ex, mode) { // mode: "a","b" đổi dữ liệu; "l" đổi bảng tra cứu
  const out = new Map(), seen = new Set(), k = mode === "a" ? 1 : 2;
  for (const a in ex.cells) {
    if (seen.has(a)) continue; const kd = kindOf(ex, a), v0 = given(ex, a);
    if (v0 == null || isF(v0) || (mode === "l" ? kd !== "l" : kd !== "")) continue;
    const { r, c } = X.parseAddr(a), run = [];
    for (let i = r; ; i++) { const b = X.addr(i, c), v = given(ex, b); if (v == null || kindOf(ex, b) !== kd || typeof v !== typeof v0 || isF(v)) break; run.push([b, v]); seen.add(b); }
    const n = run.length;
    run.forEach(([b, v], i) => {
      if (mode === "l") { if (typeof v === "number" && v !== 0) out.set(b, Number.isInteger(v) && v < 1000 ? v + 1 : v * 1.07); return; }
      let w = run[(i + k) % n][1];
      if (typeof w === "number") { if (w >= 1000 && !/[dy]/.test(fmtOf(ex, b))) w = Math.round(w * (mode === "a" ? 1.37 : .61) / 100) * 100; else if (n === 1 && w) w = /[dy]/.test(fmtOf(ex, b)) ? w + 40 : Number.isInteger(w) ? w + k : w * (1 + k / 10); }
      out.set(b, w);
    });
  }
  return out;
}

/* ---------- Nhóm ô: các ô chép được từ nhau tính chung một phần điểm ---------- */
const squash = list => { // gọn địa chỉ: C5:C9, D12
  const P = list.map(X.parseAddr).sort((a, b) => a.c - b.c || a.r - b.r), cols = [];
  P.forEach(p => { const l = cols[cols.length - 1]; if (l && l.c1 === p.c && l.r2 === p.r - 1) l.r2 = p.r; else cols.push({ c1: p.c, c2: p.c, r1: p.r, r2: p.r }); });
  const out = []; cols.forEach(q => { const l = out[out.length - 1]; if (l && l.r1 === q.r1 && l.r2 === q.r2 && l.c2 === q.c1 - 1) l.c2 = q.c1; else out.push(q); });
  return out.map(q => X.addr(q.r1, q.c1) + (q.r1 === q.r2 && q.c1 === q.c2 ? "" : ":" + X.addr(q.r2, q.c2))).join(", ");
};
function labelOf(ex, a) {
  const { r, c } = X.parseAddr(a); let left = "";
  for (let i = c - 1; i > 0 && !left; i--) { const v = given(ex, X.addr(r, i)), kd = kindOf(ex, X.addr(r, i)); if (kd === "l" || kd === "h") break; if (typeof v === "string" && !isF(v)) left = v.replace(/:$/, ""); }
  let head = "";
  for (let i = r - 1; i > 0; i--) { const b = X.addr(i, c), kd = kindOf(ex, b); if (kd === "h") { head = String(given(ex, b)).replace(/\n/g, " "); break; } if (!ex.key[b] && kd !== "g" && given(ex, b) == null) break; if (kd === "b") break; }
  return [head, left];
}
function groupsOf(ex) {
  if (ex._groups) return ex._groups;
  const out = [];
  if (ex.tasks) ex.tasks.forEach((t, i) => out.push({ part: 0, label: t.ask, cells: cellsOf(t.r), need: t.need || [], hint: t.hint, task: i }));
  else {
    const map = new Map();
    for (const a in ex.key) {
      const { r, c } = X.parseAddr(a), part = ex.parts.findIndex(p => r >= p.start && r <= p.end), id = part + "|" + X.pattern(ex.key[a], r, c);
      if (!map.has(id)) map.set(id, { part, cells: [], need: [] }); map.get(id).cells.push(a);
    }
    for (const g of map.values()) {
      const [head, left] = labelOf(ex, g.cells[0]), tot = /tổng cộng/i.test(left), rows = new Set(g.cells.map(a => X.parseAddr(a).r)), cols = new Set(g.cells.map(a => X.parseAddr(a).c));
      g.label = tot && rows.size === 1 ? "Dòng " + left + (cols.size === 1 && head ? ": " + head : "") : left && (g.cells.length === 1 || !head) ? left : head || left || g.cells[0];
      if (/^kiểm tra$/i.test(g.label)) g.label = "Ô Kiểm tra";
      out.push(g);
    }
  }
  out.forEach(g => { g.range = squash(g.cells); });
  const n = {}; out.forEach(g => n[g.part] = (n[g.part] || 0) + 1);
  out.forEach(g => g.points = (ex.tasks ? 100 : ex.parts[g.part].points) / n[g.part]);
  return ex._groups = out;
}

/* ---------- Đáp án ---------- */
function keyCalcs(ex) {
  if (ex._calcs) return ex._calcs;
  const mk = v => new Calc(a => a in ex.key ? ex.key[a] : v && v.has(a) ? v.get(a) : given(ex, a), ex.nrow);
  const vs = { base: null, a: variant(ex, "a"), b: variant(ex, "b"), l: variant(ex, "l") }, o = {};
  for (const k in vs) o[k] = { v: vs[k], calc: mk(vs[k]) };
  const over = new Map(); let i = 0;
  for (const a in ex.key) { const v = o.base.calc.get(a); if (!/^khớp$/i.test(v)) over.set(a, typeof v === "number" ? v * (1 + .013 * (++i % 9 + 1)) + 7 : v + "~"); }
  o.check = { over, calc: new Calc(a => given(ex, a), ex.nrow, over) };
  return ex._calcs = o;
}
const FAMILY = { VLOOKUP: ["XLOOKUP", "INDEX", "LOOKUP"], XLOOKUP: [], SUMIFS: ["SUMIF", "SUMPRODUCT"], COUNTIFS: ["SUMPRODUCT", "COUNTIF"], COUNTIF: ["COUNTIFS", "SUMPRODUCT"], ROUND: ["MROUND"], INDEX: [], MATCH: ["XMATCH"], IF: ["IFS", "SWITCH"], SUM: [], "NETWORKDAYS.INTL": [] };
const ERRS = { "#N/A": "không tìm thấy giá trị cần tra. Kiểm tra vùng tra cứu và chữ TRUE/FALSE ở cuối.", "#VALUE!": "đang tính toán với ô chứa chữ, hoặc một đối số sai kiểu.", "#DIV/0!": "đang chia cho 0 hoặc cho ô trống.", "#REF!": "tham chiếu ra ngoài bảng, hoặc số cột trong VLOOKUP/INDEX lớn hơn vùng.", "#NAME?": "sai tên hàm, hoặc chữ chưa đặt trong dấu ngoặc kép.", "#NUM!": "số hoặc ngày không hợp lệ, ví dụ ngày đầu lớn hơn ngày cuối.", "#VÒNG!": "công thức tự trỏ về chính nó.", "#LỖI!": "sai cú pháp: thiếu dấu ngoặc, dấu ngăn cách hoặc đối số." };
const refCells = (f, max) => { const s = new Set(); X.refsIn(f).forEach(q => { if ((q.r2 - q.r1 + 1) * (q.c2 - q.c1 + 1) <= max) for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) s.add(X.addr(r, c)); }); return s; };

function gradeCell(ex, a, u, uc, g) {
  const K = keyCalcs(ex), kv = K.base.calc.get(a), w = u[a], keyF = ex.key[a];
  if (w == null || w === "") return { st: "empty", val: 0, form: 0, msg: "Chưa điền." };
  const v = uc.base.get(a), s = same(v, kv), val = s ? 1 : 0;
  if (!isF(w)) return { st: val ? "half" : "bad", val, form: 0, msg: val ? "Kết quả đúng nhưng bạn gõ thẳng giá trị, chưa phải công thức. Bắt đầu bằng dấu =." : "Giá trị gõ tay và chưa đúng. Hãy viết công thức bắt đầu bằng dấu =." };
  if (isErr(v) && s < 2 && X.parse(w).k === "err") return { st: "bad", val, form: 0, msg: `${v.code}: ${ERRS[v.code] || "công thức chưa hợp lệ."}` };
  if (!X.hasRef(w) && X.hasRef(keyF)) return { st: val ? "half" : "bad", val, form: 0, msg: val ? "Kết quả đúng nhưng công thức chỉ toàn số gõ tay. Hãy trỏ tới ô dữ liệu." : "Công thức chưa trỏ tới ô dữ liệu nào." };
  const test = k => { const kk = K[k].calc.get(a); if (isErr(kk)) return 2; const c = K[k].calc, own = c.get(a), iso = same(c.formula(w, a), own); return Math.max(iso, uc[k] ? same(uc[k].get(a), own) : 0); };
  const b = test("base");
  if (!b) {
    const iso = K.base.calc.formula(w, a); let msg;
    if (isErr(iso)) msg = `${iso.code}: ${ERRS[iso.code] || ""}`;
    else {
      const mine = refCells(w, 400), miss = [...refCells(keyF, 4)].filter(x => !mine.has(x)), extra = [...mine].filter(x => !refCells(keyF, 400).has(x));
      msg = miss.length ? `Công thức chưa dùng tới ô ${miss.slice(0, 3).join(", ")}${extra.length && extra.length < 4 ? `, trong khi lại trỏ tới ${extra.slice(0, 3).join(", ")}` : ""}.` : "Đúng ô dữ liệu nhưng phép tính chưa đúng. Xem lại thứ tự tính và điều kiện.";
      if (typeof iso !== typeof kv && kv !== "" && iso !== "") msg = typeof kv === "number" ? "Ô này cần ra một con số, công thức đang ra chữ." : "Ô này cần ra chữ đúng như đề ghi, công thức đang ra giá trị khác kiểu.";
    }
    return { st: val ? "half" : "bad", val, form: 0, msg, wrong: true };
  }
  let form = 1, msg = "";
  if (/^khớp$/i.test(kv)) { const c = K.check.calc; if (!same(c.formula(w, a), c.formula(keyF, a))) { form = .5; msg = "Ô này báo \"Khớp\" cả khi số liệu lệch nhau. Hãy so sánh thật sự hai con số."; } }
  else if (test("l") === 0) { form = .5; msg = "Kết quả đúng nhưng có số gõ thẳng trong công thức. Hãy trỏ tới Bảng tra cứu để khi luật đổi chỉ cần sửa một chỗ."; }
  else if (test("a") === 0 || test("b") === 0) { form = .5; msg = "Ra đúng với số liệu này nhưng sai khi đổi dữ liệu. Kiểm tra lại điều kiện, vùng chọn và số gõ tay."; }
  if (form === 1 && b === 1) { form = .75; msg = "Lệch vài đồng do làm tròn. Xem lại chỗ đề yêu cầu ROUND."; }
  if (g.need.length) { const fs = X.functionsIn(w), lack = g.need.filter(n => !fs.has(n) && !(FAMILY[n] || []).some(y => fs.has(y))); if (lack.length && form > .5) { form = .5; msg = `Bài này luyện hàm ${lack.join(", ")}, công thức của bạn chưa dùng.`; } }
  if (!val) { const bad = [...refCells(w, 400)].filter(x => x in ex.key && !same(uc.base.get(x), K.base.calc.get(x))); msg = `Công thức ${form === 1 ? "đúng" : "gần đúng"}, nhưng kết quả lệch vì ${bad.length ? "ô " + bad.slice(0, 3).join(", ") + " chưa đúng" : "ô nguồn chưa đúng"}.${msg ? " " + msg : ""}`; }
  return { st: val && form === 1 ? "ok" : "half", val, form, msg: msg || "Đúng cả kết quả và công thức." };
}

function grade(ex, u, only) {
  const K = keyCalcs(ex), uc = {};
  for (const k of ["base", "a", "b", "l"]) uc[k] = new Calc(a => u[a] !== undefined && !(given(ex, a) != null) ? u[a] : K[k].v && K[k].v.has(a) ? K[k].v.get(a) : given(ex, a), ex.nrow);
  const cells = {}, groups = [];
  groupsOf(ex).forEach((g, gi) => {
    if (only && !only(g, gi)) return;
    const res = g.cells.map(a => cells[a] = gradeCell(ex, a, u, uc, g));
    // chép xuống mà quên $: cùng cách viết với một ô đúng trong nhóm nhưng ô này sai
    const okPat = new Set(g.cells.filter((a, i) => res[i].form >= .5 && isF(u[a])).map(a => { const p = X.parseAddr(a); return X.pattern(u[a], p.r, p.c); }));
    g.cells.forEach((a, i) => { if (res[i].wrong) { const p = X.parseAddr(a); if (okPat.has(X.pattern(u[a], p.r, p.c))) res[i].msg = "Vùng tham chiếu bị trôi khi chép công thức. Cố định bằng dấu $ (phím F4)."; } });
    const sc = res.reduce((s, x) => s + (x.val + x.form) / 2, 0) / res.length, first = res.find(x => x.st !== "ok");
    groups.push({ i: gi, part: g.part, label: g.label, range: g.range, max: g.points, score: g.points * sc, val: res.filter(x => x.val).length, form: res.filter(x => x.form === 1).length, n: res.length, filled: res.filter(x => x.st !== "empty").length,
      st: res.every(x => x.st === "ok") ? "ok" : res.every(x => x.st === "empty") ? "empty" : sc === 0 ? "bad" : "half", at: first ? g.cells[res.indexOf(first)] : null, msg: first ? first.msg : "Đúng cả kết quả và công thức." });
  });
  return { cells, groups, score: groups.reduce((s, g) => s + g.score, 0), max: groups.reduce((s, g) => s + g.max, 0) };
}
root.CHAM = { grade, groupsOf, keyCalcs, given, kindOf, fmtOf, cellsOf, isF, labelOf };
if (typeof module !== "undefined") module.exports = root.CHAM;
})(typeof self !== "undefined" ? self : globalThis);
