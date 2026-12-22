/* Các trang học Excel: trang chủ, bài học hàm, đề thực hành, bảng tra hàm, lưu tiến độ. */
(function () {
"use strict";
const { L, STAGES, build, byId } = self.HAM, G = self.CHAM, X = self.XL, { Sheet, DOC, esc } = self.BANG, $ = id => document.getElementById(id);
const DE = [["Chấm công", "COUNTIF, COUNTA, SUMIFS, WEEKDAY", 45, "b5-1"], ["Bảng lương", "ROUND, MIN, MAX, VLOOKUP, SUMIFS", 60, "b5-2"], ["Thuế TNCN", "VLOOKUP gần đúng, MATCH, quyết toán năm", 45, "b4-4"], ["Bảo hiểm bắt buộc", "INDEX, áp sàn và trần, IF lồng nhau", 50, "b3-2"], ["Làm thêm, phép năm, trợ cấp", "DATEDIF, DATE, INT, MOD", 45, "b2-4"], ["Thang lương và tăng lương", "VLOOKUP, INDEX và MATCH, SUMIFS", 45, "b6-1"], ["KPI và thưởng", "VLOOKUP gần đúng, COUNTIF, SUMIFS", 30, "b6-5"]];
const FILE = ["01-bang-cham-cong", "02-bang-luong", "03-thue-tncn", "04-bao-hiem", "05-lam-them-phep-tro-cap", "06-thang-luong-tang-luong", "07-kpi-thuong"].map(x => x + ".xlsx");
const pt = n => Math.floor(n + 1e-6), isWs = id => /^de-[1-7]$/.test(id) || !!byId[id];

/* ---------- Lưu bài: trình duyệt luôn lưu; trong Claude còn lưu theo tài khoản để mở trên máy khác ---------- */
const Store = {
  m: {}, db: null, uid: null, tm: {},
  read(id) { if (this.m[id]) return this.m[id]; let v = null; try { v = JSON.parse(localStorage.getItem("cb_xl_" + id)); } catch (e) {} return this.m[id] = v && typeof v === "object" ? v : { c: {}, best: null, t: 0 }; },
  local(id) { try { localStorage.setItem("cb_xl_" + id, JSON.stringify(this.m[id])); } catch (e) {} },
  save(id, ch) { const v = Object.assign(this.read(id), ch, { t: Date.now() }); this.local(id); if (this.db) { clearTimeout(this.tm[id]); this.tm[id] = setTimeout(() => this.push(id), 1500); } return v; },
  async push(id) { if (!this.db) return; const v = this.read(id); try { await this.db.doc(`data/users/${this.uid}/${id}`).set({ id, c: JSON.stringify(v.c), best: v.best, t: v.t, g: !!v.g, seen: v.seen || 0 }); } catch (e) {} },
  async sync() {
    try {
      if (!window.claude || !window.claude.use) return; const [db, user] = await Promise.all([window.claude.use("db"), window.claude.use("user")]); if (!db || !user) return; const uid = await user.id(); if (!uid) return;
      const snap = await db.collection("data/users/" + uid).get(), got = new Set(); this.db = db; this.uid = uid;
      snap.docs.forEach(s => {
        const d = s.data(); if (!d || !isWs(d.id)) return; got.add(d.id); const v = this.read(d.id), best = Math.max(v.best == null ? -1 : v.best, typeof d.best === "number" ? d.best : -1); let c = null; try { c = JSON.parse(d.c); } catch (e) {}
        if (d.t > (v.t || 0) && c && typeof c === "object") { Object.assign(v, { c, t: d.t, g: !!d.g, seen: d.seen || 0 }); this.local(d.id); if (cur && cur.id === d.id && !cur.touched) show(d.id); } else if (v.t > d.t) this.push(d.id);
        if (best >= 0 && best !== v.best) { v.best = best; this.local(d.id); }
      });
      [...L.map(l => l.id), ...DE.map((_, i) => "de-" + (i + 1))].forEach(id => { if (!got.has(id) && this.read(id).t) this.push(id); }); lists();
    } catch (e) {}
  }
};
const scoreText = b => b == null ? "" : pt(b) + "/100", scoreCls = b => b == null ? "" : b >= 99.99 ? " done" : " part";

/* ---------- Trang chủ, danh sách ---------- */
const lessonRow = (l, i) => { const b = Store.read(l.id).best; return `<li><a class="lrow xl-row" href="#${l.id}"><span class="ln">${i + 1}</span><span class="lt"><b>${esc(l.t)}</b><small>${esc(l.lead)}</small></span><span class="fns">${esc(l.fn.join("  "))}</span><span class="sc${scoreCls(b)}">${scoreText(b) || l.min + "′"}</span></a></li>`; };
const exCard = (d, i) => { const id = "de-" + (i + 1), v = Store.read(id), n = Object.keys(v.c).length; return `<div class="exc"><h3>${esc(d[0])}</h3><p>${esc(d[1])}</p><div class="bar"><i style="width:${v.best || 0}%"></i></div><div class="mt"><span>${v.best != null ? "Cao nhất " + scoreText(v.best) : n ? "Đang làm dở" : "Chưa làm"}</span><span>${d[2]} phút</span></div><div class="acts"><a class="btn primary" href="#${id}">${n ? "Làm tiếp" : "Làm trên web"}</a><a class="lk" href="files/${FILE[i]}" download data-xlsx="${FILE[i]}">Tải file Excel</a><span class="msg"></span></div></div>`; };
function lists() {
  const nx = L.find(l => { const b = Store.read(l.id).best; return b == null || b < 80; }) || L[0], done = L.filter(l => (Store.read(l.id).best || 0) >= 80).length;
  $("xlStart").href = "#" + nx.id; $("xlStart").textContent = done ? `Học tiếp bài ${L.indexOf(nx) + 1}` : "Bắt đầu từ bài 1"; $("xlDone").textContent = done ? `${done}/${L.length} bài đạt từ 80 điểm` : `${L.length} bài · khoảng ${L.reduce((s, l) => s + l.min, 0)} phút`;
  $("xlPath").innerHTML = STAGES.map((s, k) => `<section class="part-sec"><div class="part-h" style="cursor:default;border-bottom-width:2px;border-bottom-color:var(--fg)"><span class="part-no">Chặng ${k + 1}</span><h3>${esc(s[0])}</h3><p>${esc(s[1])}</p></div><ol class="lrows">${L.map((l, i) => l.st === k ? lessonRow(l, i) : "").join("")}</ol></section>`).join("");
  const h = DE.map(exCard).join(""); $("xlEx").innerHTML = h; $("fileList").innerHTML = h;
}
function fnList() {
  const n = s => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d"), q = n($("fnq").value.trim()), by = {};
  Object.entries(DOC).forEach(([k, d]) => { if (!q || n(k + " " + d.join(" ")).includes(q)) (by[d[2]] = by[d[2]] || []).push([k, d]); });
  $("fnBox").innerHTML = Object.entries(by).map(([g, a]) => `<h2>${esc(g)}</h2>${a.map(([k, d]) => { const l = L.find(x => x.fn.some(f => f.split(" ")[0] === k)); return `<div class="fnrow"><code>${k}(${esc(d[0])})</code><span>${esc(d[1])}${l ? ` · <a href="#${l.id}">Luyện bài ${L.indexOf(l) + 1}</a>` : ""}</span></div>`; }).join("")}`).join("") || `<div class="empty">Không có hàm nào khớp. Thử từ khác, ví dụ "đếm", "ngày".</div>`;
}
function demo() {
  const M = '#,##0;-#,##0;"-"', ex = { id: "demo", title: "Phiếu lương mẫu", ncol: 2, nrow: 8, widths: [21, 14], rows: {}, hidden: [], merges: [], cf: [], styles: [["h", "", 1, "c", 0], ["", "", 0, "", 0], ["", M, 0, "", 0], ["y", M, 1, "", 0], ["", "", 1, "", 0]],
    cells: { A1: ["Phiếu lương tháng 12/2026", 0], B1: ["Số tiền", 0], A2: ["Lương Gross", 1], B2: [30000000, 2], A3: ["BHXH 8%", 1], B3: [2400000, 2], A4: ["BHYT 1,5%", 1], B4: [450000, 2], A5: ["BHTN 1%", 1], B5: [300000, 2], A6: ["Thuế TNCN", 1], B6: [635000, 2], A7: ["Lương thực nhận", 4], B7: [null, 3] }, key: { B7: "=B2-SUM(B3:B6)" }, tasks: [{ r: "B7", ask: "Lương thực nhận" }] };
  const sh = new Sheet($("demoGrid"), ex, { mini: true }), msg = $("demoMsg");
  $("demoGo").onclick = () => { sh.stop(); const r = G.grade(ex, sh.cells), c = r.cells.B7; if (c.st === "empty") { msg.textContent = "Bấm vào ô vàng và gõ thử =B2-SUM(B3:B6)."; return; } sh.setMarks(r.cells); msg.textContent = `${pt(r.score)}/100. ${c.msg}`; };
}

/* ---------- Trang làm bài ---------- */
let cur = null, exCache = {};
async function load(id) { if (byId[id]) return build(byId[id]); if (!exCache[id]) { const r = await fetch(`excel/${id}.json`); if (!r.ok) throw new Error(r.status); exCache[id] = await r.json(); } return exCache[id]; }
const mathy = s => esc(s).replace(/^([^:=]{2,60}?) = (.+?)(?=(?:, (?:làm|dùng|giữ|định)|\. |$))/, (m, a, b) => /[×÷−+(]/.test(b) ? `<span class="mf">${a} = ${b}</span>` : m); // phép tính hiện bằng font toán
async function show(id) {
  leave(); const box = $("wsBox"); box.innerHTML = `<div class="loading">Đang mở bảng tính…</div>`; let ex;
  try { ex = await load(id); } catch (e) { box.innerHTML = `<div class="note warn"><b>Không tải được đề.</b> Kiểm tra kết nối mạng rồi tải lại trang.</div>`; return; }
  if (location.hash.slice(1) !== id) return; leave();
  const l = byId[id], sv = Store.read(id), i = l ? L.indexOf(l) : id.slice(3) - 1, title = l ? l.t : DE[i][0];
  box.innerHTML = `<nav class="crumbs" aria-label="Vị trí"><a href="#">Học Excel</a><span aria-hidden="true">/</span><span>${l ? `Chặng ${l.st + 1} · ${esc(STAGES[l.st][0])} · Bài ${i + 1}` : `Đề thực hành ${i + 1}`}</span></nav>
    <div class="ws-head"><h1>${esc(title)}</h1><div class="ws-acts"><button type="button" class="btn" id="wsHide" aria-pressed="false">Ẩn đề</button><button type="button" class="btn" id="wsReset">Làm lại từ đầu</button><button type="button" class="btn primary" id="wsGrade">Chấm bài</button></div></div>
    <div class="ws"><div class="ws-panel" tabindex="0" aria-label="Đề bài và kết quả chấm"><div id="wsRes" aria-live="polite"></div><div id="wsBrief"></div></div><div class="ws-grid" id="wsGrid"></div></div><div id="wsNext"></div>`;
  cur = { id, ex, l, i, part: 0, res: null, open: new Set(), hint: new Set(), touched: false };
  cur.sh = new Sheet($("wsGrid"), ex, { cells: sv.c, showG: sv.g, onChange: c => { cur.touched = true; Store.save(id, { c: { ...c } }); } });
  brief(); foot();
  $("wsGrade").onclick = grade;
  $("wsHide").onclick = e => { const f = box.querySelector(".ws").classList.toggle("full"); e.target.textContent = f ? "Hiện đề" : "Ẩn đề"; e.target.setAttribute("aria-pressed", f); };
  $("wsReset").onclick = e => { const b = e.target; if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = "Bấm lần nữa để xóa bài làm"; setTimeout(() => { if (b.isConnected) { delete b.dataset.sure; b.textContent = "Làm lại từ đầu"; } }, 4000); return; } Store.save(id, { c: {}, seen: 0, g: false }); show(id); };
  box.querySelector(".ws-panel").onclick = panelClick;
}
function leave() { if (cur) { cur.sh.stop(); cur.sh.destroy(); cur = null; } }
function foot() {
  const { l, i } = cur, nx = l ? L[i + 1] ? ["#" + L[i + 1].id, "Bài tiếp: " + L[i + 1].t] : ["#de-1", "Sang đề 1: Chấm công"] : i < 6 ? ["#de-" + (i + 2), "Đề tiếp: " + DE[i + 1][0]] : ["#", "Về trang chủ"], bh = l ? l.bh : DE[i][3];
  const pv = l ? i && ["#" + L[i - 1].id, "Bài trước"] : i && ["#de-" + i, "Đề trước"];
  $("wsNext").innerHTML = `<nav class="pager" aria-label="Chuyển bài" style="margin-top:1.4rem">${pv ? `<a href="${pv[0]}">${pv[1]}</a>` : ""}<a href="#${bh}">Lý thuyết C&amp;B liên quan</a>${l ? "" : `<a href="files/${FILE[i]}" download data-xlsx="${FILE[i]}">Tải file Excel</a><span class="msg" style="align-self:center;font-size:.85rem"></span>`}<a class="nx" href="${nx[0]}">${esc(nx[1])}</a></nav>`;
}
function taskList(part) { // danh sách nhóm ô kèm trạng thái chấm
  const { ex, res, l } = cur;
  return `<ol class="tasks">${G.groupsOf(ex).map((g, i) => {
    if (g.part !== part) return ""; const r = res && res.groups.find(x => x.i === i), st = r ? r.st : "", t = l && l.tasks[g.task], key = ex.key[g.cells[0]];
    return `<li><span class="tk ${st === "empty" ? "" : st}" aria-hidden="true">${{ ok: "✓", half: "!", bad: "×" }[st] || ""}</span><b class="tt">${esc(g.label)}</b><button type="button" class="go" data-go="${r && r.at ? r.at : g.cells[0]}">${esc(g.range)}</button>${t && t.d ? `<p class="d">${esc(t.d)}</p>` : ""}
      ${r && st !== "empty" ? `<p class="r ${st}">${st === "ok" ? "" : `<b>${r.at}</b> · `}${esc(r.msg)}${r.n > 1 && st !== "ok" ? ` <span style="opacity:.85">(kết quả đúng ${r.val}/${r.n} ô, công thức đúng ${r.form}/${r.n} ô)</span>` : ""}</p>` : r ? `<p class="d">Chưa điền.</p>` : ""}
      ${(t && t.hint) || (r && st !== "ok") ? `<div class="m">${t && t.hint ? `<button type="button" class="lk" data-hint="${i}">Gợi ý</button>` : ""}${r && st !== "ok" ? `<button type="button" class="lk" data-ans="${i}">Xem đáp án</button>` : ""}</div>` : ""}
      ${cur.hint.has(i) ? `<p class="d">${esc(X.local(t.hint))}</p>` : ""}${cur.open.has(i) ? `<div class="ans">${g.cells[0]}: ${esc(X.local(key))}</div>` : ""}</li>`; }).join("")}</ol>`;
}
function brief() {
  const { ex, l, part } = cur; let h = "";
  if (l) { // chấm rồi thì đưa phần nhận xét lên trước lý thuyết
    const th = `<p>${esc(l.lead)}</p>${l.body}${l.math || ""}`, tk = `<h2>Làm trên bảng tính</h2><p>Điền các ô vàng. Bấm vào địa chỉ ô để nhảy tới đó.</p>${taskList(0)}`;
    h = cur.res ? `${tk}<h2>Lý thuyết</h2>${th}` : th + tk;
  }
  else {
    const p = ex.parts[part];
    h = `<div class="ptabs" role="group" aria-label="Chọn bài">${ex.parts.map((q, i) => `<button type="button" class="chip" data-part="${i}" aria-pressed="${i === part}">Bài ${i + 1} · ${q.points}đ</button>`).join("")}</div>
      <h2 style="margin-top:0">${esc(p.title[0] + p.title.slice(1).toLowerCase().replace(/tncn/g, "TNCN").replace(/kpi/g, "KPI").replace(/mai$/, "Mai"))}</h2><p>${esc(p.ctx)}</p>
      <h2>Yêu cầu</h2><ol class="reqs">${p.reqs.map((q, i) => `<li><span>${i + 1}.</span><span>${mathy(q)}</span></li>`).join("")}</ol>
      <h2>Các ô cần điền</h2><p>Mỗi nhóm viết công thức ở ô đầu rồi chép xuống. Phần tô đỏ theo yêu cầu đã được cài sẵn.</p>${taskList(part)}
      ${Object.values(ex.cells).some(c => ex.styles[c[1]][0] === "g") ? `<p><button type="button" class="lk" data-ex>${cur.sh.showG ? "Ẩn công thức của dòng ví dụ" : "Bí quá? Hiện công thức của dòng ví dụ màu xanh"}</button></p>` : ""}
      ${ex.ctx ? `<h2>Bối cảnh chung</h2><p>${esc(ex.ctx)}</p>` : ""}`;
  }
  $("wsBrief").innerHTML = h; fit();
}
function fit() { // công thức toán dài thì thu chữ vừa khung
  document.querySelectorAll("#wsBrief .formula").forEach(f => { f.style.fontSize = ""; const w = f.scrollWidth, k = f.clientWidth - 24; if (w > f.clientWidth) f.style.fontSize = Math.max(.72, 1.04 * k / (w - 12) * .97) + "rem"; });
}
function grade() {
  const { sh, ex, id, l } = cur; sh.stop(); const r = cur.res = G.grade(ex, sh.cells), old = Store.read(id).best; sh.setMarks(r.cells);
  const all = Object.values(r.cells), V = r.groups.reduce((s, g) => s + g.max * g.val / g.n, 0), F = r.groups.reduce((s, g) => { const c = G.groupsOf(ex)[g.i].cells; return s + g.max * c.reduce((q, a) => q + r.cells[a].form, 0) / c.length; }, 0), fill = all.filter(c => c.st !== "empty").length;
  if (fill) Store.save(id, { best: Math.max(old == null ? 0 : old, r.score) });
  const bad = r.groups.filter(g => g.st === "bad" || g.st === "half").length, seen = Store.read(id).seen || 0;
  $("wsRes").innerHTML = `<div class="res"><div class="res-top"><b>${pt(r.score)}</b><span>/100 điểm${old != null ? ` · cao nhất ${pt(Math.max(old, r.score))}` : ""}</span></div>
    <div class="res-b"><span>Kết quả</span><i style="--w:${V}%"></i><span>${pt(V / 2)}/50</span><span>Công thức</span><i style="--w:${F}%"></i><span>${pt(F / 2)}/50</span>${l ? "" : ex.parts.map((p, i) => { const s = r.groups.filter(g => g.part === i).reduce((q, g) => q + g.score, 0); return `<span>Bài ${i + 1}</span><i style="--w:${s / p.points * 100}%"></i><span>${pt(s)}/${p.points}</span>`; }).join("")}</div>
    <p>${!fill ? "Bạn chưa điền ô nào. Bắt đầu từ ô vàng đầu tiên." : r.score >= 99.99 ? "Đúng toàn bộ kết quả và công thức." : bad ? `Có ${bad} nhóm ô cần sửa${fill < all.length ? ` và ${all.length - fill} ô chưa điền` : ""}. Sửa xong bấm Chấm bài lại.` : `Những ô đã làm đều đúng, còn ${all.length - fill} ô chưa điền.`}${seen ? ` Đã xem đáp án ${seen} nhóm.` : ""}</p></div>`;
  brief(); $("wsRes").scrollIntoView({ block: "nearest" }); const p = document.querySelector(".ws-panel"); if (p) p.scrollTop = 0; if (innerWidth <= 1000) $("wsRes").scrollIntoView({ block: "center" });
}
function panelClick(e) {
  const b = e.target.closest("button"); if (!b || !cur) return; const d = b.dataset;
  if (d.go) { cur.sh.touch = matchMedia("(pointer:coarse)").matches; cur.sh.jump(d.go); if (innerWidth <= 1000) $("wsGrid").scrollIntoView({ block: "start", behavior: "smooth" }); }
  else if (d.part) { cur.part = +d.part; brief(); const p = cur.ex.parts[cur.part], a = Object.keys(cur.ex.key).find(k => X.parseAddr(k).r >= p.start), q = X.parseAddr(a); cur.sh.stop(); cur.sh.select(q.r, q.c); const y = cur.sh.tr.get(p.start); if (y) cur.sh.scroll.scrollTop = y.offsetTop - 26; cur.sh.scroll.scrollLeft = 0; }
  else if (d.hint) { const i = +d.hint; cur.hint.has(i) ? cur.hint.delete(i) : cur.hint.add(i); brief(); }
  else if (d.ans) { const i = +d.ans; if (cur.open.has(i)) cur.open.delete(i); else { cur.open.add(i); Store.save(cur.id, { seen: (Store.read(cur.id).seen || 0) + 1 }); } brief(); }
  else if ("ex" in d) { cur.sh.stop(); cur.sh.showG = !cur.sh.showG; Store.save(cur.id, { g: cur.sh.showG }); cur.sh.paint(); brief(); }
}
addEventListener("pagehide", () => { if (cur) cur.sh.stop(); });
$("fnq").addEventListener("input", fnList); lists(); fnList(); demo(); Store.sync();
self.EXCEL = { isWs, show, leave, lists, search: q => L.filter(l => q(l.t + " " + l.lead + " " + l.fn.join(" "))).map(l => lessonRow(l, L.indexOf(l))).join(""), fileNo: f => FILE.indexOf(f) + 1 };
})();
