/* Bảng tính làm được thật: chọn ô, gõ công thức, bấm ô để lấy tham chiếu, kéo để chép, F4, hoàn tác, dán từ Excel. */
(function (root) {
"use strict";
const X = root.XL, G = root.CHAM;
const DOC = { // tên hàm: [đối số, giải thích, nhóm]
  SUM: ["số hoặc vùng; …", "Cộng các số", "Tính toán"], AVERAGE: ["số hoặc vùng; …", "Trung bình cộng, bỏ qua ô trống", "Tính toán"], MAX: ["số hoặc vùng; …", "Số lớn nhất", "Tính toán"], MIN: ["số hoặc vùng; …", "Số nhỏ nhất", "Tính toán"], MEDIAN: ["số hoặc vùng; …", "Trung vị", "Tính toán"], SUMPRODUCT: ["vùng 1; vùng 2; …", "Nhân từng cặp ô rồi cộng", "Tính toán"],
  ROUND: ["số; số chữ số", "Làm tròn. 0 là đến đồng, −3 là đến nghìn", "Tính toán"], ROUNDUP: ["số; số chữ số", "Luôn làm tròn lên", "Tính toán"], ROUNDDOWN: ["số; số chữ số", "Luôn làm tròn xuống", "Tính toán"], MROUND: ["số; bội số", "Làm tròn đến bội số gần nhất", "Tính toán"], CEILING: ["số; bội số", "Làm tròn lên bội số", "Tính toán"], FLOOR: ["số; bội số", "Làm tròn xuống bội số", "Tính toán"], INT: ["số", "Lấy phần nguyên", "Tính toán"], MOD: ["số; số chia", "Lấy phần dư", "Tính toán"], ABS: ["số", "Giá trị tuyệt đối", "Tính toán"], POWER: ["số; số mũ", "Lũy thừa", "Tính toán"], SQRT: ["số", "Căn bậc hai", "Tính toán"], LARGE: ["vùng; thứ mấy", "Số lớn thứ k", "Tính toán"], SMALL: ["vùng; thứ mấy", "Số nhỏ thứ k", "Tính toán"], RANK: ["số; vùng; [0 hoặc 1]", "Thứ hạng của một số trong vùng", "Tính toán"],
  IF: ["điều kiện; khi đúng; khi sai", "Chọn một trong hai kết quả", "Điều kiện"], IFS: ["điều kiện 1; kết quả 1; …", "Nhiều mức mà không cần IF lồng nhau", "Điều kiện"], AND: ["điều kiện 1; điều kiện 2; …", "Đúng khi mọi điều kiện đúng", "Điều kiện"], OR: ["điều kiện 1; điều kiện 2; …", "Đúng khi có ít nhất một điều kiện đúng", "Điều kiện"], NOT: ["điều kiện", "Đảo đúng thành sai", "Điều kiện"], IFERROR: ["công thức; giá trị khi lỗi", "Thay lỗi bằng giá trị khác", "Điều kiện"], IFNA: ["công thức; giá trị khi #N/A", "Chỉ thay lỗi không tìm thấy", "Điều kiện"], SWITCH: ["giá trị; trường hợp 1; kết quả 1; …", "Chọn kết quả theo giá trị khớp", "Điều kiện"],
  COUNT: ["vùng; …", "Đếm ô chứa số", "Đếm và cộng có điều kiện"], COUNTA: ["vùng; …", "Đếm ô có nội dung", "Đếm và cộng có điều kiện"], COUNTBLANK: ["vùng", "Đếm ô trống", "Đếm và cộng có điều kiện"], COUNTIF: ["vùng; điều kiện", "Đếm ô thỏa một điều kiện", "Đếm và cộng có điều kiện"], COUNTIFS: ["vùng 1; điều kiện 1; …", "Đếm theo nhiều điều kiện", "Đếm và cộng có điều kiện"], SUMIF: ["vùng điều kiện; điều kiện; vùng cộng", "Cộng theo một điều kiện", "Đếm và cộng có điều kiện"], SUMIFS: ["vùng cộng; vùng 1; điều kiện 1; …", "Cộng theo nhiều điều kiện", "Đếm và cộng có điều kiện"], AVERAGEIFS: ["vùng tính; vùng 1; điều kiện 1; …", "Trung bình theo điều kiện", "Đếm và cộng có điều kiện"], MAXIFS: ["vùng tính; vùng 1; điều kiện 1; …", "Lớn nhất theo điều kiện", "Đếm và cộng có điều kiện"], MINIFS: ["vùng tính; vùng 1; điều kiện 1; …", "Nhỏ nhất theo điều kiện", "Đếm và cộng có điều kiện"],
  VLOOKUP: ["cần tìm; bảng; số thứ tự cột; FALSE", "Dò theo cột đầu của bảng. TRUE là tìm gần đúng", "Tra cứu"], HLOOKUP: ["cần tìm; bảng; số thứ tự hàng; FALSE", "Dò theo hàng đầu của bảng", "Tra cứu"], XLOOKUP: ["cần tìm; vùng tìm; vùng trả về; [khi không thấy]", "Tra cứu kiểu mới, có từ Excel 2021", "Tra cứu"], INDEX: ["bảng; hàng; [cột]", "Lấy ô theo vị trí", "Tra cứu"], MATCH: ["cần tìm; vùng; 0", "Tìm vị trí thứ mấy", "Tra cứu"], CHOOSE: ["thứ mấy; giá trị 1; giá trị 2; …", "Chọn theo số thứ tự", "Tra cứu"], ROWS: ["vùng", "Số hàng của vùng", "Tra cứu"], ROW: ["[ô]", "Số thứ tự hàng của ô", "Tra cứu"],
  LEFT: ["chữ; số ký tự", "Lấy ký tự bên trái", "Chữ"], RIGHT: ["chữ; số ký tự", "Lấy ký tự bên phải", "Chữ"], MID: ["chữ; từ vị trí; số ký tự", "Lấy ký tự ở giữa", "Chữ"], LEN: ["chữ", "Đếm số ký tự", "Chữ"], TRIM: ["chữ", "Bỏ dấu cách thừa", "Chữ"], UPPER: ["chữ", "Viết hoa tất cả", "Chữ"], LOWER: ["chữ", "Viết thường tất cả", "Chữ"], PROPER: ["chữ", "Viết hoa chữ đầu mỗi từ", "Chữ"], CONCAT: ["chữ 1; chữ 2; …", "Nối chữ, giống dấu &", "Chữ"], TEXTJOIN: ["dấu nối; TRUE; vùng", "Nối cả vùng với dấu ngăn cách", "Chữ"], SUBSTITUTE: ["chữ; cũ; mới", "Thay đoạn chữ", "Chữ"], FIND: ["cần tìm; chữ", "Vị trí, phân biệt hoa thường", "Chữ"], SEARCH: ["cần tìm; chữ", "Vị trí, không phân biệt hoa thường", "Chữ"], TEXT: ["số; \"định dạng\"", "Đổi số hoặc ngày thành chữ", "Chữ"], VALUE: ["chữ", "Đổi chữ thành số", "Chữ"],
  DATE: ["năm; tháng; ngày", "Tạo một ngày", "Ngày"], YEAR: ["ngày", "Lấy năm", "Ngày"], MONTH: ["ngày", "Lấy tháng", "Ngày"], DAY: ["ngày", "Lấy ngày trong tháng", "Ngày"], TODAY: ["", "Ngày hôm nay", "Ngày"], WEEKDAY: ["ngày; [kiểu]", "Thứ trong tuần, 1 là Chủ nhật", "Ngày"], DATEDIF: ["ngày đầu; ngày cuối; \"y\"", "Số năm \"y\", tháng \"m\", ngày \"d\" giữa hai ngày", "Ngày"], EDATE: ["ngày; số tháng", "Cộng thêm số tháng", "Ngày"], EOMONTH: ["ngày; số tháng", "Ngày cuối của tháng", "Ngày"], NETWORKDAYS: ["từ; đến; [ngày lễ]", "Số ngày làm việc, nghỉ thứ Bảy và Chủ nhật", "Ngày"], "NETWORKDAYS.INTL": ["từ; đến; kiểu nghỉ; [ngày lễ]", "Số ngày làm việc. Kiểu 11 chỉ nghỉ Chủ nhật", "Ngày"], WORKDAY: ["ngày; số ngày; [ngày lễ]", "Ngày sau n ngày làm việc", "Ngày"]
};
const esc = s => String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ico = d => `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const TOOLS = [["undo", "Hoàn tác (Ctrl+Z)", ico('<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>')], ["redo", "Làm lại (Ctrl+Y)", ico('<path d="m15 14 5-5-5-5"/><path d="M20 9H10a6 6 0 0 0 0 12h3"/>')], ["down", "Chép công thức xuống (Ctrl+D)", ico('<path d="M12 4v14M6 12l6 6 6-6"/>') + "<span>Chép xuống</span>"], ["right", "Chép công thức sang phải (Ctrl+R)", ico('<path d="M4 12h14M12 6l6 6-6 6"/>') + "<span>Chép ngang</span>"], ["abs", "Khóa ô bằng $ (F4)", "<b>$</b>"], ["sum", "Tính tổng tự động (Alt+=)", "<b>Σ</b>"], ["clear", "Xóa ô đang chọn (Delete)", ico('<path d="M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13"/>')]];
let uid = 0;

class Sheet {
  constructor(el, ex, o = {}) {
    Object.assign(this, { el, ex, o, cells: { ...(o.cells || {}) }, marks: {}, undo: [], redo: [], showG: !!o.showG, pt: null, mode: null, id: ++uid });
    this.hid = new Set(ex.hidden); this.cover = new Map();
    ex.merges.forEach(m => { const q = X.parseRange(m); q.c2 = Math.min(q.c2, ex.ncol); for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) this.cover.set(X.addr(r, c), q); });
    this.build(); this.calc();
    const first = o.at || Object.keys(ex.key)[0], p = X.parseAddr(first); this.select(p.r, p.c, null, null, true);
  }
  /* ----- dựng lưới ----- */
  build() {
    const ex = this.ex, id = this.id;
    this.el.innerHTML = `<div class="xs${this.o.mini ? " mini-xs" : ""}">
      ${this.o.mini ? "" : `<div class="xs-tools" role="toolbar" aria-label="Công cụ bảng tính">${TOOLS.map(([k, t, h]) => `<button type="button" data-do="${k}" title="${esc(t)}" aria-label="${esc(t)}">${h}</button>`).join("")}<span class="xs-extra"></span></div>`}
      <div class="xs-fx"><output class="xs-name" aria-label="Ô đang chọn"></output><span class="xs-f" aria-hidden="true">fx</span><input id="xsfx${id}" class="xs-in" type="text" aria-label="Thanh công thức" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false" enterkeyhint="done"><button type="button" class="xs-ok" data-do="ok" aria-label="Nhập">✓</button></div>
      <div class="xs-scroll"><div class="xs-wrap"></div></div>
      <div class="xs-stat"><span class="xs-note" aria-live="polite"></span><span class="xs-sum"></span></div></div>`;
    const q = s => this.el.querySelector(s); this.fx = q(".xs-in"); this.name = q(".xs-name"); this.wrap = q(".xs-wrap"); this.scroll = q(".xs-scroll"); this.note = q(".xs-note"); this.sum = q(".xs-sum");
    const W = ex.widths.map(w => Math.max(38, Math.round(w * 7.2 + 8))), tot = W.reduce((a, b) => a + b, 40);
    let h = `<table class="xs-t" role="grid" aria-label="Bảng tính ${esc(ex.title)}" style="width:${tot}px"><colgroup><col style="width:40px">${W.map(w => `<col style="width:${w}px">`).join("")}</colgroup><thead><tr><th class="co"></th>${W.map((_, i) => `<th data-c="${i + 1}">${X.colName(i + 1)}</th>`).join("")}</tr></thead><tbody>`;
    for (let r = 1; r <= ex.nrow; r++) {
      if (this.hid.has(r)) continue;
      h += `<tr data-r="${r}"${ex.rows[r] ? ` style="height:${ex.rows[r]}px"` : ""}><th>${r}</th>`;
      for (let c = 1; c <= ex.ncol; c++) {
        const a = X.addr(r, c), m = this.cover.get(a); if (m && (m.r1 !== r || m.c1 !== c)) continue;
        const cell = ex.cells[a], [k, f, b, al, wr] = cell ? ex.styles[cell[1]] : ["", "", 0, "", 0], v = cell && cell[0], txt = typeof v === "string" && v[0] !== "=";
        const nx = X.addr(r, m ? m.c2 + 1 : c + 1), free = c < ex.ncol && !ex.cells[nx], long = txt && v.length * 7 > W[c - 1] - 6;
        h += `<td data-a="${a}" class="${k ? "k-" + k : ""}${b ? " b" : ""}${al ? " a-" + al : ""}${wr && !m || (long && !free) ? " wr" : long ? " sp" : ""}"${m ? ` colspan="${m.c2 - m.c1 + 1}"${m.r2 > m.r1 ? ` rowspan="${m.r2 - m.r1 + 1}"` : ""}` : ""}></td>`;
      }
      h += "</tr>";
    }
    this.wrap.innerHTML = h + `</tbody></table><div class="xs-refs"></div><div class="xs-sel"><i class="xs-h" title="Kéo để chép"></i></div><input id="xsed${id}" class="xs-ed idle" type="text" aria-label="Nhập vào ô" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false"><div class="xs-tip" hidden></div>`;
    this.td = new Map(); this.wrap.querySelectorAll("td").forEach(t => this.td.set(t.dataset.a, t));
    this.tr = new Map(); this.wrap.querySelectorAll("tbody tr").forEach(t => this.tr.set(+t.dataset.r, t));
    this.th = [...this.wrap.querySelectorAll("thead th")]; this.selBox = q(".xs-sel"); this.refBox = q(".xs-refs"); this.ed = q(".xs-ed"); this.tip = q(".xs-tip"); this.handle = q(".xs-h");
    this.ed.style.width = "2px"; this.bind();
  }
  /* ----- dữ liệu ----- */
  given(a) { return G.given(this.ex, a); }
  locked(a) { return this.given(a) != null; }
  raw(a) { const g = this.given(a); return g != null ? g : this.cells[a]; }
  look(a) { // nội dung hiện trên thanh công thức
    if (G.kindOf(this.ex, a) === "g" && !this.showG) return "";
    const v = this.raw(a); if (v == null) return ""; if (typeof v === "string") return v[0] === "=" && this.locked(a) ? X.local(v) : v; if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    const f = this.fmt(a); return /[dy]/.test(f) ? X.show(v, f) : String(v).replace(".", ",");
  }
  fmt(a) { const f = G.fmtOf(this.ex, a); if (f || G.kindOf(this.ex, a)) return f; const v = this.cells[a]; return G.isF(v) && /^=(DATE|EDATE|EOMONTH|TODAY|WORKDAY)[.(]/i.test(v) ? "dd/mm/yyyy" : ""; }
  calc() {
    const C = this.c = new X.Calc(a => this.raw(a), this.ex.nrow);
    for (const [a, t] of this.td) { const v = C.get(a), s = X.show(v, this.fmt(a)); if (t.textContent !== s) t.textContent = s; t.classList.toggle("n", typeof v === "number"); t.classList.toggle("er", X.isErr(v)); }
    this.ex.cf.forEach(([rg, f]) => { const p = X.parseAddr(rg.split(":")[0]); G.cellsOf(rg).forEach(a => { const q = X.parseAddr(a), t = this.td.get(a), v = C.get(a); if (t) t.classList.toggle("red", v != null && v !== "" && C.formula("=" + X.shift(f, q.r - p.r, q.c - p.c), a) === true); }); });
  }
  put(ch, skip) { // ch: {ô: nội dung hoặc undefined}
    const old = {}; let n = 0; for (const a in ch) { if (this.locked(a)) continue; if (this.cells[a] === ch[a]) continue; old[a] = this.cells[a]; n++; if (ch[a] === undefined || ch[a] === "") delete this.cells[a]; else this.cells[a] = ch[a]; this.mark(a, null); }
    if (!n) return; if (!skip) { this.undo.push(old); this.redo = []; if (this.undo.length > 200) this.undo.shift(); }
    this.calc(); this.paint(); if (this.o.onChange) this.o.onChange(this.cells); return old;
  }
  back(from, to) { this.stop(); const s = this[from].pop(); if (!s) return; const o = this.put(s, true); if (o) this[to].push(o); const p = X.parseAddr(Object.keys(s)[0]); this.select(p.r, p.c); }
  mark(a, m) { const t = this.td.get(a); if (m) this.marks[a] = m; else delete this.marks[a]; if (t) { if (m) t.dataset.st = m.st; else delete t.dataset.st; } }
  setMarks(all) { for (const a in this.marks) this.mark(a, null); for (const a in all) if (all[a].st !== "empty") this.mark(a, all[a]); this.paint(); }
  /* ----- chọn ô ----- */
  home(r, c) { const m = this.cover.get(X.addr(r, c)); return m ? [m.r1, m.c1] : [r, c]; }
  select(r, c, r2, c2, quiet) { [r, c] = this.home(r, c); this.s = { r, c, r2: r2 || r, c2: c2 || c }; if (!quiet) this.reveal(this.s.r2, this.s.c2); this.ed.value = ""; this.paint(); }
  box() { const s = this.s; return { r1: Math.min(s.r, s.r2), r2: Math.max(s.r, s.r2), c1: Math.min(s.c, s.c2), c2: Math.max(s.c, s.c2) }; }
  at() { return X.addr(this.s.r, this.s.c); }
  list(b = this.box()) { const o = []; for (let r = b.r1; r <= b.r2; r++) if (!this.hid.has(r)) for (let c = b.c1; c <= b.c2; c++) o.push(X.addr(r, c)); return o; }
  step(r, c, dr, dc) { const m = this.cover.get(X.addr(r, c)); if (m && dc > 0) c = m.c2; let nr = r + dr, nc = c + dc; while (dr && this.hid.has(nr)) nr += dr; if (nr < 1 || nr > this.ex.nrow || this.hid.has(nr)) nr = r; nc = Math.max(1, Math.min(this.ex.ncol, nc)); return [nr, nc]; }
  go(dr, dc, ext) { const s = this.s, [r, c] = ext ? this.step(s.r2, s.c2, dr, dc) : this.step(s.r, s.c, dr, dc); ext ? this.select(s.r, s.c, r, c) : this.select(r, c); }
  rect(q) {
    let r1 = q.r1, r2 = Math.min(q.r2, this.ex.nrow); while (this.hid.has(r1) && r1 < r2) r1++; while (this.hid.has(r2) && r2 > r1) r2--; const a = this.tr.get(r1), b = this.tr.get(r2); if (!a || !b || q.c1 > this.ex.ncol) return null;
    const x = this.th[q.c1], y = this.th[Math.min(q.c2, this.ex.ncol)]; return { left: x.offsetLeft, top: a.offsetTop, width: y.offsetLeft + y.offsetWidth - x.offsetLeft, height: b.offsetTop + b.offsetHeight - a.offsetTop };
  }
  place(el, q) { const b = this.rect(q); if (!b) { el.style.display = "none"; return; } el.style.display = ""; for (const k in b) el.style[k] = b[k] + "px"; }
  span(b) { const m = this.cover.get(X.addr(b.r1, b.c1)); return m && b.r1 === b.r2 && b.c1 === b.c2 ? m : b; }
  reveal(r, c) {
    const b = this.rect(this.span({ r1: r, r2: r, c1: c, c2: c })), S = this.scroll; if (!b) return; const w = Math.min(b.width, S.clientWidth - 60);
    if (b.left - 42 < S.scrollLeft) S.scrollLeft = b.left - 42; else if (b.left + w > S.scrollLeft + S.clientWidth) S.scrollLeft = b.left + w - S.clientWidth + 4;
    if (b.top - 30 < S.scrollTop) S.scrollTop = b.top - 30; else if (b.top + b.height > S.scrollTop + S.clientHeight) S.scrollTop = b.top + b.height - S.clientHeight + 6;
  }
  jump(a) { this.stop(); const p = X.parseAddr(a); this.select(p.r, p.c); const b = this.rect({ r1: p.r, r2: p.r, c1: p.c, c2: p.c }); if (b) this.scroll.scrollTop = Math.max(0, b.top - this.scroll.clientHeight / 3); if (!this.touch) this.ed.focus({ preventScroll: true }); }
  paint() {
    const b = this.box(), a = this.at(), one = b.r1 === b.r2 && b.c1 === b.c2; this.place(this.selBox, this.span(b));
    this.th.forEach((t, i) => t.classList.toggle("on", i >= b.c1 && i <= b.c2)); for (const [r, t] of this.tr) t.firstChild.classList.toggle("on", r >= b.r1 && r <= b.r2);
    if (!this.mode) {
      this.name.textContent = one ? a : X.addr(b.r1, b.c1) + ":" + X.addr(b.r2, b.c2); this.fx.value = this.look(a); this.refBox.innerHTML = ""; this.tip.hidden = true;
      const lock = this.locked(a), k = G.kindOf(this.ex, a); this.fx.readOnly = lock; this.handle.hidden = lock && k !== "g";
      this.fx.placeholder = k === "g" && !this.showG ? "Ô ví dụ, công thức đang ẩn" : lock ? "" : k === "y" ? "Gõ = để viết công thức" : "";
      const p = this.rect(this.span({ r1: this.s.r, r2: this.s.r, c1: this.s.c, c2: this.s.c })); if (p) { this.ed.style.left = p.left + "px"; this.ed.style.top = p.top + "px"; this.ed.style.height = p.height + "px"; }
    }
    const m = this.marks[a]; this.note.textContent = m ? m.msg : ""; this.note.dataset.st = m ? m.st : "";
    if (one) this.sum.textContent = ""; else { const v = this.list(b).map(x => this.c.get(x)).filter(x => typeof x === "number"); this.sum.textContent = v.length ? `Tổng ${X.show(v.reduce((x, y) => x + y, 0), "#,##0.##")} · TB ${X.show(v.reduce((x, y) => x + y, 0) / v.length, "#,##0.##")} · ${v.length} số` : ""; }
  }
  say(t) { this.note.textContent = t; this.note.dataset.st = "info"; }
  /* ----- sửa ô ----- */
  start(text, mode, src) {
    const a = this.at(); if (this.locked(a)) { this.ed.value = ""; this.say(G.kindOf(this.ex, a) === "g" ? "Ô xanh là ví dụ làm sẵn. Hãy làm ở các ô vàng bên dưới." : "Ô này là dữ liệu của đề, không sửa được."); return false; }
    this.mode = mode; this.src = src; this.pt = null; this.sel0 = { ...this.s }; this.s.r2 = this.s.r; this.s.c2 = this.s.c;
    if (src === "cell") { this.ed.classList.remove("idle"); this.ed.value = text; this.fx.value = text; this.ed.focus({ preventScroll: true }); if (mode === "edit") this.ed.setSelectionRange(text.length, text.length); this.grow(); } else this.fx.value = text;
    this.paint(); this.name.textContent = a; this.typed(); return true;
  }
  inp() { return this.src === "bar" ? this.fx : this.ed; }
  grow() { if (this.src !== "cell") return; const p = this.rect(this.span({ r1: this.s.r, r2: this.s.r, c1: this.s.c, c2: this.s.c })); this.ed.style.width = Math.max(p.width, Math.min(this.ed.value.length * 8.2 + 20, Math.max(p.width, this.scroll.clientWidth - 60))) + "px"; }
  setText(t, caret) { const i = this.inp(); i.value = t; i.setSelectionRange(caret, caret); (i === this.ed ? this.fx : this.ed).value = t; this.grow(); this.refs(); }
  typed() { const i = this.inp(); (i === this.ed ? this.fx : this.ed).value = i.value; if (i === this.fx) this.ed.value = ""; this.grow(); this.refs(); this.suggest(); }
  refs() { const t = this.inp().value; this.refBox.innerHTML = ""; if (t[0] !== "=") return; X.refsIn(t).forEach((q, i) => { const d = document.createElement("div"); d.className = "rf r" + (i % 5); this.place(d, q); this.refBox.append(d); }); }
  end() { this.mode = null; this.pt = null; this.tip.hidden = true; this.ed.value = ""; this.ed.classList.add("idle"); this.ed.style.width = "2px"; this.refBox.innerHTML = ""; }
  commit() {
    if (!this.mode) return; let t = this.inp().value; const a = this.at(); this.end(); let v;
    if (t.trim() === "") v = undefined; else if (t[0] === "'") v = t.slice(1);
    else if (t.trim()[0] === "=" && t.trim().length > 1) { v = t.trim().replace(/("(?:[^"]|"")*"?)|([^"]+)/g, (_, q, x) => q || x.toUpperCase()); const bare = v.replace(/"(?:[^"]|"")*"/g, ""), d = (bare.match(/\(/g) || []).length - (bare.match(/\)/g) || []).length; if (d > 0) v += ")".repeat(d); }
    else { const n = X.parseText(t); v = n !== undefined ? n : /^true$/i.test(t.trim()) ? true : /^false$/i.test(t.trim()) ? false : t; }
    this.put({ [a]: v }); this.paint();
  }
  cancel() { this.end(); this.paint(); }
  stop() { if (this.mode) this.commit(); }
  /* ----- bấm ô để lấy tham chiếu ----- */
  canPoint() { if (!this.mode) return false; const i = this.inp(), t = i.value, k = i.selectionStart; if (t[0] !== "=" || k < 1) return false; if (this.pt && this.pt.e === k) return true; return /[=(,;+\-*\/^&<>:]\s*$/.test(t.slice(0, k)); }
  point(r1, c1, r2 = r1, c2 = c1) {
    const i = this.inp(), t = i.value, fresh = !(this.pt && this.pt.e === i.selectionStart), s = fresh ? i.selectionStart : this.pt.s, e = fresh ? s : this.pt.e;
    const A = X.addr(Math.min(r1, r2), Math.min(c1, c2)), B = X.addr(Math.max(r1, r2), Math.max(c1, c2)), ref = A === B ? A : A + ":" + B; this.pt = { s, e: s + ref.length, r1, c1, r2, c2 }; this.setText(t.slice(0, s) + ref + t.slice(e), s + ref.length); this.tip.hidden = true; this.hintArgs();
  }
  dollar() { // F4: B2 → $B$2 → B$2 → $B2 → B2
    if (!this.mode) { const a = this.at(), v = this.cells[a]; if (!G.isF(v)) { this.say("Chọn ô có công thức, hoặc đặt con trỏ vào tham chiếu rồi bấm $."); return; } if (!this.start(v, "edit", this.touch ? "bar" : "cell")) return; }
    const i = this.inp(), t = i.value, k = i.selectionStart; let m, hit = null; const re = /\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?/g; while ((m = re.exec(t))) if (m.index <= k && m.index + m[0].length >= k) hit = m;
    if (!hit) { this.say("Đặt con trỏ vào một tham chiếu như B2 rồi bấm $."); return; }
    const c = /^(\$?)[A-Za-z]+(\$?)/.exec(hit[0]), nx = c[1] && c[2] ? ["", "$"] : c[2] ? ["$", ""] : c[1] ? ["", ""] : ["$", "$"], w = hit[0].replace(/\$?([A-Za-z]{1,3})\$?(\d+)/g, (_, C, R) => nx[0] + C.toUpperCase() + nx[1] + R);
    this.pt = null; this.setText(t.slice(0, hit.index) + w + t.slice(hit.index + hit[0].length), hit.index + w.length);
  }
  /* ----- gợi ý hàm ----- */
  suggest() {
    const i = this.inp(), t = i.value, k = i.selectionStart; this.opts = []; if (t[0] !== "=") { this.tip.hidden = true; return; }
    const m = /(?:^|[=(,;+\-*\/^&<>\s])([A-Za-z][A-Za-z.]*)$/.exec(t.slice(0, k));
    if (m && !/"[^"]*$/.test(t.slice(0, k).replace(/"[^"]*"/g, ""))) { const w = m[1].toUpperCase(); this.opts = Object.keys(DOC).filter(n => n.startsWith(w)).sort((a, b) => a.length - b.length).slice(0, 6); if (this.opts.length) { this.pick = 0; this.word = m[1].length; this.tip.innerHTML = this.opts.map((n, j) => `<button type="button" data-n="${n}" class="${j ? "" : "on"}"><b>${n}</b><span>${esc(DOC[n][1])}</span></button>`).join(""); this.showTip(); return; } }
    this.hintArgs();
  }
  hintArgs() {
    const i = this.inp(), s = i.value.slice(0, i.selectionStart).replace(/"[^"]*"?/g, x => "·".repeat(x.length)), st = [];
    const re = /([A-Za-z][A-Za-z.]*)?\(|\)|[;,]/g; let m; while ((m = re.exec(s))) { if (m[0].endsWith("(")) st.push([m[1] ? m[1].toUpperCase() : "", 0]); else if (m[0] === ")") st.pop(); else if (st.length) st[st.length - 1][1]++; }
    const f = st[st.length - 1], d = f && Object.prototype.hasOwnProperty.call(DOC, f[0]) && DOC[f[0]]; this.opts = []; if (!d || i.value[0] !== "=") { this.tip.hidden = true; return; }
    const ar = d[0].split("; "); this.tip.innerHTML = `<div class="sig"><b>${f[0]}</b>(${ar.map((x, j) => j === Math.min(f[1], ar.length - 1) ? `<mark>${esc(x)}</mark>` : esc(x)).join("; ")})</div>`; this.showTip();
  }
  showTip() { const T = this.tip, S = this.scroll; T.hidden = false; let x = S.scrollLeft + 46, y = S.scrollTop + 28; if (this.src === "cell") { const b = this.rect({ r1: this.s.r, r2: this.s.r, c1: this.s.c, c2: this.s.c }); x = b.left; y = b.top + b.height + 3; if (y + T.offsetHeight > S.scrollTop + S.clientHeight && b.top - T.offsetHeight - 3 > S.scrollTop + 24) y = b.top - T.offsetHeight - 3; } x = Math.max(S.scrollLeft + 4, Math.min(x, S.scrollLeft + S.clientWidth - T.offsetWidth - 14)); T.style.left = x + "px"; T.style.top = y + "px"; }
  accept(n) { const i = this.inp(), k = i.selectionStart, t = i.value, w = t.slice(0, k - this.word) + n + "("; this.setText(w + t.slice(k).replace(/^\(/, ""), w.length); this.suggest(); }
  /* ----- chép, dán, kéo ----- */
  val(a) { if (G.kindOf(this.ex, a) === "g" && !this.showG) { const v = this.c.get(a); return X.isErr(v) ? undefined : v; } return this.raw(a); }
  move(v, dr, dc) { return G.isF(v) ? X.shift(v, dr, dc) : v; }
  fill(src, dst) {
    const ch = {}, H = src.r2 - src.r1 + 1, W = src.c2 - src.c1 + 1; let g = false; for (const a of this.list(dst)) { const { r, c } = X.parseAddr(a); if (r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2) continue; const sr = src.r1 + (((r - src.r1) % H) + H) % H, sc = src.c1 + (((c - src.c1) % W) + W) % W, s = X.addr(sr, sc); if (G.kindOf(this.ex, s) === "g" && !this.showG) { g = true; continue; } ch[a] = this.move(this.val(s), r - sr, c - sc); }
    if (g) this.say("Công thức của dòng ví dụ đang ẩn nên chưa chép được. Hãy tự viết ở ô vàng đầu tiên."); this.put(ch); this.s = { r: dst.r1, c: dst.c1, r2: dst.r2, c2: dst.c2 }; this.paint(); if (g) this.say("Công thức của dòng ví dụ đang ẩn nên chưa chép được. Hãy tự viết ở ô vàng đầu tiên.");
  }
  copyDown() { this.stop(); const b = this.box(); if (b.r1 === b.r2) { const e = this.runEnd(b); if (e > b.r1) this.fill(b, { ...b, r2: e }); else this.say("Bên dưới không còn ô vàng cùng cột để chép."); } else this.fill({ ...b, r2: b.r1 }, b); }
  copyRight() { this.stop(); const b = this.box(); if (b.c1 === b.c2) { let c = b.c1; while (G.kindOf(this.ex, X.addr(b.r1, c + 1)) === "y") c++; if (c > b.c1) this.fill(b, { ...b, c2: c }); else this.say("Bên phải không còn ô vàng liền kề để chép."); } else this.fill({ ...b, c2: b.c1 }, b); }
  runEnd(b) { let e = b.r2; const g = a => this.groupOf(a), g0 = g(X.addr(b.r2, b.c1)); while (e + 1 <= this.ex.nrow && G.kindOf(this.ex, X.addr(e + 1, b.c1)) === "y" && (g0 === undefined || g(X.addr(e + 1, b.c1)) === g0)) e++; return e; }
  groupOf(a) { if (!this.gm) { this.gm = {}; G.groupsOf(this.ex).forEach((g, i) => g.cells.forEach(x => this.gm[x] = i)); } return this.gm[a]; }
  tsv() { const b = this.box(), o = []; for (let r = b.r1; r <= b.r2; r++) if (!this.hid.has(r)) { const q = []; for (let c = b.c1; c <= b.c2; c++) q.push(X.show(this.c.get(X.addr(r, c)), this.fmt(X.addr(r, c)))); o.push(q.join("\t")); } return o.join("\n"); }
  paste(txt) {
    const { r, c } = this.s, ch = {}; let R = r, C = c; txt = txt.replace(/\r/g, "").replace(/\n$/, "");
    if (this.clip && this.clip.txt === txt) { const b = this.clip.b, sel = this.box(), many = b.r1 === b.r2 && b.c1 === b.c2 && (sel.r1 !== sel.r2 || sel.c1 !== sel.c2); if (many) { this.list(sel).forEach(a => { const p = X.parseAddr(a); ch[a] = this.move(this.clip.v[0][2], p.r - b.r1, p.c - b.c1); }); R = sel.r2; C = sel.c2; } else this.clip.v.forEach(([dr, dc, v]) => { ch[X.addr(r + dr, c + dc)] = this.move(v, r - b.r1, c - b.c1); R = Math.max(R, r + dr); C = Math.max(C, c + dc); }); }
    else txt.split("\n").forEach((l, i) => l.split("\t").forEach((v, j) => { if (c + j > this.ex.ncol || r + i > this.ex.nrow) return; const n = X.parseText(v); ch[X.addr(r + i, c + j)] = v === "" ? undefined : v[0] === "=" ? v : n !== undefined ? n : v; R = Math.max(R, r + i); C = Math.max(C, c + j); }));
    const lock = Object.keys(ch).filter(a => this.locked(a)).length; this.put(ch); this.s = { r, c, r2: Math.min(R, this.ex.nrow), c2: Math.min(C, this.ex.ncol) }; this.paint(); if (lock) this.say(`Bỏ qua ${lock} ô dữ liệu của đề.`);
  }
  autosum() { this.stop(); const { r, c } = this.s; const n = (a) => typeof this.c.get(a) === "number"; let a = r - 1, b = c - 1; while (a > 0 && n(X.addr(a, c))) a--; while (b > 0 && n(X.addr(r, b))) b--; const ref = a < r - 1 ? `${X.addr(a + 1, c)}:${X.addr(r - 1, c)}` : b < c - 1 ? `${X.addr(r, b + 1)}:${X.addr(r, c - 1)}` : ""; if (this.start("=SUM(" + ref + ")", "edit", this.touch ? "bar" : "cell")) { const k = this.inp().value.length - (ref ? 0 : 1); if (this.src === "bar") this.fx.focus(); this.inp().setSelectionRange(k, k); this.typed(); } }
  act(k) {
    const f = { undo: () => this.mode ? this.cancel() : this.back("undo", "redo"), redo: () => this.back("redo", "undo"), down: () => this.copyDown(), right: () => this.copyRight(), abs: () => this.dollar(), sum: () => this.autosum(), clear: () => { if (this.mode) this.cancel(); const ch = {}; this.list().forEach(a => { ch[a] = undefined; }); this.put(ch); }, ok: () => { if (this.mode) { this.commit(); this.go(1, 0); this.fx.blur(); } } }[k]; if (f) f();
  }
  /* ----- sự kiện ----- */
  hit(e) { const t = document.elementFromPoint(e.clientX, e.clientY), d = t && t.closest && t.closest("td[data-a]"); return d && this.wrap.contains(d) ? X.parseAddr(d.dataset.a) : null; }
  bind() {
    const E = this.ed, fx = this.fx, W = this.wrap, root0 = this.el.firstElementChild;
    root0.addEventListener("mousedown", e => { if (e.target.closest(".xs-tools,.xs-ok,.xs-tip")) e.preventDefault(); });
    root0.addEventListener("click", e => { const b = e.target.closest("[data-do]"); if (b) { this.act(b.dataset.do); if (!this.touch && !this.mode && !this.o.mini) E.focus({ preventScroll: true }); } const n = e.target.closest(".xs-tip [data-n]"); if (n) this.accept(n.dataset.n); });
    W.addEventListener("pointerdown", e => {
      this.touch = e.pointerType === "touch"; if (e.target === E || e.button || e.target.closest(".xs-tip")) return;
      if (e.target === this.handle) { e.preventDefault(); this.stop(); this.drag = { k: "fill", b: this.box(), d: null }; try { this.handle.setPointerCapture(e.pointerId); } catch (x) {} return; }
      if (this.touch) return; const td = e.target.closest("td[data-a]"); if (!td) return; e.preventDefault(); const p = X.parseAddr(td.dataset.a);
      if (this.canPoint()) { if (p.r === this.s.r && p.c === this.s.c) return; this.point(p.r, p.c); this.drag = { k: "pt", p }; return; }
      this.stop(); if (e.shiftKey) this.select(this.s.r, this.s.c, p.r, p.c); else this.select(p.r, p.c); this.drag = { k: "sel", p }; E.focus({ preventScroll: true });
    });
    W.addEventListener("mousedown", e => { if (this.touch && this.mode && e.target !== E) e.preventDefault(); });
    this.onMove = e => {
      const d = this.drag; if (!d) return; const p = this.hit(e); if (!p) return;
      if (d.k === "pt") this.point(d.p.r, d.p.c, p.r, p.c); else if (d.k === "sel") { if (p.r !== this.s.r2 || p.c !== this.s.c2) { this.s.r2 = p.r; this.s.c2 = p.c; this.paint(); } }
      else { const b = d.b, dn = p.r - b.r2, rt = p.c - b.c2; d.d = dn > 0 && dn >= rt ? { ...b, r2: p.r } : rt > 0 ? { ...b, c2: p.c } : null; this.place(this.selBox, d.d || b); this.selBox.classList.toggle("filling", !!d.d); }
    };
    this.onUp = () => { const d = this.drag; this.drag = null; if (d && d.k === "fill") { this.selBox.classList.remove("filling"); if (d.d) this.fill(d.b, d.d); else this.paint(); if (!this.touch) E.focus({ preventScroll: true }); } };
    addEventListener("pointermove", this.onMove); addEventListener("pointerup", this.onUp); addEventListener("pointercancel", this.onUp);
    W.addEventListener("click", e => { if (!this.touch) return; const td = e.target.closest("td[data-a]"); if (!td) return; const p = X.parseAddr(td.dataset.a); if (this.canPoint() && !(p.r === this.s.r && p.c === this.s.c)) { this.point(p.r, p.c); return; } const same = p.r === this.s.r && p.c === this.s.c && !this.mode; this.stop(); this.select(p.r, p.c, null, null, true); if (same) fx.focus(); });
    W.addEventListener("dblclick", e => { if (e.target === this.handle) { this.copyDown(); return; } if (e.target.closest("td[data-a]") && !this.mode && !this.touch) this.start(String(this.look(this.at())), "edit", "cell"); });
    E.addEventListener("input", () => { if (this.mode) { this.pt = null; this.src = "cell"; this.typed(); } else this.start(E.value, "enter", "cell"); });
    E.addEventListener("keydown", e => this.key(e)); fx.addEventListener("keydown", e => this.key(e));
    fx.addEventListener("focus", () => { if (this.mode) { if (this.src === "cell") { this.src = "bar"; this.ed.classList.add("idle"); this.ed.style.width = "2px"; } return; } if (!this.locked(this.at())) { const k = fx.value.length; this.start(fx.value, "edit", "bar"); fx.setSelectionRange(k, k); } });
    fx.addEventListener("input", () => { this.pt = null; this.src = "bar"; if (!this.mode) this.mode = "edit"; this.typed(); });
    for (const i of [E, fx]) { i.addEventListener("click", () => { if (this.mode) { this.pt = null; if (this.mode === "enter") this.mode = "edit"; this.suggest(); } }); i.addEventListener("blur", e => { if (this.mode && !this.el.contains(e.relatedTarget)) setTimeout(() => { if (this.mode && !this.el.contains(document.activeElement)) this.commit(); }, 0); }); }
    E.addEventListener("copy", e => { if (this.mode) return; e.preventDefault(); const b = this.box(), txt = this.tsv(); e.clipboardData.setData("text/plain", txt); this.clip = { b, txt, v: this.list(b).map(a => { const p = X.parseAddr(a); return [p.r - b.r1, p.c - b.c1, this.val(a)]; }) }; this.say("Đã chép. Chọn ô đích rồi dán."); });
    E.addEventListener("cut", e => { if (this.mode) return; e.preventDefault(); e.clipboardData.setData("text/plain", this.tsv()); this.act("clear"); });
    E.addEventListener("paste", e => { if (this.mode) return; e.preventDefault(); this.paste(e.clipboardData.getData("text/plain")); });
    this.ro = new ResizeObserver(() => this.paint()); this.ro.observe(this.scroll);
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => this.paint());
  }
  key(e) {
    if (e.isComposing) return; const k = e.key, ctl = e.ctrlKey || e.metaKey, AR = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k], stop = () => { e.preventDefault(); };
    if (k === "F4") { stop(); this.dollar(); return; } if (e.altKey && k === "=") { stop(); this.autosum(); return; }
    if (this.mode) {
      if (this.opts && this.opts.length && !this.tip.hidden) { if (k === "Tab" || (k === "Enter" && this.touch)) { stop(); this.accept(this.opts[this.pick]); return; } if (k === "ArrowDown" || k === "ArrowUp") { stop(); this.pick = (this.pick + AR[0] + this.opts.length) % this.opts.length;[...this.tip.children].forEach((x, i) => x.classList.toggle("on", i === this.pick)); return; } }
      if (k === "Enter" || k === "Tab") { stop(); const bar = this.src === "bar"; this.commit(); this.go(...(k === "Tab" ? [0, e.shiftKey ? -1 : 1] : [e.shiftKey ? -1 : 1, 0])); if (this.touch) this.fx.blur(); else if (bar || document.activeElement !== this.ed) this.ed.focus({ preventScroll: true }); return; }
      if (k === "Escape") { stop(); this.cancel(); if (!this.touch) this.ed.focus({ preventScroll: true }); return; }
      if (k === "F2") { stop(); this.mode = this.mode === "enter" ? "edit" : "enter"; return; }
      if (AR && this.mode === "enter" && this.src === "cell" && !ctl) {
        if (this.canPoint()) { stop(); const p = this.pt && this.pt.e === this.ed.selectionStart ? this.pt : null, f = p ? (e.shiftKey ? [p.r2, p.c2] : [p.r1, p.c1]) : [this.s.r, this.s.c], q = this.step(f[0], f[1], ...AR); p && e.shiftKey ? this.point(p.r1, p.c1, q[0], q[1]) : this.point(q[0], q[1]); const z = this.pt; this.reveal(z.r2, z.c2); }
        else if (this.inp().value[0] !== "=") { stop(); this.commit(); this.go(...AR); }
      } else if (AR || k === "Home" || k === "End") setTimeout(() => { if (this.mode) { this.pt = null; this.hintArgs(); } }, 0);
      return;
    }
    if (e.target === this.fx) return;
    if (AR) { stop(); if (ctl) { let n = 0, s = this.s; const full = () => this.c.get(X.addr(this.s.r, this.s.c)) != null; this.go(...AR); const f = full(); while (n++ < 300) { const o = { ...this.s }; this.go(...AR); if (this.s.r === o.r && this.s.c === o.c) break; if (full() !== f) { if (f) this.select(o.r, o.c); break; } } if (e.shiftKey) this.select(s.r, s.c, this.s.r, this.s.c); } else this.go(...AR, e.shiftKey); return; }
    if (k === "Enter") { stop(); this.go(e.shiftKey ? -1 : 1, 0); } else if (k === "Tab") { stop(); this.go(0, e.shiftKey ? -1 : 1); } else if (k === "F2") { stop(); this.start(String(this.look(this.at())), "edit", "cell"); }
    else if (k === "Delete" || k === "Backspace") { stop(); this.act("clear"); } else if (k === "Escape") this.ed.blur(); else if (k === "Home") { stop(); this.select(this.s.r, 1); }
    else if (k === "PageDown" || k === "PageUp") { stop(); for (let i = 0; i < 12; i++) this.go(k === "PageDown" ? 1 : -1, 0); }
    else if (ctl && !e.altKey) { const z = k.toLowerCase(), f = z === "z" ? (e.shiftKey ? "redo" : "undo") : { y: "redo", d: "down", r: "right" }[z]; if (f) { stop(); this.act(f); } }
  }
  destroy() { removeEventListener("pointermove", this.onMove); removeEventListener("pointerup", this.onUp); removeEventListener("pointercancel", this.onUp); this.ro.disconnect(); }
}
root.BANG = { Sheet, DOC, esc };
})(self);
