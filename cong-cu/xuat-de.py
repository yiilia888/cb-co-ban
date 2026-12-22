"""Chuyển 7 file files/*.xlsx thành đề làm trên web: excel/de-1.json … de-7.json
Chạy từ thư mục gốc:  python3 cong-cu/xuat-de.py   (cần openpyxl)
Sheet "Đề bài" cho giao diện, sheet "Kết quả" cho đáp án. Màu nền quyết định vai trò của ô."""
import openpyxl, glob, json, re, datetime
KIND = {"2440B3": "b", "E5EAFB": "h", "F2F2F2": "l", "FFF2CC": "y", "E2EFDA": "g"}
EPOCH = datetime.datetime(1899, 12, 30)
col = openpyxl.utils.get_column_letter

for no, f in enumerate(sorted(glob.glob("files/*.xlsx")), 1):
    wb = openpyxl.load_workbook(f)
    d, k = wb["Đề bài"], wb["Kết quả"]
    styles, cells, key, merges, hidden, rows, parts = [], {}, {}, [], [], {}, []

    def style(c, kind):
        fmt = c.number_format if c.number_format != "General" else ""
        s = [kind, fmt, 1 if c.font.b else 0, {"center": "c", "right": "r"}.get(c.alignment.horizontal, ""), 1 if c.alignment.wrap_text else 0]
        if s not in styles: styles.append(s)
        return styles.index(s)

    # Dòng chữ hướng dẫn (chỉ có cột A) được đưa sang bảng yêu cầu bên cạnh, ẩn khỏi lưới
    a = {r: d.cell(r, 1).value for r in range(1, d.max_row + 1)}
    alone = lambda r: all(d.cell(r, c).value is None for c in range(2, d.max_column + 1))
    ctx, cur, mode, prelude = "", None, "", ""
    for r in range(1, d.max_row + 1):
        t = a[r]
        if not isinstance(t, str) or not alone(r):
            mode = "" if t is None or not alone(r) else mode
            if t is None and alone(r) and all(d.cell(r, c).fill.fill_type is None for c in range(1, 8)): hidden.append(r) if r < 8 else None
            continue
        m = re.match(r"BÀI (\d+) \((\d+) điểm\): (.*)", t)
        if m:
            if cur: cur["end"] = r - 1
            cur = {"title": m[3].capitalize() if False else m[3], "points": int(m[2]), "ctx": "", "reqs": [], "start": r, "end": d.max_row}
            parts.append(cur); mode = ""; continue
        if r <= 4: hidden.append(r); continue
        if t.startswith("BỐI CẢNH"): hidden.append(r); mode = "ctx"; continue
        if t == "YÊU CẦU:": hidden.append(r); mode = "req"; continue
        if mode == "ctx":
            hidden.append(r)
            if cur: cur["ctx"] = t
            else: prelude = t
            mode = ""; continue
        if mode == "req" and re.match(r"\d+\. ", t):
            hidden.append(r); cur["reqs"].append(re.sub(r"^\d+\. ", "", t)); continue
        mode = ""

    for row in d.iter_rows():
        for c in row:
            if type(c).__name__ == "MergedCell" or c.row in hidden: continue
            kind = KIND.get(c.fill.fgColor.rgb[2:], "") if c.fill.fill_type else ""
            v, kv = c.value, k[c.coordinate].value
            isf = isinstance(kv, str) and kv.startswith("=")
            if kind == "y" and isf:
                key[c.coordinate] = kv
                if v is not None:      # file gốc để nhãn "Tổng cộng" đè lên ô cần điền: chuyển nhãn sang cột A
                    assert d.cell(c.row, 1).value in (None, v), (f, c.coordinate, v)
                    cells[f"A{c.row}"] = [v, style(c, "")]; v = None
            if isinstance(v, datetime.datetime): v = (v - EPOCH).days
            if v is None and not kind: continue
            cells[c.coordinate] = [v, style(c, kind)] if v is not None else [None, style(c, kind)]
    for m in d.merged_cells.ranges:
        if m.min_row in hidden: continue
        merges.append(str(m))
    cf = []
    for rng in d.conditional_formatting:
        for x in rng.rules:
            cf.append([str(rng.sqref), re.sub(r"^OR\((.*)\)$", r"\1", x.formula[0])])
    for r in range(1, d.max_row + 1):
        h = d.row_dimensions[r].height
        if h and h > 20 and r not in hidden: rows[r] = round(h * 1.33)
    ncol = max(openpyxl.utils.cell.coordinate_from_string(x)[0].__len__() and openpyxl.utils.column_index_from_string(openpyxl.utils.cell.coordinate_from_string(x)[0]) for x in list(cells))
    widths = [round((d.column_dimensions[col(i)].width or 10)) for i in range(1, ncol + 1)]
    if no == 1:                                  # lưới ngày công chỉ cần ô hẹp
        widths = [w if i < 7 else 7 if i < 33 else 13 for i, w in enumerate(widths)]
    head = re.search(r"C&B · (.*) · ĐỀ", d["A1"].value)[1]
    meta = d["A2"].value
    out = {"no": no, "file": f.split("/")[1], "title": head, "minutes": int(re.search(r"(\d+) phút", meta)[1]), "ctx": prelude,
           "ncol": ncol, "nrow": d.max_row, "widths": widths, "rows": rows, "hidden": hidden, "merges": merges, "styles": styles,
           "parts": parts, "cf": cf, "cells": cells, "key": key}
    with open(f"excel/de-{no}.json", "w", encoding="utf-8") as fh:
        body = ",\n".join(f'"{n}":' + (("{\n" + ",\n".join(f'"{a}":' + json.dumps(v, ensure_ascii=False, separators=(",", ":")) for a, v in val.items()) + "\n}")
                 if n in ("cells", "key") else json.dumps(val, ensure_ascii=False, separators=(",", ":"))) for n, val in out.items())
        fh.write("{\n" + body + "\n}\n")
    print(no, head, len(cells), "ô,", len(key), "ô cần điền,", sum(p["points"] for p in parts), "điểm;", "ẩn", len(hidden), [ (p['start'],p['end'],len(p['reqs'])) for p in parts])
