"""ตรรกะหลักของแอพตรวจยอด PO: อ่าน PDF / ชีต แล้วเทียบยอดตามเลขที่ PO"""
from __future__ import annotations

import csv
import io
import re
from typing import Any

# คอลัมน์ฝั่ง PDF ที่เลือกเทียบได้
PDF_FIELDS = {
    "amt": "ราคารวมส่ง (ยอดสั่งซื้อ)",
    "ramt": "ราคารวมรับเข้า (ยอดที่รับของแล้ว)",
    "price": "ราคา/หน่วย",
    "disc": "ส่วนลด",
    "q": "จำนวนที่สั่ง",
    "rq": "จำนวนรับเข้าแล้ว",
}

_PDF_ROW = re.compile(
    r"^\s*(\d{2}/\d{2}/\d{4})\s+([A-Za-z]{2}[A-Za-z0-9]*\d{4,})\b(.*)$"
)
_DEC = re.compile(r"-?\d[\d,]*\.\d{2}(?!\d)")
_SUP = re.compile(r"\d{2}/\d{2}/\d{2}\s+([A-Z]{2,4})\b")
_PO_CELL = re.compile(r"^[A-Za-z]{2}[A-Za-z0-9-]*\d{3,}$")


# ---------- ตัวช่วยทั่วไป ----------
def col_letter(i: int) -> str:
    """index เริ่ม 0 -> A, B, ..., AA"""
    s, i = "", i + 1
    while i > 0:
        i, m = divmod(i - 1, 26)
        s = chr(65 + m) + s
    return s


def to_num(v: Any) -> float | None:
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[,฿\s]", "", str(v))
    if not re.fullmatch(r"-?\d+(\.\d+)?", s):
        return None
    return float(s)


def norm(v: Any) -> str:
    return "" if v is None else re.sub(r"\s+", " ", str(v)).strip()


def r2(x: float) -> float:
    return round(x + 0.0, 2)


# ---------- PDF ----------
def group_lines(words: list[dict], tol: float = 3.0) -> list[str]:
    """รวมคำ (จาก pdfplumber) ที่อยู่ระดับบรรทัดเดียวกันให้เป็นข้อความ 1 บรรทัด"""
    ws = [w for w in words if w["text"].strip()]
    ws.sort(key=lambda w: (w["top"], w["x0"]))
    lines: list[dict] = []
    for w in ws:
        if lines and abs(lines[-1]["top"] - w["top"]) <= tol:
            lines[-1]["items"].append(w)
        else:
            lines.append({"top": w["top"], "items": [w]})
    return [
        " ".join(i["text"].strip() for i in sorted(l["items"], key=lambda i: i["x0"]))
        for l in lines
    ]


def parse_pdf_lines(lines: list[str]) -> list[dict]:
    out = []
    for line in lines:
        m = _PDF_ROW.match(line)
        if not m:
            continue
        rest = m.group(3)
        nums = [to_num(x) for x in _DEC.findall(rest)]
        rec = {"po": m.group(2), "date": m.group(1), "q": 0.0, "rq": 0.0,
               "price": 0.0, "disc": 0.0, "amt": 0.0, "ramt": 0.0}
        if len(nums) >= 6:
            rec["q"], rec["rq"], rec["price"], rec["disc"], rec["amt"], rec["ramt"] = nums[-6:]
        elif len(nums) >= 2:
            rec["q"], rec["rq"] = nums[0], nums[1]
        sup = _SUP.search(rest)
        rec["sup"] = sup.group(1) if sup else ""
        out.append(rec)
    return out


def read_pdf(data: bytes) -> tuple[list[dict], int]:
    """อ่านรายงานสั่งซื้อ PDF -> (รายการ, จำนวนหน้า)"""
    import pdfplumber

    lines: list[str] = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        pages = len(pdf.pages)
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=2, y_tolerance=2, keep_blank_chars=False)
            lines.extend(group_lines(words))
    return parse_pdf_lines(lines), pages


# ---------- ชีต ----------
def read_workbook(name: str, data: bytes) -> list[dict]:
    """อ่าน .xlsx / .csv -> [{'name': ชื่อชีต, 'grid': ตาราง 2 มิติ (index ตรงกับ A1)}]"""
    if name.lower().endswith((".csv", ".tsv", ".txt")):
        text = data.decode("utf-8-sig", errors="replace")
        delim = "\t" if name.lower().endswith(".tsv") else ","
        grid = [row for row in csv.reader(io.StringIO(text), delimiter=delim)]
        return [{"name": re.sub(r"\.[^.]+$", "", name), "grid": grid}]
    import openpyxl

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    out = []
    for ws in wb.worksheets:
        grid = [list(row) for row in ws.iter_rows(values_only=True)]
        out.append({"name": ws.title, "grid": grid})
    return out


def detect_header_row(grid: list[list]) -> int:
    """คืน index (เริ่ม 0) ของแถวหัวตารางที่มีคำว่า PO หรือ -1"""
    for r, row in enumerate(grid[:25]):
        n, has_po = 0, False
        for v in row:
            s = norm(v)
            if s:
                n += 1
                if re.search(r"(^|\s)PO(\s|$)", s, re.I):
                    has_po = True
        if has_po and n >= 3:
            return r
    return -1


def headers_of(grid: list[list], hr: int) -> list[dict]:
    if hr < 0 or hr >= len(grid):
        return []
    return [
        {"idx": c, "letter": col_letter(c), "name": norm(v)}
        for c, v in enumerate(grid[hr])
        if norm(v)
    ]


def rank_key_headers(wb: list[dict], sheets: list[tuple[str, int]], pdf_pos: set[str]) -> list[str]:
    """หัวคอลัมน์ที่มีเลข PO ตรงกับใน PDF เรียงจากตรงมากไปน้อย (ใช้เป็นตัวเลือกคอลัมน์จับคู่)"""
    by_name = {s["name"]: s for s in wb}
    score: dict[str, int] = {}
    for name, header_row in sheets:
        sh = by_name.get(name)
        if not sh:
            continue
        grid, hr = sh["grid"], header_row - 1
        for h in headers_of(grid, hr):
            n = 0
            for row in grid[hr + 1:]:
                if h["idx"] < len(row) and norm(row[h["idx"]]) in pdf_pos:
                    n += 1
            score[h["name"]] = score.get(h["name"], 0) + n
    return [n for n, v in sorted(score.items(), key=lambda kv: -kv[1]) if v > 0]


# ---------- เทียบยอด ----------
def compare(pdf_lines, wb, field, key_header, value_headers, item_header, tol, sheets):
    """sheets = [(ชื่อชีต, แถวหัวตาราง เริ่ม 1), ...]"""
    warnings: list[str] = []
    P: dict[str, list[dict]] = {}
    pdf_total = 0.0
    for i, l in enumerate(pdf_lines):
        v = l.get(field, 0.0) or 0.0
        pdf_total += v
        P.setdefault(l["po"], []).append({"po": l["po"], "sup": l.get("sup", ""), "v": v, "rq": l.get("rq", 0.0), "i": i})

    S: dict[str, list[dict]] = {}
    per_sheet, sheet_total = [], 0.0
    sheet_idx = {n: i for i, (n, _) in enumerate(sheets)}
    by_name = {s["name"]: s for s in wb}

    for name, header_row in sheets:
        sh = by_name.get(name)
        if not sh:
            continue
        hr, grid = header_row - 1, sh["grid"]
        hdr = grid[hr] if 0 <= hr < len(grid) else []

        def find(h):
            for c, v in enumerate(hdr):
                if norm(v) == h:
                    return c
            return -1

        kc = find(key_header)
        if kc < 0:
            warnings.append(f'ชีต "{name}": ไม่พบคอลัมน์ "{key_header}" ที่แถวหัวตาราง {header_row} (ข้ามชีตนี้)')
            per_sheet.append({"name": name, "rows": 0, "total": 0.0, "skipped": True})
            continue
        vcs = []
        for h in value_headers:
            c = find(h)
            if c < 0:
                warnings.append(f'ชีต "{name}": ไม่พบคอลัมน์ยอด "{h}"')
            else:
                vcs.append(c)
        if not vcs:
            per_sheet.append({"name": name, "rows": 0, "total": 0.0, "skipped": True})
            continue
        ic = find(item_header) if item_header else -1
        skip = {kc, *vcs}
        n, tot = 0, 0.0
        for r in range(hr + 1, len(grid)):
            row = grid[r]
            po = norm(row[kc]) if kc < len(row) else ""
            if not _PO_CELL.match(po):
                continue
            v, refs = 0.0, []
            for c in vcs:
                nv = to_num(row[c]) if c < len(row) else None
                if nv is not None:
                    v += nv
                    refs.append(f"{col_letter(c)}{r + 1}")
            if not refs:
                refs.append(f"{col_letter(vcs[0])}{r + 1}")
            v = r2(v)
            S.setdefault(po, []).append({
                "sheet": name, "r": r + 1, "po": po,
                "item": norm(row[ic]) if 0 <= ic < len(row) else "",
                "v": v, "refs": refs, "row": row, "hdr": hdr, "skip": skip})
            n += 1
            tot += v
        sheet_total += tot
        per_sheet.append({"name": name, "rows": n, "total": r2(tot)})

    keys = list(dict.fromkeys([*S.keys(), *P.keys()]))
    pos = []
    for po in keys:
        pl, sr = P.get(po, []), S.get(po, [])
        sum_p = r2(sum(p["v"] for p in pl))
        sum_s = r2(sum(s["v"] for s in sr))
        diff = r2(sum_s - sum_p)
        if abs(diff) <= tol:
            status = "ok"
        elif not pl:
            status = "sheet-only"
        elif not sr:
            status = "pdf-only"
        else:
            status = "diff"
        used, left_s = set(), []
        for s in sr:
            j = next((k for k, p in enumerate(pl) if k not in used and abs(p["v"] - s["v"]) <= tol), -1)
            if j >= 0:
                used.add(j)
            else:
                left_s.append(s)
        left_p = [p for k, p in enumerate(pl) if k not in used]
        o = {"po": po, "status": status, "sum_s": sum_s, "sum_p": sum_p, "diff": diff,
             "rows": sr, "pdf": pl, "left_s": left_s, "left_p": left_p, "hints": []}
        if status != "ok":
            o["hints"] = make_hints(o, field, tol)
        o["order"] = sheet_idx[sr[0]["sheet"]] * 1_000_000 + sr[0]["r"] if sr else 10**12
        pos.append(o)
    pos.sort(key=lambda o: o["order"])
    return {"pos": pos, "pdf_total": r2(pdf_total), "sheet_total": r2(sheet_total),
            "per_sheet": per_sheet, "warnings": warnings}


def make_hints(o: dict, field: str, tol: float) -> list[str]:
    d = o["diff"]
    if o["status"] == "sheet-only":
        return ["มี PO นี้ในชีต แต่ไม่มีใน PDF (อาจยังไม่สั่ง หรือเป็นรายงานคนละช่วงเวลา)"]
    if o["status"] == "pdf-only":
        return ["มี PO นี้ใน PDF แต่ไม่พบในชีตที่เลือก (อาจยังไม่ได้บันทึก หรืออยู่คนละชีต)"]
    h: list[str] = []
    if field in ("ramt", "rq") and o["pdf"] and all(not p["rq"] for p in o["pdf"]) and o["sum_s"] > 0:
        h.append("PDF ระบุว่ายังไม่รับของเข้า (จำนวนรับ = 0) แต่ชีตมียอด")
    if o["sum_p"] > 0 and abs(d - o["sum_p"] * 0.07) <= 1:
        h.append("ส่วนต่างเท่ากับ VAT 7% ของยอด PDF ชีตน่าจะรวม VAT ไว้แล้ว")
    if d < 0:
        seen = set()
        for s in (o["left_s"] or o["rows"]):
            for c, cell in enumerate(s["row"]):
                if c in s["skip"] or c >= len(s["hdr"]):
                    continue
                name = norm(s["hdr"][c])
                nv = to_num(cell)
                if name and nv is not None and abs(nv) > tol and abs(nv - abs(d)) <= tol and (name, s["r"]) not in seen:
                    seen.add((name, s["r"]))
                    h.append(f'PDF มียอด {abs(d):g} ที่ชีตเก็บไว้ในคอลัมน์ "{name}" ({col_letter(c)}{s["r"]}) ลองเพิ่มคอลัมน์นี้ในช่องเทียบ')
    nz = sum(1 for p in o["pdf"] if abs(p["v"]) > tol)
    if nz != len(o["rows"]):
        h.append(f'PDF มี {nz} บรรทัดที่มียอด ชีตมี {len(o["rows"])} แถว')
    if not h:
        h.append("ยอดต่างกันโดยไม่พบสาเหตุอัตโนมัติ ต้องเช็กกับเอกสารต้นฉบับ")
    return h


# ---------- ตัวช่วยแสดงผล ----------
def location(o: dict) -> str:
    rows = o["left_s"] or o["rows"]
    if not rows:
        return "ไม่มีในชีตที่เลือก"
    by: dict[str, list[str]] = {}
    for x in rows:
        by.setdefault(x["sheet"], []).append("+".join(x["refs"]))
    return " / ".join(f"{n} · {', '.join(refs)}" for n, refs in by.items())


STATUS_TH = {"ok": "ตรงกัน", "diff": "ยอดต่างกัน", "sheet-only": "มีแต่ในชีต", "pdf-only": "มีแต่ใน PDF"}


def demo_data():
    """ข้อมูลตัวอย่าง (สมมติทั้งหมด)"""
    H = ["SO", "วันที่รับมัดจำ", "วันที่สั่งของ", "เลขที่ PO", "บาร์โค้ด", "รายละเอียด", "Sup", "จำนวน", "ราคาทุน", "vat", "ค่าส่ง", "ทุนรวมส่ง"]

    def row(po, bc, sup, i, j, k, l):
        return ["", "", "", po, bc, "สินค้าตัวอย่าง", sup, 1, i, j, k, l]

    a = [["ตัวอย่าง: สรุปงานประจำเดือน"], H,
         row("POHPO26990001", "DEMO-AAA-01", "AAA", 1600, None, None, 1600),
         row("POHPO26990002", "DEMO-BBB-02", "BBB", 8560, None, None, 8560),
         row("POHPO26990003", "DEMO-CCC-03", "CCC", 950, None, 100, 1050),
         row("POHPO26990004", "DEMO-DDD-04", "DDD", 2000, 140, None, 2140),
         row("POHPO26990005", "DEMO-EEE-05", "EEE", 1200, None, None, 1200)]
    b = [["ตัวอย่าง: สรุปงานประจำเดือน"], H,
         row("POHPO26990006", "DEMO-FFF-06", "FFF", 2500, None, None, 2500),
         row("POHPO26990007", "DEMO-GGG-07", "GGG", 3700, None, None, 3700)]

    def p(po, sup, v):
        return {"po": po, "date": "01/10/2569", "sup": sup, "q": 1.0, "rq": 1.0, "price": v, "disc": 0.0, "amt": v, "ramt": v}

    pdf = [p("POHPO26990001", "AAA", 1600), p("POHPO26990002", "BBB", 8000), p("POHPO26990003", "CCC", 950),
           p("POHPO26990003", "CCC", 100), p("POHPO26990004", "DDD", 2000), p("POHPO26990006", "FFF", 2500),
           p("POHPO26990007", "GGG", 3500), p("POHPO26990008", "HHH", 900)]
    return pdf, [{"name": "10/69 (ตัวอย่าง)", "grid": a}, {"name": "11/69 (ตัวอย่าง)", "grid": b}]
