"""ตรวจยอด PO: เทียบรายงานสั่งซื้อ (PDF) กับสเปรดชีตตามเลขที่ PO"""
import io
import re

import pandas as pd
import streamlit as st

import core

st.set_page_config(page_title="ตรวจยอด PO", page_icon="🧾", layout="wide")


@st.cache_data(show_spinner="กำลังอ่าน PDF…")
def load_pdf(data: bytes):
    return core.read_pdf(data)


@st.cache_data(show_spinner="กำลังอ่านชีต…")
def load_wb(name: str, data: bytes):
    return core.read_workbook(name, data)


def fmt_signed(n: float) -> str:
    return ("+" if n > 0 else "−" if n < 0 else "") + f"{abs(n):,.2f}".rstrip("0").rstrip(".")


st.title("ตรวจยอด PO")
st.caption(
    "เทียบรายงานสั่งซื้อ (PDF) กับสเปรดชีตตามเลขที่ PO เลือกคอลัมน์ที่จะเทียบได้เอง "
    "แล้วดูว่ายอดไหนไม่ตรง อยู่ชีตไหน เซลล์ไหน"
)

# ---------------------------------------------------------------- 1. ไฟล์
st.subheader("1. เลือกไฟล์")
c1, c2 = st.columns(2)
pdf_file = c1.file_uploader("รายงานสั่งซื้อ (PDF)", type=["pdf"])
sheet_file = c2.file_uploader("สเปรดชีต (.xlsx / .csv)", type=["xlsx", "xlsm", "csv", "tsv"])
st.caption(
    "ถ้าข้อมูลอยู่ใน Google Sheets ให้ดาวน์โหลดเป็น .xlsx (ไฟล์ > ดาวน์โหลด > Microsoft Excel) จะได้ครบทุกชีต "
    "ถ้าเป็น .csv จะได้เฉพาะชีตที่เปิดอยู่"
)

if pdf_file and sheet_file:
    try:
        pdf_lines, n_pages = load_pdf(pdf_file.getvalue())
    except Exception as e:  # noqa: BLE001
        st.error(f"อ่าน PDF ไม่ได้: {e}")
        st.stop()
    if not pdf_lines:
        st.error("ไม่พบบรรทัดที่ขึ้นต้นด้วยวันที่และเลข PO ไฟล์นี้ควรเป็นรายงานการสั่งซื้อสินค้าแบบแสดงรายละเอียด")
        st.stop()
    try:
        wb = load_wb(sheet_file.name, sheet_file.getvalue())
    except Exception as e:  # noqa: BLE001
        st.error(f"อ่านสเปรดชีตไม่ได้: {e}")
        st.stop()
    st.success(f"PDF {n_pages} หน้า พบ {len(pdf_lines)} บรรทัดรายการ · สเปรดชีต {len(wb)} ชีต: " + ", ".join(s["name"] for s in wb))
    sig = f"{pdf_file.name}-{pdf_file.size}-{sheet_file.name}-{sheet_file.size}"
else:
    pdf_lines, wb = core.demo_data()
    sig = "demo"
    st.warning(
        "กำลังแสดงข้อมูลตัวอย่าง (สมมติ) เพื่อให้เห็นหน้าตาผลลัพธ์ "
        "อัปโหลดไฟล์ให้ครบทั้ง PDF และสเปรดชีตเพื่อเทียบข้อมูลจริง"
    )

# ---------------------------------------------------------------- 2. คอลัมน์
st.subheader("2. เลือกคอลัมน์ที่จะเทียบ")

names = [s["name"] for s in wb]
detected = {s["name"]: core.detect_header_row(s["grid"]) for s in wb}
default_sheets = [n for n in names if detected[n] >= 0] or names[:1]
chosen = st.multiselect("ชีตที่จะเทียบ", names, default=default_sheets, key=f"sheets-{sig}")
if not chosen:
    st.info("เลือกชีตที่จะเทียบอย่างน้อย 1 ชีต")
    st.stop()

header_rows = {}
with st.expander("แถวหัวตารางของแต่ละชีต (ตรวจพบอัตโนมัติ แก้ได้)"):
    cols = st.columns(min(len(chosen), 4))
    for i, n in enumerate(chosen):
        d = detected[n]
        header_rows[n] = cols[i % len(cols)].number_input(
            n, min_value=1, value=d + 1 if d >= 0 else 1, step=1, key=f"hr-{sig}-{n}",
            help="ตรวจพบหัวตารางอัตโนมัติ" if d >= 0 else "ไม่พบหัวตาราง ระบุแถวเอง",
        )

# ชื่อหัวคอลัมน์ทั้งหมด (รวมจากทุกชีตที่เลือก) พร้อมตัวอักษรคอลัมน์ของชีตแรกที่พบ
letters: dict[str, str] = {}
for s in wb:
    if s["name"] in chosen:
        for h in core.headers_of(s["grid"], header_rows[s["name"]] - 1):
            letters.setdefault(h["name"], h["letter"])
options = list(letters)
if not options:
    st.warning("ไม่พบหัวคอลัมน์ในแถวที่ระบุ ลองแก้แถวหัวตาราง")
    st.stop()


def pick(pred, fallback=None):
    for o in options:
        if pred(o):
            return o
    return fallback


def_key = pick(lambda o: re.search(r"(^|\s)PO(\s|$)", o, re.I), options[0])
def_val = pick(lambda o: o == "ราคาทุน") or pick(lambda o: "ทุน" in o)
def_item = pick(lambda o: re.search(r"บาร์โค้ด|barcode", o, re.I))
label = lambda n: f"{letters[n]} · {n}"  # noqa: E731

k1, k2, k3 = st.columns(3)
field = k1.selectbox("ฝั่ง PDF: เทียบกับคอลัมน์", list(core.PDF_FIELDS), format_func=core.PDF_FIELDS.get, key=f"field-{sig}")
key_header = k2.selectbox("ฝั่งชีต: คอลัมน์เลขที่ PO", options, index=options.index(def_key), format_func=label, key=f"key-{sig}")
item_opts = [None, *options]
item_header = k3.selectbox(
    "คอลัมน์ระบุรายการ (แสดงในผล)", item_opts, index=item_opts.index(def_item) if def_item else 0,
    format_func=lambda n: "ไม่ใช้" if n is None else label(n), key=f"item-{sig}",
)
value_headers = st.multiselect(
    "ฝั่งชีต: คอลัมน์ยอดที่จะเทียบ (เลือกหลายคอลัมน์ได้ ระบบรวมยอดให้)", options,
    default=[def_val] if def_val else [], format_func=label, key=f"vals-{sig}",
)
tol = st.number_input("ค่าเผื่อความต่าง (บาท)", min_value=0.0, value=0.01, step=0.01, format="%.2f", key=f"tol-{sig}")

if not value_headers:
    st.info("เลือกคอลัมน์ยอดอย่างน้อย 1 คอลัมน์")
    st.stop()

# ---------------------------------------------------------------- 3. ผล
st.subheader("3. ผลการเทียบ")
res = core.compare(
    pdf_lines, wb, field, key_header, value_headers, item_header or "", tol,
    [(n, header_rows[n]) for n in chosen],
)
pos = res["pos"]
mis = [o for o in pos if o["status"] != "ok"]
total = round(res["sheet_total"] - res["pdf_total"], 2)
all_ok = not mis and abs(total) <= tol

m1, m2, m3, m4 = st.columns(4)
m1.metric("ยอดรวม PDF", f"{res['pdf_total']:,.2f}")
m2.metric(f"ยอดรวมชีต ({' + '.join(value_headers)})", f"{res['sheet_total']:,.2f}")
m3.metric("ส่วนต่าง (ชีต − PDF)", "0" if all_ok else fmt_signed(total), delta_color="off")
m4.metric("PO ที่ไม่ตรง", f"{len(mis)} / {len(pos)}")

if all_ok:
    st.success("ยอดตรงกันทุก PO")
else:
    sum_mis = round(sum(o["diff"] for o in mis), 2)
    note = "รวมส่วนต่างทุกรายการแล้วเท่ากับส่วนต่างรวม" if abs(sum_mis - total) <= 0.005 else "ผลรวมต่างจากส่วนต่างรวมเล็กน้อย เพราะค่าเผื่อความต่าง"
    st.error(f"ยอดต่างกัน {fmt_signed(total)} บาท มาจาก {len(mis)} PO ในตารางด้านล่าง ({note})")

f1, f2 = st.columns([1, 1])
show_all = f1.toggle("แสดงทุก PO รวมที่ตรงแล้ว", value=False)
sheet_filter = f2.selectbox("กรองตามชีต", ["ทุกชีต", *chosen])


def table_rows(items):
    out = []
    for o in items:
        rows = o["left_s"] or o["rows"]
        shs = list(dict.fromkeys(x["sheet"] for x in rows))
        if rows:
            multi = len(shs) > 1
            cells = ", ".join((f'{x["sheet"]}!' if multi else "") + "+".join(x["refs"]) for x in rows)
        else:
            cells = "—"
        first_item = next((x["item"] for x in o["rows"] if x["item"]), "")
        if not o["rows"] and o["pdf"]:
            first_item = f'ผู้ขาย {o["pdf"][0]["sup"] or "-"}'
        out.append({
            "ชีต": ", ".join(shs) if shs else "—",
            "เซลล์": cells,
            "เลขที่ PO": o["po"],
            "รายการ": first_item,
            "ยอดชีต": o["sum_s"] if o["rows"] else float("nan"),
            "ยอด PDF": o["sum_p"] if o["pdf"] else float("nan"),
            "ส่วนต่าง": o["diff"],
            "สถานะ": core.STATUS_TH[o["status"]],
            "น่าจะเกิดจาก": " | ".join(o["hints"]),
        })
    return out


shown = [
    o for o in pos
    if (show_all or o["status"] != "ok")
    and (sheet_filter == "ทุกชีต" or any(x["sheet"] == sheet_filter for x in o["rows"]))
]
if not shown:
    st.info("ไม่มีรายการที่ไม่ตรงในตัวกรองนี้")
else:
    df = pd.DataFrame(table_rows(shown))
    show = df.copy()
    for c in ("ยอดชีต", "ยอด PDF"):
        show[c] = df[c].map(lambda v: "—" if pd.isna(v) else f"{v:,.2f}")
    styled = (
        show.style.format({"ส่วนต่าง": "{:+,.2f}"})
        .map(lambda v: "color:#b3261e;font-weight:600" if isinstance(v, (int, float)) and abs(v) > tol else "", subset=["ส่วนต่าง"])
        .set_properties(subset=["ยอดชีต", "ยอด PDF"], **{"text-align": "right"})
    )
    st.dataframe(styled, hide_index=True, width="stretch",
                 column_config={"น่าจะเกิดจาก": st.column_config.TextColumn(width="large")})
    st.caption(
        f"รวม {len(shown)} รายการที่แสดง · ยอดชีต {df['ยอดชีต'].sum():,.2f} · "
        f"ยอด PDF {df['ยอด PDF'].sum():,.2f} · ส่วนต่าง {fmt_signed(round(df['ส่วนต่าง'].sum(), 2))}"
    )
    d1, d2, _ = st.columns([1, 1, 3])
    d1.download_button("ดาวน์โหลด CSV", df.to_csv(index=False).encode("utf-8-sig"), "po_mismatch.csv", "text/csv")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="ยอดไม่ตรง")
    d2.download_button(
        "ดาวน์โหลด Excel", buf.getvalue(), "po_mismatch.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with st.expander("ยอดรวมแยกชีต"):
    st.dataframe(
        pd.DataFrame([{"ชีต": s["name"], "จำนวนแถว PO": s["rows"], "ยอดรวม": s["total"],
                       "หมายเหตุ": "ข้าม (ไม่พบคอลัมน์)" if s.get("skipped") else ""} for s in res["per_sheet"]]),
        hide_index=True, width="stretch",
    )
for w in res["warnings"]:
    st.warning(w)
