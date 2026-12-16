#!/usr/bin/env python3
"""ตรวจตัวเลขในรายงานภาษีซื้อ (FlowAccount / PEAK) แบบ deterministic

งานที่สคริปต์ทำ (ไม่ต้องใช้ดุลยพินิจ):
  - หาแถว header / แถวยอดรวม / เดือนภาษีจากหัวรายงาน และจับคู่คอลัมน์อัตโนมัติ
  - checksum เลขผู้เสียภาษี 13 หลัก, สาขา 5 หลัก
  - VAT 7% และ มูลค่า+VAT=รวม ระดับ 0.01 บาท
  - ยอดรวมท้ายรายงาน (สูตรหรือค่าคงที่ ครอบช่วงถูกไหม) เทียบผลรวมจริง
  - ลำดับที่ขาด/ซ้ำ, ใบกำกับซ้ำ (เลขที่+ผู้ขาย), ใบเนื้อหาเหมือนกันต่างเลขที่
  - วันที่: แปลงข้อความ dd/mm/yyyy, flag เซลล์ที่ Excel แปลงเป็นวันที่เอง (วัน/เดือนอาจสลับ),
    ใบเดือนก่อน (ม.82/3) และใบที่เกิน 6 เดือน
  - เทียบซ้ำข้ามเดือนกับรายงานเดือนก่อน (--prev)
  - เทียบกับค่าที่อ่านจาก PDF (--pdf-values CSV) ระดับสตางค์

งานที่ AI ทำเอง: อ่าน PDF, ตัดสิน ม.86/4 และภาษีซื้อต้องห้าม ม.82/5 แล้วกรอกลง CSV ให้สคริปต์เทียบ

ตัวอย่าง:
  python audit_report.py report.xlsx                      # เลือกชีตภาษีซื้ออัตโนมัติ
  python audit_report.py report.xlsx --sheet "รายงานภาษีซื้อ Peak" --out result.xlsx
  python audit_report.py report.xlsx --prev sep.xlsx --prev aug.xlsx
  python audit_report.py report.xlsx --pdf-values pdf.csv
  python audit_report.py tin 0105536012345
  python audit_report.py vat 1000 70 1070

pdf.csv คอลัมน์: invoice_no,tin,date(dd/mm/yyyy),base,vat[,branch,page,note][,buyer_name,buyer_tin,buyer_branch,buyer_address][,printed_subtotal,printed_vat,printed_total,uncertain,elements,partial,ref]
(ผู้ซื้อในหัวรายงานถูกอ่านอัตโนมัติ ถ้าไม่มีใส่ --buyer-name/--buyer-tin/--buyer-branch/--buyer-address)
ถ้ารูปแบบไฟล์ไม่รู้จัก สคริปต์จะหยุด (exit 2, LAYOUT_ERROR) ไม่เดา ให้ระบุ --map ช่อง=คอลัมน์ เอง
"""
import argparse
import datetime as dt
import json
import re
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

THAI_MONTHS = {m: i + 1 for i, m in enumerate(
    "มกราคม กุมภาพันธ์ มีนาคม เมษายน พฤษภาคม มิถุนายน กรกฎาคม สิงหาคม กันยายน ตุลาคม พฤศจิกายน ธันวาคม".split())}

# canonical field -> list of header keywords (checked in order; first match wins)
FIELD_KEYS = {
    "seq": ["ลำดับ"],
    "inv_no": ["เลขที่ใบกำกับ"],
    "doc_no": ["เลขที่เอกสาร"],
    "date": ["วันที่ใบกำกับ", "วันที่ออก", "วันที่", "วัน เดือน ปี"],
    "vendor": ["ผู้ขาย", "ผู้ให้บริการ", "ผู้จำหน่าย", "ชื่อผู้ขาย", "ชื่อลูกค้า", "ชื่อ"],
    "tin": ["เลขที่ 13", "เลขประจำตัวผู้เสียภาษี", "เลขผู้เสียภาษี", "13 หลัก", "tax id"],
    "branch": ["สาขา", "สถานประกอบการ"],
    "exempt": ["ไม่มี vat", "ยกเว้น"],
    "zero": ["vat 0%", "0%"],
    "base": ["vat 7%", "มูลค่าสินค้า", "มูลค่า", "จำนวนเงิน", "ก่อนภาษี"],
    "vat": ["ยอด vat", "ภาษีมูลค่าเพิ่ม", "จำนวนภาษี", "ภาษี", "vat"],
    "total": ["ทั้งหมด", "รวมทั้งสิ้น", "รวมเงิน", "รวม"],
    "status": ["สถานะ"],
}
# a header containing any of these words is never mapped to that field
FIELD_EXCLUDE = {"base": ["ภาษีมูลค่าเพิ่ม", "ยอด vat", "จำนวนภาษี"], "vat": ["vat 7%", "vat 0%", "ไม่มี vat"],
                 "total": ["ภาษี"], "date": ["เลขที่"], "vendor": ["ชื่อสินค้า", "สาขา", "เลข"]}
TOTAL_ROW_WORDS = ("รวมทั้งหมด", "รวมทั้งสิ้น", "ยอดรวม", "รวม")


def D(x):
    if x is None or x == "":
        return None
    if isinstance(x, (int, float, Decimal)):
        return Decimal(str(x))
    s = str(x).replace(",", "").strip()
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return Decimal(s)
    except Exception:
        return None


def r2(x):
    return x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def digits(x):
    if x is None:
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return re.sub(r"\D", "", str(x))


def tin_valid(tin):
    d = digits(tin)
    if len(d) == 12:  # leading zero lost
        d = "0" + d
    if len(d) != 13:
        return False
    s = sum(int(d[i]) * (13 - i) for i in range(12))
    return (11 - s % 11) % 10 == int(d[12])


def norm_tin(tin):
    d = digits(tin)
    return "0" + d if len(d) == 12 else d


def parse_date(v):
    """return (date, flag). flag='excel_converted' if cell was a real date (day/month may be swapped)."""
    if v is None or v == "":
        return None, "missing"
    if isinstance(v, dt.datetime):
        return v.date(), "excel_converted"
    if isinstance(v, dt.date):
        return v, "excel_converted"
    s = str(v).strip()
    m = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", s)
    if m:
        d_, mo, y = map(int, m.groups())
        if y < 100:
            y += 2500 if y > 40 else 2000
        if y > 2400:
            y -= 543
        try:
            return dt.date(y, mo, d_), None
        except ValueError:
            return None, "invalid"
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        y, mo, d_ = map(int, m.groups())
        if y > 2400:
            y -= 543
        return dt.date(y, mo, d_), "iso_text"
    return None, "invalid"


def month_diff(a, b):
    return (b.year - a.year) * 12 + (b.month - a.month)


def find_header(ws, max_scan=30):
    best, best_score = None, 0
    for r in range(1, min(ws.max_row, max_scan) + 1):
        vals = [str(c.value).lower() for c in ws[r] if c.value is not None]
        score = sum(any(k in v for v in vals) for k in ("ลำดับ", "เลขที่", "วันที่", "13 หลัก", "ผู้เสียภาษี", "vat", "ภาษี", "สาขา"))
        if score > best_score:
            best, best_score = r, score
    return best if best_score >= 3 else None


class LayoutError(Exception):
    pass


def map_columns(ws, hr, overrides=None):
    headers = {c.column: re.sub(r"\s+", " ", str(c.value)).strip() for c in ws[hr] if c.value is not None}
    low = {col: h.lower() for col, h in headers.items()}
    # ถ้ามีคอลัมน์ "ยอดภาษี" แยกชัดเจน (เช่น PEAK: "ยอด VAT") คอลัมน์ "VAT 7%" คือมูลค่าก่อนภาษี
    # ถ้าไม่มี (เช่น Flow: มูลค่า / VAT 7% / รวม) คอลัมน์ "VAT 7%" คือยอดภาษี
    has_tax_col = any(any(k in h for k in ("ยอด vat", "จำนวนภาษี", "ภาษีมูลค่าเพิ่ม", "จำนวนเงินภาษี")) for h in low.values())
    keys = {f: list(k) for f, k in FIELD_KEYS.items()}
    if not has_tax_col:
        keys["base"] = [k for k in keys["base"] if k != "vat 7%"]
        keys["vat"] = ["vat 7%", "ภาษี 7%"] + keys["vat"]
    used, cmap = set(), {}
    for field, ks in keys.items():
        for k in ks:
            excl = FIELD_EXCLUDE.get(field, [])
            if field == "vat" and not has_tax_col:
                excl = [x for x in excl if x != "vat 7%"]
            hit = [col for col, h in low.items() if k in h and col not in used
                   and not any(x in h for x in excl)]
            if hit:
                cmap[field] = hit[0]
                used.add(hit[0])
                break
    for f, col in (overrides or {}).items():  # --map field=คอลัมน์ (ตัวอักษร เช่น H)
        cmap[f] = openpyxl.utils.column_index_from_string(col) if isinstance(col, str) else col
    return cmap, headers


REQUIRED = ("date", "tin", "base", "vat")


def check_layout(ws, hr, cmap, headers, rows_sample=None):
    missing = [f for f in REQUIRED if f not in cmap]
    if "inv_no" not in cmap and "doc_no" not in cmap:
        missing.append("inv_no")
    if missing:
        found = "; ".join(f"{openpyxl.utils.get_column_letter(c)}={h}" for c, h in headers.items())
        raise LayoutError(
            f"ไม่รู้จักรูปแบบไฟล์ ชีต '{ws.title}' แถว header {hr}: หาคอลัมน์ไม่เจอ {missing}\n"
            f"หัวคอลัมน์ที่พบ: {found}\n"
            "ไม่เดาให้ ระบุคอลัมน์เองด้วย --map เช่น --map base=H --map vat=I --map tin=F --map date=D --map inv_no=C "
            "(ชื่อช่อง: seq inv_no doc_no date vendor tin branch base vat total) หรือแจ้งผู้ใช้ให้ส่งรูปแบบรายงานที่ถูกต้อง")


def tax_period(ws, hr):
    for r in range(1, hr):
        for c in ws[r]:
            if isinstance(c.value, str) and ("งวด" in c.value or "เดือนภาษี" in c.value):
                m = re.search("(" + "|".join(THAI_MONTHS) + r")\s*(?:ปี|พ\.ศ\.|ค\.ศ\.)?\s*(\d{4})", c.value)
                if m:
                    y = int(m.group(2))
                    return dt.date(y - 543 if y > 2400 else y, THAI_MONTHS[m.group(1)], 1)
    return None


def parse_buyer(ws, hr):
    """อ่านข้อมูลผู้ซื้อ (บริษัทที่ตรวจ) จากหัวรายงานเหนือแถว header เช่น 'ชื่อผู้ประกอบการ ... เลขประจำตัวผู้เสียภาษี ...'"""
    text = " ".join(str(c.value) for r in range(1, hr) for c in ws[r] if isinstance(c.value, str))
    text = re.sub(r"\s+", " ", text)
    b = {"name": None, "tin": None, "branch": None, "address": None}
    m = re.search(r"ชื่อผู้ประกอบการ\s*[:：]?\s*(.+?)\s*(?:เลขประจำ|เลขที่ผู้เสียภาษี|เลขผู้เสียภาษี|Tax\s*ID|$)", text)
    if m:
        b["name"] = m.group(1).strip()
    m = re.search(r"(?<!\d)(\d{13})(?!\d)", text.replace("-", ""))
    if m:
        b["tin"] = m.group(1)
    m = re.search(r"ชื่อสถานที่ประกอบการ\s*[:：]?\s*(.+)", text)
    if m:
        addr = m.group(1)
        mb = re.search(r"(?:สำนักงาน/?สาขา(?:เลขที่)?|สาขา(?:ที่|เลขที่)?)\s*[:：]?\s*(สำนักงานใหญ่|\d{1,5})", addr)
        if mb:
            b["branch"] = "00000" if mb.group(1) == "สำนักงานใหญ่" else mb.group(1).zfill(5)
            addr = addr[:mb.start()]
        b["address"] = addr.strip()
    return b


def detect_source(wb, ws, hr, headers):
    names = " ".join(wb.sheetnames).lower()
    h = " ".join(headers.values())
    if "peak" in names or ("ยอด VAT" in h and "VAT 7%" in h):
        return "PEAK"
    if "flow" in names:
        return "FlowAccount"
    return "unknown (assume FlowAccount-style)"


def pick_sheet(wb, name):
    if name is not None:
        return wb[wb.sheetnames[int(name)]] if str(name).isdigit() else wb[name]
    for n in wb.sheetnames:
        if "ซื้อ" in n:
            return wb[n]
    for ws in wb:
        if any(isinstance(c.value, str) and "ภาษีซื้อ" in c.value for r in ws.iter_rows(max_row=5) for c in r):
            return ws
    return wb.worksheets[0]


def load(path, sheet=None, overrides=None):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    ws = pick_sheet(wb_f, sheet)
    try:
        wb_v = openpyxl.load_workbook(path, data_only=True)
        ws_v = wb_v[ws.title]
    except Exception:
        ws_v = None
    hr = find_header(ws)
    if hr is None:
        raise LayoutError(f"หาแถว header ไม่เจอในชีต '{ws.title}' (ต้องมีหัวคอลัมน์ เช่น ลำดับ/เลขที่ใบกำกับ/วันที่/เลขผู้เสียภาษี/VAT) ถ้ามีหลายชีตให้ระบุ --sheet")
    cmap, headers = map_columns(ws, hr, overrides)
    check_layout(ws, hr, cmap, headers)
    info = {
        "file": path, "sheet": ws.title, "header_row": hr,
        "source": detect_source(wb_f, ws, hr, headers),
        "columns": {f: f"{openpyxl.utils.get_column_letter(c)} {headers[c]}" for f, c in cmap.items()},
        "unmapped_headers": [f"{openpyxl.utils.get_column_letter(c)} {h}" for c, h in headers.items() if c not in cmap.values()],
        "tax_period": None,
    }
    tp = tax_period(ws, hr)
    info["tax_period"] = tp.strftime("%Y-%m") if tp else None
    info["buyer"] = parse_buyer(ws, hr)

    rows, total_row = [], None
    for r in range(hr + 1, ws.max_row + 1):
        cells = {f: ws.cell(r, c).value for f, c in cmap.items()}
        first = ws.cell(r, 1).value
        rowtext = " ".join(str(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 20) + 1) if ws.cell(r, c).value is not None)
        if any(w in rowtext for w in TOTAL_ROW_WORDS) and not isinstance(cells.get("seq"), (int, float)) and total_row is None:
            total_row = r
            continue
        if all(v in (None, "") for v in cells.values()):
            continue
        if total_row is not None:
            continue  # rows after total (subtotals etc.)
        vals = {}
        for f, c in cmap.items():
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith("="):
                if f in ("base", "vat"):
                    vals.setdefault("_formula_fields", []).append(f"{f}:{v}")
                cached = ws_v.cell(r, c).value if ws_v is not None else None
                v = cached if cached is not None else eval_formula(ws, v)
                if v is None:
                    v = ("FORMULA", ws.cell(r, c).value)
            vals[f] = v
        vals["_row"] = r
        rows.append(vals)
    totals = {}
    if total_row:
        for f in ("exempt", "zero", "base", "vat", "total"):
            if f in cmap:
                c = cmap[f]
                totals[f] = {"cell": f"{openpyxl.utils.get_column_letter(c)}{total_row}",
                             "raw": ws.cell(total_row, c).value,
                             "cached": ws_v.cell(total_row, c).value if ws_v is not None else None}
    info["total_row"] = total_row
    info["data_rows"] = f"{hr + 1}-{(total_row or ws.max_row + 1) - 1}"
    return info, rows, totals


def eval_formula(ws, formula, depth=0):
    """evaluate simple arithmetic formulas (=H6*7/100, =H6+I6) using cell values; None if unsupported."""
    import ast, operator as op
    if depth > 5:
        return None
    expr = formula.lstrip("=").replace("$", "")
    refs = {}
    for ref in set(re.findall(r"\b([A-Z]{1,3}\d+)\b", expr)):
        v = ws[ref].value
        if isinstance(v, str) and v.startswith("="):
            v = eval_formula(ws, v, depth + 1)
        v = D(v) if v is not None else Decimal(0)
        if v is None:
            return None
        refs[ref] = v
    py = re.sub(r"\b([A-Z]{1,3}\d+)\b", lambda m: f"R['{m.group(1)}']", expr)
    ops = {ast.Add: op.add, ast.Sub: op.sub, ast.Mult: op.mul, ast.Div: op.truediv, ast.USub: op.neg}

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return Decimal(str(n.value))
        if isinstance(n, ast.BinOp) and type(n.op) in ops:
            return ops[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, ast.UnaryOp) and type(n.op) in ops:
            return ops[type(n.op)](ev(n.operand))
        if isinstance(n, ast.Subscript) and isinstance(n.value, ast.Name) and n.value.id == "R":
            return refs[n.slice.value]
        raise ValueError
    try:
        return ev(ast.parse(py, mode="eval"))
    except Exception:
        return None


def num(v):
    if isinstance(v, tuple):  # uncomputed formula
        return None
    return D(v)


def _norm_name(x):
    x = re.sub(r"\(.*?\)", "", x or "")
    x = re.sub(r"บริษัท|จำกัด|\(มหาชน\)|หจก\.?|ห้างหุ้นส่วน|\s+", "", x)
    return x.lower()


def buyer_diffs(buyer, rec):
    """เทียบผู้ซื้อในใบกำกับ (คอลัมน์ buyer_name,buyer_tin,buyer_branch,buyer_address ใน CSV) กับบริษัทในหัวรายงาน"""
    out = []
    if rec.get("buyer_tin") and buyer.get("tin") and digits(rec["buyer_tin"]) != buyer["tin"]:
        out.append(f"TIN ผู้ซื้อในใบ {digits(rec['buyer_tin'])} ≠ บริษัท {buyer['tin']}")
    if rec.get("buyer_name") and buyer.get("name"):
        a, b = _norm_name(rec["buyer_name"]), _norm_name(buyer["name"])
        if a and b and a not in b and b not in a:
            out.append(f"ชื่อผู้ซื้อในใบ '{rec['buyer_name']}' ≠ '{buyer['name']}'")
    if rec.get("buyer_branch") and buyer.get("branch"):
        rb = "00000" if re.search("ใหญ่", rec["buyer_branch"]) and not digits(rec["buyer_branch"]) else digits(rec["buyer_branch"]).zfill(5)
        if rb != buyer["branch"]:
            out.append(f"สาขาผู้ซื้อในใบ {rb} ≠ {buyer['branch']}")
    if rec.get("buyer_address") and buyer.get("address"):
        h1 = re.search(r"\d+(?:/\d+)?", rec["buyer_address"]); h2 = re.search(r"\d+(?:/\d+)?", buyer["address"])
        if h1 and h2 and h1.group(0) != h2.group(0):
            out.append(f"เลขที่ที่อยู่ผู้ซื้อในใบ {h1.group(0)} ≠ {h2.group(0)}")
    return out


ELEMENTS = {"title": "ชื่อ 'ใบกำกับภาษี'", "seller_name": "ชื่อผู้ขาย", "seller_addr": "ที่อยู่ผู้ขาย", "seller_tin": "เลขผู้เสียภาษีผู้ขาย",
            "branch": "สาขาผู้ขาย", "buyer_name": "ชื่อผู้ซื้อ", "buyer_addr": "ที่อยู่ผู้ซื้อ", "buyer_tin": "เลขผู้เสียภาษีผู้ซื้อ",
            "number": "เลขที่ใบกำกับ", "date": "วันที่", "items": "รายการสินค้า/บริการ", "qty_price": "จำนวน/ราคา",
            "vat_separate": "VAT แยกต่างหาก", "signature": "ลายมือชื่อ (ถ้าจำเป็น)"}


def invoice_self_checks(rec, rate, tol):
    """ตรวจตัวเลขที่พิมพ์บนใบกำกับ + องค์ประกอบ ม.86/4 + ความเสี่ยงมัดจำ/แบ่งงวด
    คอลัมน์ CSV (ไม่บังคับ): printed_subtotal, printed_vat, printed_total, uncertain, elements, partial, ref
      uncertain = ช่องที่อ่านไม่แน่ใจ คั่น ; เช่น  vat;total   (ช่องอื่นถือว่า 'อ่านตรง ๆ')
      elements  = key:สถานะ คั่น ; สถานะ ok|wrong|unreadable|missing เช่น  title:ok;buyer_tin:wrong;signature:unreadable
      partial   = Y/มัดจำ/งวด ถ้าใบเป็นมัดจำหรือเรียกเก็บบางส่วน ; ref = เลขที่ใบเสนอราคา/PO/สัญญา ที่อ้างอิง
    ผลต่างทุกบาท ทุกสตางค์ (แม้ 0.01) ออกเป็น finding เสมอ ห้ามเดาว่าอ่านผิด"""
    out = []
    base, vat = D(rec.get("base")), D(rec.get("vat"))
    ps, pv, pt = D(rec.get("printed_subtotal")), D(rec.get("printed_vat")), D(rec.get("printed_total"))
    pvat = pv if pv is not None else vat
    pbase = ps if ps is not None else base
    if pbase is not None and pvat is not None:
        exp = r2(pbase * rate)
        d = r2(pvat - exp)
        if abs(d) >= tol:
            out.append(("INV_VAT_DIFF", "high" if abs(d) > Decimal("1") else "medium",
                        f"VAT ที่พิมพ์ในใบ {pvat} แต่ 7% ของฐาน {pbase} = {exp} (ต่าง {d})"))
    if pbase is not None and pvat is not None and pt is not None:
        d = r2(pbase + pvat - pt)
        if d != 0:
            out.append(("INV_SUM_DIFF", "high" if abs(d) > Decimal("1") else "medium",
                        f"ฐาน {pbase} + VAT {pvat} = {r2(pbase + pvat)} แต่ยอดรวมในใบ {pt} (ต่าง {r2(pt - pbase - pvat)}) — ใบที่พิมพ์ตัวเลขเอง ไม่ใช่ความผิดการอ่าน ให้ผู้ใช้ยืนยันกับผู้ขาย"))
    if pt is not None and pvat is not None and ps is None and base is not None:
        implied = r2(pt - base)
        if r2(implied - pvat) != 0:
            out.append(("INV_SUM_DIFF", "medium", f"ยอดรวมใบ {pt} − ฐาน {base} = VAT {implied} ไม่ตรงกับ VAT ที่พิมพ์ {pvat}"))
    unc = [x.strip() for x in (rec.get("uncertain") or "").replace(",", ";").split(";") if x.strip()]
    if unc:
        out.append(("UNCERTAIN", "medium", "อ่านไม่แน่ใจ (ต้องซูมยืนยันหรือถามผู้ใช้): " + ", ".join(unc)))
    for part in (rec.get("elements") or "").split(";"):
        if ":" not in part:
            continue
        k, st = [x.strip() for x in part.split(":", 1)]
        if st.lower() in ("wrong", "unreadable", "missing"):
            th = {"wrong": "ผิด", "unreadable": "อ่านไม่ออก", "missing": "ไม่มี"}[st.lower()]
            lvl = "high" if st.lower() in ("wrong", "missing") and k in ("title", "seller_tin", "buyer_tin", "number", "date", "vat_separate") else "medium"
            out.append(("ELEMENT", lvl, f"ม.86/4 {ELEMENTS.get(k, k)}: {th}"))
    if (rec.get("partial") or "").strip():
        out.append(("PARTIAL_BILLING", "medium", f"ใบมัดจำ/เรียกเก็บบางส่วน ({rec['partial']}" + (f", อ้างอิง {rec['ref']}" if rec.get("ref") else "") + ") เสี่ยงเคลมซ้ำกับใบงวดอื่น/ใบเต็ม — ตรวจว่ายอดทุกงวดรวมกันไม่เกินมูลค่างานและไม่ได้ลงซ้ำ"))
    return out


def audit(path, sheet=None, prev=(), pdf_values=None, tol=Decimal("0.01"), rate=Decimal("0.07"), period=None, first=None, overrides=None, buyer=None, force=False):
    info, rows, totals = load(path, sheet, overrides)
    for k, v in (buyer or {}).items():
        if v:
            info["buyer"][k] = v
    if first:
        rows = rows[:first]
        totals = {}  # ทดสอบบางส่วน: ไม่เทียบยอดรวมท้ายรายงาน
    if period:
        info["tax_period"] = period
    if not info["tax_period"]:
        info["warning"] = "ไม่พบเดือนภาษีในหัวรายงาน ใส่ --period YYYY-MM เพื่อตรวจ ม.82/3"
    tp = dt.date.fromisoformat(info["tax_period"] + "-01") if info["tax_period"] else None
    issues = []
    ratios = [num(r.get("vat")) / num(r.get("base")) for r in rows
              if num(r.get("base")) and num(r.get("vat")) is not None and num(r.get("base")) != 0]
    if ratios:
        good = sum(1 for x in ratios if abs(x - rate) < Decimal("0.005"))
        swapped = sum(1 for x in ratios if x and abs(1 / x - rate) < Decimal("0.5") and abs(x - rate) >= Decimal("0.005") and abs(x * rate - rate) < Decimal("0.005"))
        if good / len(ratios) < 0.6 and not force:
            hint = " (ดูเหมือนคอลัมน์มูลค่าและ VAT สลับกัน)" if sum(1 for x in ratios if x > 5) > len(ratios) * 0.6 else ""
            raise LayoutError(f"จับคู่คอลัมน์มูลค่า/VAT ไม่น่าเชื่อถือ: มีเพียง {good}/{len(ratios)} แถวที่ VAT≈7% ของมูลค่า{hint}\n"
                              f"ที่จับคู่ได้: {info['columns']}\nระบุเองด้วย --map base=<คอลัมน์> --map vat=<คอลัมน์> หรือถ้าผู้ใช้ยืนยันว่าถูกต้อง (มี VAT อัตราอื่น/ยกเว้นเยอะ) ใส่ --force")
    sums = {k: Decimal(0) for k in ("exempt", "zero", "base", "vat", "total")}
    seqs, seen, content = [], {}, {}
    out_rows = []

    def flag(row, level, code, msg):
        issues.append({"row": row["_row"], "seq": row.get("seq"), "inv_no": row.get("inv_no"), "level": level, "code": code, "msg": msg})

    for row in rows:
        status = str(row.get("status") or "")
        if "ยกเลิก" in status or "void" in status.lower():
            flag(row, "info", "CANCELLED", f"สถานะ '{status}' ไม่นับรวมยอด")
            continue
        base, vat = num(row.get("base")), num(row.get("vat"))
        total = row.get("total")
        if isinstance(total, tuple):
            total = base + vat if base is not None and vat is not None else None
        else:
            total = num(total)
        for k, v in (("exempt", num(row.get("exempt"))), ("zero", num(row.get("zero"))), ("base", base), ("vat", vat), ("total", total)):
            if v is not None:
                sums[k] += v

        if row.get("_formula_fields"):
            flag(row, "medium", "AMOUNT_IS_FORMULA", f"ยอดเป็นสูตร ไม่ใช่ตัวเลขจากใบกำกับ ({'; '.join(row['_formula_fields'])}) ต้องเทียบกับใบจริง")
        if "doc_no" in row and not row.get("doc_no"):
            flag(row, "low", "DOC_NO_MISSING", "ไม่มีเลขที่เอกสารในระบบ (อาจเพิ่มแถวเองนอกระบบ)")
        # sequence
        s = row.get("seq")
        if isinstance(s, (int, float)) or (isinstance(s, str) and s.strip().isdigit()):
            seqs.append(int(float(s)))
        # tin / branch
        tin = norm_tin(row.get("tin"))
        if not tin:
            flag(row, "high", "TIN_MISSING", "ไม่มีเลขผู้เสียภาษีผู้ขาย")
        elif not tin_valid(tin):
            flag(row, "high", "TIN_CHECKSUM", f"เลขผู้เสียภาษี {tin} checksum ไม่ผ่าน")
        braw = str(row.get("branch") or "").strip()
        br = "00000" if re.search(r"สำนักงานใหญ่|head", braw, re.I) and not digits(braw) else digits(braw)
        if br and len(br) < 5 and braw.replace(" ", "").startswith(("สาขา", "สาขาที่")) is False and len(br) < 5:
            br = br.zfill(5)
        if "branch" in row and not br:
            flag(row, "medium", "BRANCH_MISSING", "ช่องสาขาว่าง ต้องเทียบกับใบกำกับ")
        elif br and len(br) != 5:
            flag(row, "low", "BRANCH_FORMAT", f"สาขา '{braw}' ไม่ใช่ 5 หลัก")
        # vat math
        if base is not None and vat is not None:
            exp = r2(base * rate)
            diff = r2(vat - exp)
            if abs(diff) > tol:
                flag(row, "medium", "VAT_DIFF", f"VAT {vat} ควรเป็น {exp} (ต่าง {diff} บาท)")
        elif base is None or vat is None:
            flag(row, "medium", "AMOUNT_MISSING", "ไม่มีมูลค่าหรือ VAT")
        if total is not None and base is not None and vat is not None:
            extra = (num(row.get("exempt")) or 0) + (num(row.get("zero")) or 0)
            d2 = r2(total - (base + vat + extra))
            if abs(d2) > tol:
                flag(row, "medium", "TOTAL_DIFF", f"รวม {total} ≠ มูลค่า+VAT {base + vat + extra} (ต่าง {d2})")
        # date
        d, dflag = parse_date(row.get("date"))
        if dflag == "excel_converted":
            alt = None
            if d and d.day <= 12:
                try:
                    alt = dt.date(d.year, d.day, d.month)
                except ValueError:
                    pass
            flag(row, "medium" if (alt and alt != d) else "low", "DATE_CONVERTED", f"เซลล์วันที่ถูก Excel แปลงเป็น {d:%d/%m/%Y}" + (f" อาจเป็น {alt:%d/%m/%Y} ถ้าวัน/เดือนสลับ" if alt and alt != d else "") + " ยืนยันกับใบกำกับ")
        elif dflag in ("missing", "invalid"):
            flag(row, "high", "DATE_BAD", f"วันที่ '{row.get('date')}' อ่านไม่ได้")
        if d and tp:
            md = month_diff(d, tp)
            if md < 0:
                flag(row, "high", "DATE_FUTURE", f"ใบลงวันที่ {d:%d/%m/%Y} หลังเดือนภาษี")
            elif md > 6:
                flag(row, "high", "OVER_6_MONTHS", f"ใบลงวันที่ {d:%d/%m/%Y} เกิน 6 เดือน (ม.82/3)")
            elif md >= 1:
                flag(row, "info", "PRIOR_MONTH", f"ใบเดือนก่อน ({md} เดือน) ต้องไม่เคยเคลม และต้องอยู่ในเกณฑ์ ม.82/3")
        # duplicates
        inv = str(row.get("inv_no") or row.get("doc_no") or "").strip()
        key = (inv.upper().replace(" ", ""), tin)
        if inv:
            if key in seen:
                flag(row, "high", "DUP_INVOICE", f"เลขที่ใบกำกับ {inv} ผู้ขาย {tin} ซ้ำกับแถว {seen[key]}")
            else:
                seen[key] = row["_row"]
        if base is not None:
            content.setdefault((tin, str(d), str(base), str(vat)), []).append((row["_row"], inv))
        out_rows.append({"row": row["_row"], "seq": s, "inv_no": inv, "doc_no": row.get("doc_no"), "date": d.isoformat() if d else None,
                         "vendor": row.get("vendor"), "tin": tin, "branch": br, "base": base, "vat": vat, "total": total})

    # same vendor/date/amount but different invoice numbers: one line per group (often legit, e.g. top-ups)
    for (tin_, d_, b_, v_), lst in content.items():
        if len({i for _, i in lst}) > 1:
            issues.append({"row": lst[0][0], "level": "low", "code": "SAME_CONTENT",
                           "msg": f"{len(lst)} ใบ ผู้ขาย {tin_} วันที่ {d_} มูลค่า {b_} VAT {v_} เหมือนกันแต่ต่างเลขที่ แถว {[r for r, _ in lst]} ตรวจกับ PDF ว่าไม่ใช่ใบเดียวกันบันทึกซ้ำ"})

    # sequence gaps / dups
    if seqs:
        ss = sorted(seqs)
        missing = sorted(set(range(ss[0], ss[-1] + 1)) - set(ss))
        dupseq = sorted({x for x in ss if ss.count(x) > 1})
        if missing:
            issues.append({"row": None, "level": "medium", "code": "SEQ_GAP", "msg": f"ลำดับที่ขาด: {missing[:50]}"})
        if dupseq:
            issues.append({"row": None, "level": "medium", "code": "SEQ_DUP", "msg": f"ลำดับที่ซ้ำ: {dupseq[:50]}"})

    # report totals
    for k, t in totals.items():
        raw, cached = t["raw"], t["cached"]
        actual = r2(sums[k])
        if isinstance(raw, str) and raw.startswith("="):
            m = re.fullmatch(r"=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)", raw.replace(" ", "").upper())
            first, last = rows[0]["_row"] if rows else None, rows[-1]["_row"] if rows else None
            if not m:
                issues.append({"row": None, "level": "medium", "code": "TOTAL_FORMULA", "msg": f"{t['cell']} สูตรไม่ใช่ SUM ช่วงเดียว: {raw}"})
            elif int(m.group(2)) != first or int(m.group(4)) != last:
                issues.append({"row": None, "level": "high", "code": "TOTAL_RANGE", "msg": f"{t['cell']} {raw} ไม่ครอบแถวข้อมูล {first}-{last}"})
            shown = D(cached)
        else:
            shown = D(raw)
            if shown is not None:
                issues.append({"row": None, "level": "medium", "code": "TOTAL_HARDCODED", "msg": f"{t['cell']} เป็นตัวเลขพิมพ์ค้าง ไม่ใช่สูตร"})
        if shown is not None and abs(r2(shown) - actual) > tol:
            issues.append({"row": None, "level": "high", "code": "TOTAL_MISMATCH", "msg": f"{t['cell']} แสดง {shown} แต่ผลรวมจริง {actual}"})

    # cross-month duplicates
    prev_hits = []
    for p in prev:
        pinfo, prows, _ = load(p, sheet, overrides)
        pkeys = {(str(r.get("inv_no") or r.get("doc_no") or "").strip().upper().replace(" ", ""), norm_tin(r.get("tin"))): r["_row"] for r in prows}
        for orow in out_rows:
            k = (orow["inv_no"].upper().replace(" ", ""), orow["tin"])
            if k in pkeys:
                prev_hits.append({"row": orow["row"], "inv_no": orow["inv_no"], "tin": orow["tin"], "prev_file": p, "prev_row": pkeys[k]})
                issues.append({"row": orow["row"], "inv_no": orow["inv_no"], "level": "high", "code": "DUP_PREV_MONTH", "msg": f"เคยอยู่ในรายงาน {p} แถว {pkeys[k]} (เครดิตซ้ำ ม.82/3)"})

    # compare with PDF values
    pdf_cmp = []
    if pdf_values:
        import csv
        by_key = {(o["inv_no"].upper().replace(" ", ""), o["tin"]): o for o in out_rows}
        by_inv = {}
        for o in out_rows:
            by_inv.setdefault(o["inv_no"].upper().replace(" ", ""), []).append(o)
        with open(pdf_values, encoding="utf-8-sig") as f:
            for rec in csv.DictReader(f):
                inv = (rec.get("invoice_no") or "").strip().upper().replace(" ", "")
                tin = norm_tin(rec.get("tin"))
                o = by_key.get((inv, tin)) or (by_inv.get(inv, [None])[0] if len(by_inv.get(inv, [])) == 1 else None)
                res = {"invoice_no": rec.get("invoice_no"), "page": rec.get("page"), "report_row": o["row"] if o else None, "diffs": []}
                if not o:
                    res["diffs"].append("ไม่พบในรายงาน")
                else:
                    if tin and tin != o["tin"]:
                        res["diffs"].append(f"TIN ใบ {tin} รายงาน {o['tin']}")
                    if tin and not tin_valid(tin):
                        res["diffs"].append(f"TIN ในใบ {tin} checksum ไม่ผ่าน")
                    pd_, _ = parse_date(rec.get("date"))
                    if pd_ and o["date"] and pd_.isoformat() != o["date"]:
                        res["diffs"].append(f"วันที่ใบ {pd_} รายงาน {o['date']}")
                    for fld in ("base", "vat"):
                        pv = D(rec.get(fld))
                        if pv is not None and o[fld] is not None and r2(pv - o[fld]) != 0:
                            res["diffs"].append(f"{fld} ใบ {pv} รายงาน {o[fld]} ต่าง {r2(o[fld] - pv)}")
                    if rec.get("branch") and digits(rec["branch"]).zfill(5) != (o["branch"] or "").zfill(5):
                        res["diffs"].append(f"สาขาใบ {rec['branch']} รายงาน {o['branch']}")
                bd = buyer_diffs(info.get("buyer") or {}, rec)
                res["diffs"] += bd
                # --- ตรวจในตัวใบกำกับเอง (ค่าที่พิมพ์บนใบ) ---
                inv_issues = invoice_self_checks(rec, rate, tol)
                for code, lvl, msg in inv_issues:
                    res["diffs"].append(msg)
                    issues.append({"row": o["row"] if o else None, "inv_no": rec.get("invoice_no"), "level": lvl, "code": code, "msg": msg})
                pdf_cmp.append(res)
        found = {(r["invoice_no"] or "").strip().upper().replace(" ", "") for r in pdf_cmp}
        for o in out_rows:
            if o["inv_no"].upper().replace(" ", "") not in found:
                issues.append({"row": o["row"], "inv_no": o["inv_no"], "level": "high", "code": "NO_PDF", "msg": "ไม่พบใบนี้ในค่าที่อ่านจาก PDF"})

    summary = {**info, "rows_counted": len(out_rows),
               "sum": {k: str(r2(v)) for k, v in sums.items() if v},
               "issue_counts": {}}
    for i in issues:
        summary["issue_counts"][i["code"]] = summary["issue_counts"].get(i["code"], 0) + 1
    return summary, issues, out_rows, prev_hits, pdf_cmp


def write_xlsx(path, summary, issues, out_rows, prev_hits, pdf_cmp):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "สรุปสคริปต์"
    for k, v in summary.items():
        ws.append([k, json.dumps(v, ensure_ascii=False, default=str) if isinstance(v, (dict, list)) else v])
    def sheet(name, recs):
        s = wb.create_sheet(name)
        if not recs:
            s.append(["(ไม่มี)"])
            return
        cols = list(recs[0].keys())
        s.append(cols)
        for r in recs:
            s.append([float(v) if isinstance(v, Decimal) else (json.dumps(v, ensure_ascii=False) if isinstance(v, list) else v) for v in (r.get(c) for c in cols)])
    sheet("ประเด็น", issues)
    sheet("ข้อมูลที่อ่านได้", out_rows)
    sheet("ซ้ำข้ามเดือน", prev_hits)
    sheet("เทียบ PDF", pdf_cmp)
    wb.save(path)


ISSUE_CELLS = {  # โค้ด issue -> ช่องในรายงานที่ต้องไฮไลต์
    "VAT_DIFF": ["vat"], "TOTAL_DIFF": ["total"], "AMOUNT_MISSING": ["base", "vat"], "AMOUNT_IS_FORMULA": ["vat"],
    "TIN_MISSING": ["tin"], "TIN_CHECKSUM": ["tin"], "BRANCH_MISSING": ["branch"], "BRANCH_FORMAT": ["branch"],
    "DATE_CONVERTED": ["date"], "DATE_BAD": ["date"], "DATE_FUTURE": ["date"], "OVER_6_MONTHS": ["date"],
    "DUP_INVOICE": ["inv_no"], "NO_PDF": ["inv_no"], "SAME_CONTENT": ["inv_no"], "DUP_PREV_MONTH": ["inv_no"],
    "DOC_NO_MISSING": [], "INV_VAT_DIFF": ["vat"], "INV_SUM_DIFF": ["total"], "PARTIAL_BILLING": ["inv_no"], "UNCERTAIN": [], "ELEMENT": [],
}
SHORT = {  # ข้อความสั้นสำหรับประเด็นที่สคริปต์จับได้เอง
    "VAT_DIFF": "VAT ไม่เท่า 7% ของมูลค่า", "TOTAL_DIFF": "ยอดรวมไม่เท่ามูลค่า+VAT", "AMOUNT_MISSING": "ไม่มีมูลค่าหรือ VAT",
    "AMOUNT_IS_FORMULA": "ยอด VAT เป็นสูตร ไม่ใช่ตัวเลขจากใบ", "TIN_MISSING": "ไม่มีเลขผู้เสียภาษี", "TIN_CHECKSUM": "เลขผู้เสียภาษีผิด",
    "BRANCH_MISSING": "สาขาว่าง", "BRANCH_FORMAT": "สาขาไม่ใช่ 5 หลัก", "DATE_CONVERTED": "Excel แปลงวันที่ วัน/เดือนอาจสลับ",
    "DATE_BAD": "วันที่อ่านไม่ได้", "DATE_FUTURE": "วันที่หลังเดือนภาษี", "OVER_6_MONTHS": "เกิน 6 เดือน (ม.82/3)",
    "DUP_INVOICE": "เลขที่ซ้ำ", "NO_PDF": "ไม่พบใบใน PDF", "SAME_CONTENT": "ยอด/วันที่/ผู้ขายซ้ำกับใบอื่น",
    "DUP_PREV_MONTH": "เคยอยู่ในรายงานเดือนก่อน", "INV_VAT_DIFF": "VAT บนใบไม่เท่า 7% ของฐาน", "INV_SUM_DIFF": "ฐาน+VAT ไม่เท่ายอดรวมบนใบ",
    "PARTIAL_BILLING": "ใบมัดจำ/แบ่งงวด เสี่ยงเคลมซ้ำ", "UNCERTAIN": "มีช่องที่อ่านไม่แน่ใจ", "ELEMENT": "องค์ประกอบ ม.86/4 บกพร่อง",
}


def annotate(path, sheet, out_path, issues, out_rows, notes_csv=None, first=None, overrides=None):
    """ทำสำเนาไฟล์ต้นฉบับ เพิ่มคอลัมน์ "ผลตรวจ" + "หมายเหตุผู้ตรวจ" (สั้น: ถูก/ผิด/ต้องตรวจ)
    ไฮไลต์ #FFF2CC เฉพาะเซลล์ที่มีปัญหา ไม่แก้ค่า/สูตร/ยอดรวมเดิม

    notes CSV: invoice_no,status,ok,wrong,check,cells
      ok/wrong/check = ข้อความสั้น ๆ ; cells = ช่องที่ต้องไฮไลต์คั่นด้วย , หรือ ; เช่น vat,tin
      (ชื่อช่อง: date inv_no vendor tin branch base vat total) ; ใช้ remark แทนได้ถ้าต้องการข้อความเอง"""
    import csv
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(path)  # keep formulas
    ws = pick_sheet(wb, sheet)
    hr = find_header(ws)
    cmap, _ = map_columns(ws, hr, overrides)
    last = max(c.column for r in ws.iter_rows(min_row=1, max_row=ws.max_row) for c in r if c.value is not None)
    c_status, c_note = last + 2, last + 3  # เว้น 1 คอลัมน์จากข้อมูลเดิม
    fill = PatternFill("solid", fgColor="FFF2CC")
    for col, title in ((c_status, "ผลตรวจ"), (c_note, "หมายเหตุผู้ตรวจ")):
        cell = ws.cell(hr, col, title)
        cell.font = Font(bold=True)
        src = ws.cell(hr, last)
        cell.fill = src.fill.copy(); cell.border = src.border.copy()
    ws.column_dimensions[get_column_letter(c_status)].width = 14
    ws.column_dimensions[get_column_letter(c_note)].width = 70
    manual = {}
    if notes_csv:
        with open(notes_csv, encoding="utf-8-sig") as f:
            for rec in csv.DictReader(f):
                manual[(rec.get("invoice_no") or "").strip().upper().replace(" ", "")] = rec
    auto = {}
    for i in issues:
        if i.get("row") and i["code"] in SHORT:
            auto.setdefault(i["row"], []).append(i["code"])
    for o in out_rows:
        r = o["row"]
        rec = manual.get(o["inv_no"].upper().replace(" ", ""), {})
        wrong = [rec["wrong"]] if rec.get("wrong") else []
        wrong += [SHORT[c] for c in auto.get(r, []) if SHORT[c] not in " ".join(wrong)]
        if rec.get("remark"):
            text = rec["remark"]
        else:
            segs = []
            if rec.get("ok"): segs.append("ถูก: " + rec["ok"])
            if wrong: segs.append("ผิด: " + "; ".join(wrong))
            if rec.get("check"): segs.append("ตรวจ: " + rec["check"])
            text = " | ".join(segs)
        if rec.get("status"):
            ws.cell(r, c_status, rec["status"])
        if text:
            ws.cell(r, c_note, text).alignment = Alignment(wrap_text=True, vertical="top")
        fields = [x.strip() for x in re.split(r"[,;]", rec.get("cells") or "") if x.strip()]
        for c in auto.get(r, []):
            fields += ISSUE_CELLS.get(c, [])
        for f in dict.fromkeys(fields):
            if f in cmap:
                ws.cell(r, cmap[f]).fill = fill
    missing = [k for k in manual if k not in {o["inv_no"].upper().replace(" ", "") for o in out_rows}]
    if missing:
        ms = wb.create_sheet("ใบที่ไม่อยู่ในรายงาน")
        ms.append(["เลขที่ใบกำกับ", "ผลตรวจ", "หมายเหตุ"])
        for k in missing:
            m = manual[k]
            ms.append([m.get("invoice_no"), m.get("status"), m.get("remark") or m.get("wrong") or m.get("check")])
    wb.save(out_path)


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "tin":
        for t in sys.argv[2:]:
            print(t, "valid" if tin_valid(t) else "INVALID")
        return
    if len(sys.argv) > 1 and sys.argv[1] == "vat":
        b, v = D(sys.argv[2]), D(sys.argv[3])
        out = {"vat_expected": str(r2(b * Decimal("0.07"))), "vat_diff": str(r2(v - r2(b * Decimal("0.07"))))}
        if len(sys.argv) > 4:
            out["total_diff"] = str(r2(D(sys.argv[4]) - b - v))
        print(out)
        return
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("path")
    p.add_argument("--sheet")
    p.add_argument("--prev", action="append", default=[], help="รายงานเดือนก่อน (ใส่ได้หลายไฟล์)")
    p.add_argument("--pdf-values", help="CSV ค่าที่อ่านจาก PDF")
    p.add_argument("--out", help="บันทึกผลเป็น xlsx")
    p.add_argument("--period", help="เดือนภาษี YYYY-MM (ถ้าหัวรายงานไม่มี)")
    p.add_argument("--annotate-out", help="บันทึกสำเนาไฟล์ต้นฉบับพร้อมคอลัมน์ผลตรวจ/หมายเหตุผู้ตรวจ + ไฮไลต์แถวมีประเด็น (ไม่แก้ค่าเดิม)")
    p.add_argument("--notes", help="CSV ผลตรวจที่ AI ตัดสิน: invoice_no,status,remark ใช้คู่กับ --annotate-out")
    p.add_argument("--map", action="append", default=[], metavar="ช่อง=คอลัมน์", help="บังคับจับคู่คอลัมน์เอง เช่น --map base=H --map vat=I")
    p.add_argument("--buyer-name"); p.add_argument("--buyer-tin"); p.add_argument("--buyer-address"); p.add_argument("--buyer-branch", help="เช่น 00000 หรือ 'สำนักงานใหญ่' (ใช้เมื่อหัวรายงานไม่มีข้อมูลผู้ซื้อ)")
    p.add_argument("--force", action="store_true", help="ข้ามการเตือนว่าจับคู่คอลัมน์มูลค่า/VAT น่าสงสัย (หลังผู้ใช้ยืนยันแล้ว)")
    p.add_argument("--first", type=int, help="ตรวจเฉพาะ N แถวแรก (ทดสอบ/ตรวจบางส่วน; ข้ามการเทียบยอดรวมท้ายรายงาน)")
    p.add_argument("--json", action="store_true")
    a = p.parse_args()
    overrides = dict(m.split("=", 1) for m in a.map)
    buyer = {"name": a.buyer_name, "tin": digits(a.buyer_tin) or None, "address": a.buyer_address,
             "branch": ("00000" if a.buyer_branch and "ใหญ่" in a.buyer_branch else (digits(a.buyer_branch).zfill(5) if a.buyer_branch else None))}
    try:
        summary, issues, out_rows, prev_hits, pdf_cmp = audit(a.path, a.sheet, a.prev, a.pdf_values, period=a.period, first=a.first, overrides=overrides, buyer=buyer, force=a.force)
    except LayoutError as e:
        print("LAYOUT_ERROR:", e, file=sys.stderr)
        sys.exit(2)
    if a.json:
        print(json.dumps({"summary": summary, "issues": issues, "pdf_compare": pdf_cmp}, ensure_ascii=False, default=str, indent=1))
    else:
        print(json.dumps(summary, ensure_ascii=False, default=str, indent=1))
        for i in issues:
            print(f"[{i['level']}] {i['code']} row={i.get('row')} {i.get('inv_no') or ''} {i['msg']}")
        for r in pdf_cmp:
            if r["diffs"]:
                print("[PDF]", r["invoice_no"], r["diffs"])
    if a.annotate_out:
        annotate(a.path, a.sheet, a.annotate_out, issues, out_rows, a.notes, overrides=overrides)
        print("saved", a.annotate_out)
    if a.out:
        write_xlsx(a.out, summary, issues, out_rows, prev_hits, pdf_cmp)
        print("saved", a.out)


if __name__ == "__main__":
    main()
