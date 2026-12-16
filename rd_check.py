#!/usr/bin/env python3
"""ตรวจเลขผู้เสียภาษีผู้ขายกับกรมสรรพากร (ขั้นตอนเสริม ไม่บังคับ)

ใช้บริการสาธารณะ "ตรวจสอบผู้ประกอบการจดทะเบียนภาษีมูลค่าเพิ่ม" ของกรมสรรพากร (SOAP, ไม่ต้องล็อกอิน/แคปช่า)
  rdws.rd.go.th/serviceRD3/vatserviceRD3.asmx  (ต้องเปิดให้เครื่องที่รันออกเน็ตไปโฮสต์นี้ได้)

หลักสำคัญ:
  - **ค้นไม่สำเร็จ (เน็ตไม่ถึง, timeout, เซิร์ฟเวอร์ผิดพลาด) = LOOKUP_FAILED ห้ามรายงานว่าเลขผิดเด็ดขาด**
  - NOT_FOUND จะออกเฉพาะเมื่อบริการตอบกลับปกติว่าไม่พบ และต้องให้คนยืนยันซ้ำที่เว็บกรมสรรพากรก่อนสรุป
    (บริการนี้ครอบคลุมผู้จดทะเบียน VAT เท่านั้น ไม่พบ = ไม่ใช่ผู้จด VAT หรือเลขผิด ต้องดูใบกำกับประกอบ)
  - แคชผลใน JSON (ค่าเริ่มต้น rd_cache.json) เฉพาะผลที่ตอบสำเร็จ ไม่แคชความล้มเหลว
  - ถ้าใช้ไม่ได้เลย จะสร้างรายการ "ผู้ขายที่ต้องไปตรวจมือ" ให้แทน (--manual-list)

ใช้:
  python rd_check.py report.xlsx [--sheet ชื่อชีต] [--names names.csv] [--out rd_result.xlsx] [--manual-list list.csv]
  python rd_check.py tin 0107537001757
names.csv (ไม่บังคับ): tin,name_on_invoice  เพื่อเทียบชื่อบนใบกับชื่อจดทะเบียน
"""
import argparse, csv, json, os, re, sys, time, unicodedata
import urllib.request, urllib.error
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
URL = "https://rdws.rd.go.th/serviceRD3/vatserviceRD3.asmx"
NS = "https://rdws.rd.go.th/serviceRD3/vatserviceRD3"
ENV = ('<?xml version="1.0" encoding="utf-8"?><soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
       'xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"><soap:Body>'
       '<Service xmlns="%s"><username>anonymous</username><password>anonymous</password><TIN>%s</TIN><Name></Name>'
       '<ProvinceCode>0</ProvinceCode><BranchNumber>0</BranchNumber><AmphurCode>0</AmphurCode></Service></soap:Body></soap:Envelope>')


def _txt(root, tag):
    for e in root.iter():
        if e.tag.split("}")[-1] == tag:
            v = e.find("./*[last()]") if False else e
            for c in e:
                if c.tag.split("}")[-1] == "anyType" and c.text:
                    return c.text.strip()
            if e.text and e.text.strip():
                return e.text.strip()
    return ""


def parse_response(xml_text):
    """คืน dict: found, name, branch, msg  (ไม่ตัดสินความถูกต้องเอง)"""
    root = ET.fromstring(xml_text)
    def field(tag):
        for e in root.iter():
            if e.tag.split("}")[-1] == tag:
                vals = [c.text.strip() for c in e if c.text and c.text.strip()]
                if vals:
                    return vals[0]
                if e.text and e.text.strip():
                    return e.text.strip()
        return ""
    err = field("vmsgerr")
    name = " ".join(x for x in (field("vtitleName"), field("vName"), field("vSurname")) if x).strip()
    return {"found": bool(name) and not err, "name": name, "branch": field("vBranchNumber") or field("vBranchName"),
            "address_province": field("vProvince"), "first_date": field("vBusinessFirstDate"), "msg": err}


def lookup(tin, timeout=20, retries=2):
    last = ""
    for i in range(retries + 1):
        try:
            req = urllib.request.Request(URL, data=(ENV % (NS, tin)).encode("utf-8"), headers={
                "Content-Type": "text/xml; charset=utf-8", "SOAPAction": f'"{NS}/Service"', "User-Agent": "tax-report-audit/1.0"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                body = r.read().decode("utf-8", "replace")
            res = parse_response(body)
            res["status"] = "FOUND" if res["found"] else "NOT_FOUND"
            return res
        except (urllib.error.URLError, OSError, ET.ParseError, ValueError) as e:
            last = f"{type(e).__name__}: {e}"
            time.sleep(1.5 * (i + 1))
    return {"status": "LOOKUP_FAILED", "msg": last}


def norm(x):
    x = unicodedata.normalize("NFKC", x or "").lower()
    for w in ("บริษัท", "จำกัด", "มหาชน", "(มหาชน)", "ห้างหุ้นส่วน", "co.,ltd.", "co.,ltd", "co.", "ltd.", "ltd", "company", "limited", "(สำนักงานใหญ่)", "สำนักงานใหญ่"):
        x = x.replace(w, "")
    return re.sub(r"[^0-9a-zก-๙]", "", x)


def name_match(a, b):
    a, b = norm(a), norm(b)
    if not a or not b:
        return None
    return a == b or a in b or b in a


def check(tins, names=None, cache_path="rd_cache.json", refresh=False):
    cache = {}
    if os.path.exists(cache_path) and not refresh:
        try:
            cache = json.load(open(cache_path, encoding="utf-8"))
        except Exception:
            cache = {}
    out = {}
    dead = None  # ถ้าเชื่อมต่อไม่ได้เลย (เช่น ถูกบล็อกเครือข่าย) ไม่ลองซ้ำทุกเลข
    for t in tins:
        if dead and t not in cache:
            out[t] = {"status": "LOOKUP_FAILED", "msg": dead}
            continue
        if t in cache:
            res = dict(cache[t]); res["cached"] = True
        else:
            res = lookup(t, retries=0 if out else 1)
            if res["status"] == "LOOKUP_FAILED" and not any(r["status"] != "LOOKUP_FAILED" for r in out.values()):
                dead = "เชื่อมต่อบริการสรรพากรไม่ได้: " + res.get("msg", "")
            if res["status"] in ("FOUND", "NOT_FOUND"):
                cache[t] = res
                json.dump(cache, open(cache_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        nm = (names or {}).get(t)
        if nm and res["status"] == "FOUND":
            m = name_match(nm, res.get("name"))
            res["name_on_invoice"] = nm
            res["name_match"] = {True: "ตรง", False: "ไม่ตรง", None: "เทียบไม่ได้"}[m]
        out[t] = res
    return out


def advice(res):
    s = res["status"]
    if s == "LOOKUP_FAILED":
        return "ค้นไม่สำเร็จ (ไม่ใช่ผลว่าเลขผิด) ให้ไปตรวจมือที่เว็บกรมสรรพากร"
    if s == "NOT_FOUND":
        return "ไม่พบในทะเบียนผู้จด VAT ต้องยืนยันซ้ำที่เว็บกรมสรรพากรก่อนสรุป (อาจไม่ได้จด VAT หรือเลขผิด)"
    if res.get("name_match") == "ไม่ตรง":
        return "ชื่อบนใบไม่ตรงกับชื่อจดทะเบียน ตรวจใบกำกับ"
    return "พบเป็นผู้จดทะเบียน VAT"


def add_summary(wb, report, info, sellers, res):
    """ชีต 'สรุป' (วางเป็นชีตแรก): จำนวนตามสถานะ รายชื่อที่ต้องตรวจ พร้อมแถวและ VAT และข้อแนะนำ"""
    from openpyxl.styles import Font, PatternFill, Alignment
    sm = wb.create_sheet("สรุป", 0)
    B = Font(bold=True); H = PatternFill("solid", fgColor="D9E1F2"); Y = PatternFill("solid", fgColor="FFF2CC")
    tot_vat = sum(d["vat"] for d in sellers.values())
    cnt = lambda k: sum(1 for r in res.values() if r["status"] == k)
    mism = [t for t, r in res.items() if r.get("name_match") == "ไม่ตรง"]
    notf = [t for t, r in res.items() if r["status"] == "NOT_FOUND"]
    fail = [t for t, r in res.items() if r["status"] == "LOOKUP_FAILED"]
    sm.append(["สรุปผลตรวจผู้ขายกับกรมสรรพากร"]); sm["A1"].font = Font(bold=True, size=14)
    sm.append(["ไฟล์รายงาน", os.path.basename(report)])
    sm.append(["เดือนภาษี", info.get("tax_period") or "-"])
    sm.append(["จำนวนผู้ขาย (เลขไม่ซ้ำ)", len(sellers)])
    sm.append(["VAT ซื้อรวมในรายงาน", round(tot_vat, 2)])
    sm.append([])
    sm.append(["สถานะ", "จำนวนราย", "VAT รวม (บาท)"])
    for c in "ABC": sm[f"{c}{sm.max_row}"].font = B; sm[f"{c}{sm.max_row}"].fill = H
    for k, lab in (("FOUND", "พบ (ผู้จดทะเบียน VAT)"), ("NOT_FOUND", "ไม่พบ (ต้องยืนยันซ้ำ)"), ("LOOKUP_FAILED", "ค้นไม่สำเร็จ (ไม่ใช่ผลว่าเลขผิด)")):
        sm.append([lab, cnt(k), round(sum(sellers[t]["vat"] for t, r in res.items() if r["status"] == k), 2)])
    sm.append(["พบ แต่ชื่อบนใบ/ในรายงานไม่ตรงชื่อจดทะเบียน", len(mism), round(sum(sellers[t]["vat"] for t in mism), 2)])
    sm.append([])
    def block(title, tins, why):
        sm.append([title]); sm[f"A{sm.max_row}"].font = B
        if not tins:
            sm.append(["(ไม่มี)"]); sm.append([]); return
        sm.append(["เลขผู้เสียภาษี", "ชื่อในรายงาน", "ชื่อจดทะเบียน", "แถวในรายงาน", "VAT (บาท)", "ต้องตรวจ"])
        for c in "ABCDEF": sm[f"{c}{sm.max_row}"].font = B; sm[f"{c}{sm.max_row}"].fill = H
        for t in tins:
            d, r = sellers[t], res[t]
            sm.append([t, d["vendor"], r.get("name", ""), ",".join(map(str, d["rows"])), round(d["vat"], 2), why])
            for c in "ABCDEF": sm[f"{c}{sm.max_row}"].fill = Y
        sm.append([])
    block("1) ไม่พบในทะเบียนผู้จด VAT", notf, "ดูใบกำกับว่าผู้ขายจด VAT จริงไหม ถ้าไม่จดและมี VAT ในใบ = เคลมไม่ได้ (ม.82/5)")
    block("2) ชื่อไม่ตรงกับชื่อจดทะเบียน", mism, "เทียบชื่อบนใบกำกับกับชื่อจดทะเบียน อาจเป็นชื่อย่อ/ชื่อภาษาอังกฤษ หรือผู้ขายคนละราย")
    block("3) ค้นไม่สำเร็จ (ตรวจมือ)", fail, "ค้นเองที่เว็บกรมสรรพากร ห้ามถือว่าเลขผิด")
    sm.append(["ข้อควรตรวจ"]); sm[f"A{sm.max_row}"].font = B
    tips = ["ผู้ขายที่ 'ไม่พบ' ต้องยืนยันซ้ำที่เว็บกรมสรรพากรก่อนสรุป (บริการนี้ครอบคลุมเฉพาะผู้จดทะเบียน VAT)",
            "ส่วนราชการ/ผู้ขายต่างประเทศ (เช่น กรมศุลกากร) ไม่อยู่ในบริการนี้ตามปกติ ไม่ต้องตีความว่าผิด",
            "สถานะ 'พบ' หมายถึงเป็นผู้จดทะเบียน VAT ณ วันที่ตรวจ ไม่ได้ยืนยันว่าใบกำกับแต่ละใบถูกต้องตาม ม.86/4",
            "ถ้าผู้ขายจดเลิก VAT ก่อนวันที่ในใบกำกับ ต้องตรวจวันที่เลิกจดเพิ่ม (บริการนี้ไม่แสดงประวัติ)",
            "ผลนี้เป็นการตรวจเบื้องต้น ไม่ใช่คำปรึกษาภาษีอย่างเป็นทางการ"]
    for i, t in enumerate(tips, 1):
        sm.append([f"{i}. {t}"])
    for col, w in zip("ABCDEF", (44, 34, 36, 16, 14, 60)):
        sm.column_dimensions[col].width = w


def run_report(report, out="rd_result.xlsx", manual_list="rd_manual_list.csv", cache="rd_cache.json",
               sheet=None, names_csv=None, refresh=False, log=print):
    """ตรวจผู้ขายทั้งรายงาน เขียนไฟล์ผล คืน dict สรุป (ใช้ทั้งจาก CLI และหน้าต่างโปรแกรม)"""
    import audit_report as ar
    import openpyxl
    info, rows, _ = ar.load(report, sheet)
    sellers = {}
    for r in rows:
        t = ar.norm_tin(r.get("tin"))
        if t:
            d = sellers.setdefault(t, {"vendor": r.get("vendor") or "", "rows": [], "vat": 0, "base": 0})
            d["rows"].append(r["_row"])
            d["vat"] += float(r.get("vat") or 0); d["base"] += float(r.get("base") or 0)
    names = {}
    if names_csv:
        for rec in csv.DictReader(open(names_csv, encoding="utf-8-sig")):
            names[ar.norm_tin(rec["tin"])] = rec.get("name_on_invoice") or ""
    for t, d in sellers.items():
        names.setdefault(t, d["vendor"])
    log(f"พบผู้ขาย {len(sellers)} ราย กำลังตรวจกับกรมสรรพากร...")
    res = check(list(sellers), names, cache, refresh)
    failed = [t for t, r in res.items() if r["status"] == "LOOKUP_FAILED"]
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "ผลตรวจสรรพากร"
    ws.append(["เลขผู้เสียภาษี", "ชื่อในรายงาน", "สถานะ", "ชื่อจดทะเบียน", "เทียบชื่อ", "แถวในรายงาน", "คำแนะนำ"])
    label = {"FOUND": "พบ (ผู้จดทะเบียน VAT)", "NOT_FOUND": "ไม่พบ (ต้องยืนยันซ้ำ)", "LOOKUP_FAILED": "ค้นไม่สำเร็จ (ไม่ใช่ผลว่าเลขผิด)"}
    for t, d in sellers.items():
        r = res[t]
        ws.append([t, d["vendor"], label[r["status"]], r.get("name", ""), r.get("name_match", ""), ",".join(map(str, d["rows"])), advice(r)])
    for col, w in zip("ABCDEFG", (16, 34, 30, 36, 12, 16, 60)):
        ws.column_dimensions[col].width = w
    add_summary(wb, report, info, sellers, res)
    wb.save(out)
    if failed:
        with open(manual_list, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f); w.writerow(["tin", "vendor", "rows", "เหตุผล"])
            for t in failed:
                w.writerow([t, sellers[t]["vendor"], ",".join(map(str, sellers[t]["rows"])), res[t].get("msg", "")])
    return {"total": len(sellers), "failed": len(failed), "out": out, "manual_list": manual_list if failed else None,
            "status": {k: sum(1 for r in res.values() if r["status"] == k) for k in label}}


def main():
    if len(sys.argv) >= 3 and sys.argv[1] == "tin":
        for t, r in check(sys.argv[2:], cache_path="rd_cache.json").items():
            print(t, json.dumps(r, ensure_ascii=False), advice(r))
        return
    p = argparse.ArgumentParser()
    p.add_argument("report"); p.add_argument("--sheet"); p.add_argument("--names"); p.add_argument("--out", default="rd_result.xlsx")
    p.add_argument("--manual-list", default="rd_manual_list.csv"); p.add_argument("--cache", default="rd_cache.json")
    p.add_argument("--refresh", action="store_true")
    a = p.parse_args()
    r = run_report(a.report, a.out, a.manual_list, a.cache, a.sheet, a.names, a.refresh)
    if r["failed"]:
        print(f"LOOKUP_FAILED {r['failed']}/{r['total']} เลข: ค้นอัตโนมัติไม่ได้ (ไม่ใช่ผลว่าเลขผิด) ดูรายการตรวจมือที่ {r['manual_list']}")
    print(json.dumps({"total": r["total"], "status": r["status"]}, ensure_ascii=False))
    sys.exit(3 if r["failed"] else 0)


if __name__ == "__main__":
    main()
