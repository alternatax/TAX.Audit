# -*- coding: utf-8 -*-
"""โปรแกรมตรวจผู้ขายกับกรมสรรพากร: เลือกไฟล์รายงานภาษีซื้อ (Flow/PEAK) กด "ตรวจ" ได้ไฟล์ Excel ผลลัพธ์"""
import os, sys, threading, traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

if getattr(sys, "frozen", False):
    BASE = os.path.dirname(sys.executable)
else:
    BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rd_check


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ตรวจผู้ขายกับกรมสรรพากร")
        self.geometry("620x380")
        self.path = tk.StringVar()
        tk.Label(self, text="1) เลือกไฟล์รายงานภาษีซื้อ (Excel จาก Flow หรือ PEAK)", anchor="w").pack(fill="x", padx=14, pady=(14, 2))
        f = tk.Frame(self); f.pack(fill="x", padx=14)
        tk.Entry(f, textvariable=self.path).pack(side="left", fill="x", expand=True)
        tk.Button(f, text="เลือกไฟล์...", command=self.pick).pack(side="left", padx=6)
        tk.Label(self, text="2) กดปุ่มตรวจ ผลจะเป็นไฟล์ Excel วางไว้ข้างไฟล์รายงาน", anchor="w").pack(fill="x", padx=14, pady=(12, 2))
        self.btn = tk.Button(self, text="ตรวจ", width=14, height=2, command=self.start)
        self.btn.pack(pady=6)
        self.bar = ttk.Progressbar(self, mode="indeterminate"); self.bar.pack(fill="x", padx=14)
        self.log = tk.Text(self, height=10, state="disabled"); self.log.pack(fill="both", expand=True, padx=14, pady=10)
        self.say("หมายเหตุ: ถ้าค้นไม่สำเร็จ จะแสดงว่า 'ค้นไม่สำเร็จ' ไม่ได้แปลว่าเลขผู้เสียภาษีผิด")

    def say(self, msg):
        self.log.configure(state="normal"); self.log.insert("end", msg + "\n"); self.log.see("end"); self.log.configure(state="disabled")

    def pick(self):
        p = filedialog.askopenfilename(title="เลือกรายงานภาษีซื้อ", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.path.set(p)

    def start(self):
        p = self.path.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showwarning("ยังไม่ได้เลือกไฟล์", "กรุณาเลือกไฟล์รายงานภาษีซื้อก่อน")
            return
        self.btn.configure(state="disabled"); self.bar.start(12)
        threading.Thread(target=self.work, args=(p,), daemon=True).start()

    def work(self, p):
        try:
            stem = os.path.splitext(p)[0]
            r = rd_check.run_report(p, out=stem + "_ผลตรวจสรรพากร.xlsx", manual_list=stem + "_รายการตรวจมือ.csv",
                                    cache=os.path.join(BASE, "rd_cache.json"), log=lambda m: self.after(0, self.say, m))
            st = r["status"]
            self.after(0, self.say, f"เสร็จแล้ว: ผู้ขาย {r['total']} ราย | พบ {st['FOUND']} | ไม่พบ {st['NOT_FOUND']} | ค้นไม่สำเร็จ {st['LOOKUP_FAILED']}")
            self.after(0, self.say, "ไฟล์ผล: " + r["out"] + "  (เปิดชีต 'สรุป' ก่อน)")
            if r["failed"]:
                self.after(0, self.say, f"มี {r['failed']} รายที่ค้นไม่สำเร็จ (อาจเป็นเพราะอินเทอร์เน็ต/ระบบกรมสรรพากรขัดข้อง ไม่ใช่ผลว่าเลขผิด) รายการให้ตรวจมือ: {r['manual_list']}")
        except Exception as e:  # LayoutError ฯลฯ แสดงข้อความ ไม่เดา
            self.after(0, self.say, "เกิดข้อผิดพลาด: " + str(e))
            self.after(0, self.say, traceback.format_exc()[-600:])
        finally:
            self.after(0, lambda: (self.bar.stop(), self.btn.configure(state="normal")))


if __name__ == "__main__":
    App().mainloop()
