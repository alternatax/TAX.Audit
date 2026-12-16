ตรวจผู้ขายกับกรมสรรพากร (ต้นฉบับโปรแกรม)

ยังไม่ได้สร้างไฟล์ .exe (สภาพแวดล้อมที่เขียนไม่ใช่ Windows และไม่มี tkinter) มี 2 วิธีสร้าง:
วิธี A (Windows ที่มี Python): ดับเบิลคลิก build.bat ได้ dist\ตรวจผู้ขายสรรพากร.exe
วิธี B (ไม่ต้องลง Python): อัปโหลดโฟลเดอร์นี้เป็น GitHub repo ส่วนตัว (รวมโฟลเดอร์ .github)
        แท็บ Actions > build-windows-exe > Run workflow > ดาวน์โหลด rd_check.exe จาก Artifacts
ใช้ทดสอบโดยไม่ต้องสร้าง exe: python rd_gui.py  (หรือ python rd_check.py รายงาน.xlsx)
