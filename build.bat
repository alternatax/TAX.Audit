@echo off
REM สร้าง rd_check.exe บน Windows (ต้องติดตั้ง Python 3.11+ ก่อน, ติ๊ก Add to PATH)
python -m pip install --upgrade pip pyinstaller openpyxl
python -m PyInstaller --onefile --windowed --name "ตรวจผู้ขายสรรพากร" rd_gui.py
echo เสร็จแล้ว ไฟล์อยู่ที่ dist\ตรวจผู้ขายสรรพากร.exe
pause
