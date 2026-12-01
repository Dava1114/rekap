@echo off
REM ============================================================
REM  Membuat RekapBank.exe dari rekap_bank.py  (jalankan di Windows)
REM  Syarat: Python 3.9+ terpasang (centang "Add Python to PATH")
REM  Taruh file ini satu folder dengan rekap_bank.py dan requirements.txt, lalu klik dua kali.
REM  Untuk PDF FOTO/scan: pasang juga Tesseract-OCR (lihat PANDUAN.md). Tesseract TIDAK ikut terbungkus di exe.
REM ============================================================
cd /d "%~dp0"

python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller

python -m PyInstaller --onefile --windowed --name RekapBank ^
  --collect-all pdfplumber --collect-all pdfminer --collect-all pypdfium2 ^
  --hidden-import cv2 --hidden-import pytesseract ^
  rekap_bank.py

echo.
if exist dist\RekapBank.exe (
  echo BERHASIL. File ada di: %~dp0dist\RekapBank.exe
) else (
  echo GAGAL. Lihat pesan error di atas.
)
pause
