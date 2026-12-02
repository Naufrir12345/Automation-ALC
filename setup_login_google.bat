@echo off
REM Cadangan jika login Google di login.bat ditolak ("browser tidak aman").
REM Membuka Edge BIASA dengan profil milik program. Login Google, lalu TUTUP jendela dengan tombol X.
cd /d "%~dp0"
if not exist browser_profile mkdir browser_profile
for /f "usebackq delims=" %%A in (`python -c "import config as c; print(c.DRIVE_FOLDER_URL.format(id=c.DRIVE_CATEGORY_FOLDER_IDS['Process']))"`) do set "DRIVE_URL=%%A"
for /f "usebackq delims=" %%B in (`python -c "import config as c; print(c.SPREADSHEET_URL)"`) do set "SHEET_URL=%%B"
start "" msedge --user-data-dir="%~dp0browser_profile" --no-first-run "%DRIVE_URL%" "%SHEET_URL%"
echo Login Google di jendela Edge yang terbuka, lalu tutup SEMUA jendelanya dengan tombol X.
echo Tunggu sekitar 10 detik sebelum menjalankan run.bat.
pause
