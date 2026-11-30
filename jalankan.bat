@echo off
cd /d "%~dp0"
echo Menjalankan aplikasi CSV ke Excel DT...
echo Browser akan terbuka otomatis di http://127.0.0.1:5000
echo Tutup jendela ini untuk menghentikan aplikasi.
echo.

rem Buka browser setelah server sempat start
start "buka-browser-dt" /min powershell -NoProfile -Command "Start-Sleep -Seconds 3; Start-Process 'http://127.0.0.1:5000'"

".venv\Scripts\python.exe" app.py
pause
