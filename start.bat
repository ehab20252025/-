@echo off
taskkill /f /im python.exe >nul 2>&1
start python app.py
timeout /t 3 >nul
:: محاولة فتح الرابط بطرق متعددة
start "" "http://localhost:5000"
timeout /t 1 >nul
start "" "http://127.0.0.1:5000"
echo.
echo ✅ تم فتح النظام بنجاح!
echo 📍 الرابط: http://localhost:5000
echo.
pause