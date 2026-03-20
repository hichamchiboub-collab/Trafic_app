@echo off
cd /d "%~dp0"
echo تشغيل السيرفر...
start "" /B python -m uvicorn server:app --reload
timeout /t 3 >nul
echo تشغيل البرنامج...
python desktop_app.py
