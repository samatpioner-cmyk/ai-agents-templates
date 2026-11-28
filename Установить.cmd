@echo off
chcp 65001 >nul
where python >nul 2>nul || (echo Python not found. Install Python 3 from python.org with "Add python.exe to PATH". & pause & exit /b 1)
python -I -X utf8 "%~dp0Служебное\install.py" %*
pause
