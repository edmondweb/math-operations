@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
  py -m pip install -r requirements.txt
  if errorlevel 1 goto fail
  py excel_bot.py
) else (
  python -m pip install -r requirements.txt
  if errorlevel 1 goto fail
  python excel_bot.py
)
if errorlevel 1 goto fail
exit /b 0
:fail
echo Unable to start. Install Python 3 with Tkinter and check the error above.
pause
