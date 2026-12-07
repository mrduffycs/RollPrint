@echo off
echo Installing what RollPrint needs...
where py >nul 2>nul
if errorlevel 1 (
  echo.
  echo Python is not installed. Install it from https://www.python.org/downloads/
  echo then run this file again.
  pause
  exit /b 1
)
py -m pip install --upgrade pymupdf pillow pywin32 sv-ttk tkinterdnd2
echo.
echo Done. Double-click "Start RollPrint.bat" to open the app.
pause
