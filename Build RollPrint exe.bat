@echo off
cd /d "%~dp0"
echo Building RollPrint.exe - this takes a few minutes...
where py >nul 2>nul
if errorlevel 1 (
  echo.
  echo Python is not installed. Install it from https://www.python.org/downloads/
  echo then run this file again. Python is only needed for this one-off build.
  pause
  exit /b 1
)
py -m pip install --upgrade pymupdf pillow pywin32 sv-ttk tkinterdnd2 pyinstaller
if errorlevel 1 goto failed
py -m PyInstaller --noconfirm --clean --onefile --windowed --name RollPrint --icon RollPrint.ico --version-file version_info.txt --add-data "RollPrint.png;." --collect-all tkinterdnd2 --collect-all sv_ttk --hidden-import win32print --hidden-import win32ui --hidden-import win32gui RollPrint.py
if errorlevel 1 goto failed
copy /y "dist\RollPrint.exe" "RollPrint.exe" >nul
rmdir /s /q build >nul 2>nul
rmdir /s /q dist >nul 2>nul
del /q RollPrint.spec >nul 2>nul
echo.
echo Done! RollPrint.exe is in this folder.
echo Copy it to any Windows PC and double-click it - no Python needed there.
pause
exit /b 0
:failed
echo.
echo The build stopped with an error. Send a photo of this window to get it fixed.
pause
exit /b 1
