@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Ejecuta primero INSTALAR.bat.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt "pyinstaller>=6,<7"
if errorlevel 1 goto error
set "OGA_BUILD=%TEMP%\OGA_build_%RANDOM%_%RANDOM%"
mkdir "%OGA_BUILD%" || goto error
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --workpath "%OGA_BUILD%" --collect-all tkinterdnd2 --add-data "assets;assets" --icon assets\logo.ico --onefile --windowed --name preparador_DATAREQ --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32timezone app.py
if errorlevel 1 goto error
rmdir /s /q "%OGA_BUILD%"
if not exist "dist\manual" mkdir "dist\manual"
if exist "manual\manual.pdf" copy /Y "manual\manual.pdf" "dist\manual\manual.pdf" >nul
echo Ejecutable disponible en dist\preparador_DATAREQ.exe
pause
exit /b 0
:error
echo No se pudo generar el ejecutable. Revisa el mensaje anterior.
pause
exit /b 1
