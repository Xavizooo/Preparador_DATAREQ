@echo off
setlocal
cd /d "%~dp0"
echo OGA - preparador_DATAREQ
echo Requisito: Windows, Python 3.10 a 3.13 y Microsoft Excel instalado.
echo.
if exist ".venv\Scripts\python.exe" goto deps
where py >nul 2>nul
if errorlevel 1 goto plainpython
py -3 -m venv .venv
if errorlevel 1 goto error
goto deps
:plainpython
where python >nul 2>nul
if errorlevel 1 goto missing
python -m venv .venv
if errorlevel 1 goto error
:deps
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto error
echo.
echo Instalacion completada. Abre INICIAR.vbs con doble clic.
start "" ".venv\Scripts\pythonw.exe" "%~dp0app.py"
exit /b 0
:missing
echo No se encontro Python. Instala Python de escritorio y vuelve a ejecutar.
pause
exit /b 1
:error
echo No se pudo completar la instalacion. Revisa el mensaje anterior.
pause
exit /b 1
