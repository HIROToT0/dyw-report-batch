@echo off
chcp 65001 >nul
if "%PY%"=="" set PY=python
set OUT=%~dp0dist
set EXTRA=
if exist "%~dp0site.cfg" set EXTRA=--add-data "%~dp0site.cfg;site.cfg"
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "DYW报告批量编制" ^
  --add-data "%~dp0..\scripts;scripts" %EXTRA% ^
  --hidden-import requests --hidden-import openpyxl --hidden-import pypdf --hidden-import windnd ^
  --distpath "%OUT%" --workpath "%~dp0build" --specpath "%~dp0" ^
  "%~dp0app.py"
echo.
echo 输出：%OUT%\DYW报告批量编制.exe
pause
