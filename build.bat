@echo off
REM Gera dist\CSV-para-XLSX.exe (um arquivo so, nao precisa de Python para rodar)
cd /d "%~dp0"
if not exist .venv python -m venv .venv
.venv\Scripts\pip install -q -r requirements.txt pyinstaller
.venv\Scripts\pyinstaller --noconfirm --onefile --windowed --name "CSV-para-XLSX" ^
  --add-data "templates;templates" app.py
echo.
echo Pronto: dist\CSV-para-XLSX.exe
pause
