@echo off
setlocal
cd /d "%~dp0"

echo [1/2] Build GUI EXE...
python -m PyInstaller --noconfirm --clean --onefile --noconsole --distpath . --workpath .\build\gui --specpath .\build\gui --name cashflow_gui_app .\cashflow_autofill_gui.py
if errorlevel 1 goto :failed

echo [2/2] Build CLI EXE...
python -m PyInstaller --noconfirm --clean --onefile --console --distpath . --workpath .\build\cli --specpath .\build\cli --name cashflow_cli_app .\cashflow_autofill.py
if errorlevel 1 goto :failed

echo Build finished.
echo GUI EXE: %~dp0cashflow_gui_app.exe
echo CLI EXE: %~dp0cashflow_cli_app.exe
pause
exit /b 0

:failed
echo Build failed. Please check the log above.
pause
exit /b 1
