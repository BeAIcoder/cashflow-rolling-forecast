@echo off
setlocal
cd /d "%~dp0"

echo Build GUI EXE...

where py >nul 2>nul
if not errorlevel 1 (
    py -3 -m PyInstaller --noconfirm --clean --onefile --noconsole --distpath . --workpath .\build\gui --specpath .\build\gui --name cashflow_gui_app .\cashflow_autofill_gui.py
    if errorlevel 1 goto :failed
    goto :done
)

where python >nul 2>nul
if not errorlevel 1 (
    python -m PyInstaller --noconfirm --clean --onefile --noconsole --distpath . --workpath .\build\gui --specpath .\build\gui --name cashflow_gui_app .\cashflow_autofill_gui.py
    if errorlevel 1 goto :failed
    goto :done
)

echo Python was not found. Please install Python or add it to PATH.
goto :failed

:done
echo Build finished.
echo GUI EXE: %~dp0cashflow_gui_app.exe
pause
exit /b 0

:failed
echo Build failed. Please check the log above.
pause
exit /b 1
