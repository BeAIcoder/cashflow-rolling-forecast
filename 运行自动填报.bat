@echo off
set "APP_DIR=%~dp0"
if exist "%APP_DIR%cashflow_gui_app.exe" (
    start "" "%APP_DIR%cashflow_gui_app.exe"
    exit /b 0
)
if exist "%APP_DIR%现金流自动填报.exe" (
    start "" "%APP_DIR%现金流自动填报.exe"
    exit /b 0
)
python "%APP_DIR%cashflow_autofill_gui.py"
