@echo off
set "APP_DIR=%~dp0"
if exist "%APP_DIR%cashflow_cli_app.exe" (
    "%APP_DIR%cashflow_cli_app.exe" %*
    pause
    exit /b %errorlevel%
)
if exist "%APP_DIR%现金流自动填报命令行.exe" (
    "%APP_DIR%现金流自动填报命令行.exe" %*
    pause
    exit /b %errorlevel%
)
python "%APP_DIR%cashflow_autofill.py" %*
pause
