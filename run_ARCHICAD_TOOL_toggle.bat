@echo off
REM Launcher for ARCHICAD_TOOL_toggle
REM Usage: double-click or run from a cmd prompt. Any arguments are passed through to the script.

setlocal





























endlocal"%PY%" "%SCRIPT_DIR%\src\ARCHICAD_TOOL_toggle.py" %*:: Run the script (script lives in the "src" subfolder))    )        exit /b 1        endlocal        pause        echo Python not found. Please install Python 3 and ensure it's on PATH, or include a .venv folder next to the workspace root.    ) else (        set "PY=python"    if %ERRORLEVEL%==0 (    where python >nul 2>nulif "%PY%"=="" (:: Fallback to system python if venv not foundif exist "%SCRIPT_DIR%\.venv\Scripts\python.exe" set "PY=%SCRIPT_DIR%\.venv\Scripts\python.exe"if exist "%SCRIPT_DIR%\..\.venv\Scripts\python.exe" set "PY=%SCRIPT_DIR%\..\.venv\Scripts\python.exe"if exist "%SCRIPT_DIR%\..\..\.venv\Scripts\python.exe" set "PY=%SCRIPT_DIR%\..\..\.venv\Scripts\python.exe"set "PY=":: Try to use a virtualenv in common relative locations (two or one levels up)if "%SCRIPT_DIR:~-1%"=="\" set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"set "SCRIPT_DIR=%~dp0":: Folder where this batch file is located (no trailing backslash)n