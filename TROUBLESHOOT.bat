@echo off
setlocal EnableDelayedExpansion
title DocXMate Diagnostics

echo.
echo DocXMate - Diagnostics
echo ======================
echo.

:: --------------------------------------------------------
:: Find Python
:: --------------------------------------------------------
set PYTHON=
set PY_VER=

py --version >nul 2>&1
if !errorlevel! == 0 (
    for /f "tokens=*" %%v in ('py --version 2^>^&1') do set PY_VER=%%v
    set PYTHON=py
    echo [1] Python: OK - !PY_VER!
    goto :check_packages
)

python --version >nul 2>&1
if !errorlevel! == 0 (
    for /f "tokens=*" %%v in ('python --version 2^>^&1') do set PY_VER=%%v
    set PYTHON=python
    echo [1] Python: OK - !PY_VER!
    goto :check_packages
)

echo [1] Python: NOT FOUND
echo     Fix: https://www.python.org/downloads/
echo     Check "Add Python to PATH" during install.
echo.
echo Press any key to exit...
pause >nul
exit /b

:check_packages

:: --------------------------------------------------------
:: Check packages
:: --------------------------------------------------------
echo.
echo [2] Packages:
set MISSING=0

!PYTHON! -c "import flask" >nul 2>&1
if !errorlevel! == 0 (echo     flask        - OK) else (echo     flask        - MISSING & set MISSING=1)

!PYTHON! -c "import jwt" >nul 2>&1
if !errorlevel! == 0 (echo     PyJWT        - OK) else (echo     PyJWT        - MISSING & set MISSING=1)

!PYTHON! -c "import docx" >nul 2>&1
if !errorlevel! == 0 (echo     python-docx  - OK) else (echo     python-docx  - MISSING & set MISSING=1)

!PYTHON! -c "import requests" >nul 2>&1
if !errorlevel! == 0 (echo     requests     - OK) else (echo     requests     - MISSING & set MISSING=1)

:: --------------------------------------------------------
:: Check .env
:: --------------------------------------------------------
echo.
echo [3] Configuration:
if exist "backend\.env" (
    echo     .env file  - EXISTS
    findstr /C:"PASTE-YOUR-KEY-HERE" "backend\.env" >nul 2>&1
    if !errorlevel! == 0 (
        echo     API key    - NOT SET (still placeholder)
    ) else (
        echo     API key    - SET OK
    )
) else (
    echo     .env file  - MISSING
)

:: --------------------------------------------------------
:: Check files
:: --------------------------------------------------------
echo.
echo [4] Files:
if exist "backend\server.py"             (echo     server.py      - OK) else (echo     server.py      - MISSING)
if exist "frontend\pages\landing.html"   (echo     landing.html   - OK) else (echo     landing.html   - MISSING)
if exist "frontend\pages\auth.html"      (echo     auth.html      - OK) else (echo     auth.html      - MISSING)
if exist "frontend\pages\dashboard.html" (echo     dashboard.html - OK) else (echo     dashboard.html - MISSING)
if exist "frontend\pages\editor.html"    (echo     editor.html    - OK) else (echo     editor.html    - MISSING)
if exist "frontend\assets\api.js"        (echo     api.js         - OK) else (echo     api.js         - MISSING)

:: --------------------------------------------------------
:: Check port
:: --------------------------------------------------------
echo.
echo [5] Ports:
netstat -ano 2>nul | findstr ":5000 " | findstr "LISTENING" >nul 2>&1
if !errorlevel! == 0 (
    echo     Port 5000  - IN USE
) else (
    echo     Port 5000  - FREE OK
)

:: --------------------------------------------------------
:: Summary and auto-fix offer
:: --------------------------------------------------------
echo.
echo ======================
echo Summary:
echo ======================
echo.

if !MISSING! == 1 (
    echo PROBLEM: Python packages are missing.
    echo.
    echo Would you like to install them now?
    echo.
    set /p AUTOFIX="Type Y and press Enter to install: "
    if /i "!AUTOFIX!"=="Y" (
        echo.
        echo Installing - please wait, this takes 1-2 minutes...
        echo.
        !PYTHON! -m pip install flask PyJWT python-docx requests --user
        echo.
        echo.
        echo Install complete. Now double-click start.bat
        echo.
    ) else (
        echo.
        echo To install manually, open Command Prompt and run:
        echo !PYTHON! -m pip install flask PyJWT python-docx requests
        echo.
        echo Then double-click start.bat
    )
) else (
    echo All checks passed!
    echo Close this window and double-click start.bat
)

echo.
echo Press any key to close...
pause >nul
