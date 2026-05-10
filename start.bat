@echo off
setlocal EnableDelayedExpansion
title DocXMate
color 0A
cls

echo.
echo  ============================================
echo   DocXMate - AI Thesis Writing Platform
echo  ============================================
echo.

:: --------------------------------------------------------
:: STEP 1 - Find Python
:: --------------------------------------------------------
echo  [1/5] Finding Python...
set PYTHON=

py --version >nul 2>&1
if !errorlevel! == 0 (
    set PYTHON=py
    for /f "tokens=*" %%v in ('py --version 2^>^&1') do echo       Found: %%v
    goto :found_python
)

python --version >nul 2>&1
if !errorlevel! == 0 (
    set PYTHON=python
    for /f "tokens=*" %%v in ('python --version 2^>^&1') do echo       Found: %%v
    goto :found_python
)

python3 --version >nul 2>&1
if !errorlevel! == 0 (
    set PYTHON=python3
    for /f "tokens=*" %%v in ('python3 --version 2^>^&1') do echo       Found: %%v
    goto :found_python
)

echo  [ERROR] Python not found.
echo.
echo  Install from https://www.python.org/downloads/
echo  Check "Add Python to PATH" during install.
echo.
pause
exit /b

:found_python

:: --------------------------------------------------------
:: STEP 2 - Find server.py
:: --------------------------------------------------------
echo  [2/5] Finding backend...
if not exist "%~dp0backend\server.py" (
    echo  [ERROR] Cannot find backend\server.py
    echo.
    echo  Make sure start.bat is in the docxmate folder
    echo  alongside the backend and frontend folders.
    echo.
    pause
    exit /b
)
echo       Found: backend\server.py
cd /d "%~dp0backend"
if not exist "..\data" mkdir "..\data"

:: --------------------------------------------------------
:: STEP 3 - Check .env
:: --------------------------------------------------------
echo  [3/5] Checking config...
if not exist ".env" (
    if exist ".env.example" (
        copy ".env.example" ".env" >nul
    ) else (
        echo ANTHROPIC_API_KEY=sk-ant-api03-PASTE-YOUR-KEY-HERE>.env
        echo PORT=5000>>.env
        echo NODE_ENV=development>>.env
        echo RATE_LIMIT_FREE=20>>.env
    )
    echo       Created .env file
)

findstr /C:"PASTE-YOUR-KEY-HERE" ".env" >nul 2>&1
if !errorlevel! == 0 (
    echo.
    echo  ============================================
    echo   ADD YOUR API KEY FIRST
    echo  ============================================
    echo.
    echo  1. Go to https://console.anthropic.com
    echo  2. Sign up free then click API Keys
    echo  3. Click Create Key and copy it
    echo  4. Open backend\.env in Notepad
    echo  5. Replace PASTE-YOUR-KEY-HERE with your key
    echo  6. Save the file and run start.bat again
    echo.
    set /p OPENNOTE="Open backend\.env in Notepad now? (Y/N): "
    if /i "!OPENNOTE!"=="Y" (
        start notepad ".env"
        echo  After saving your key, run start.bat again.
        pause
        exit /b
    )
    echo  Starting without key. AI features will not work.
    timeout /t 2 /nobreak >nul
) else (
    :: Check key starts with sk-ant-
    for /f "tokens=2 delims==" %%k in ('findstr /B "ANTHROPIC_API_KEY=" ".env" 2^>nul') do set APIKEY=%%k
    set APIKEY=!APIKEY: =!
    echo !APIKEY! | findstr /B "sk-ant-" >nul 2>&1
    if !errorlevel! neq 0 (
        echo.
        echo  [WARN] API key does not start with sk-ant-
        echo  It may be invalid. Check backend\.env
        echo  Get a correct key from console.anthropic.com
        echo.
        timeout /t 3 /nobreak >nul
    ) else (
        echo       API key looks valid
    )
)

:: --------------------------------------------------------
:: STEP 4 - Install packages
:: --------------------------------------------------------
echo  [4/5] Installing Python packages...

:: Install each package individually so one failure does not block others
set NEED_INSTALL=0
!PYTHON! -c "import flask" >nul 2>&1
if !errorlevel! neq 0 set NEED_INSTALL=1

if !NEED_INSTALL! == 0 (
    echo       All packages already installed
    goto :packages_done
)

echo       Installing flask...
!PYTHON! -m pip install flask -q --user
!PYTHON! -c "import flask" >nul 2>&1
if !errorlevel! neq 0 (
    echo       Retrying without --user...
    !PYTHON! -m pip install flask -q
)

echo       Installing PyJWT...
!PYTHON! -m pip install PyJWT -q --user
!PYTHON! -c "import jwt" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install PyJWT -q

echo       Installing python-docx...
!PYTHON! -m pip install python-docx -q --user
!PYTHON! -c "import docx" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install python-docx -q

echo       Installing requests...
!PYTHON! -m pip install requests -q --user
!PYTHON! -c "import requests" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install requests -q

echo       Installing pypdf (PDF tools)...
!PYTHON! -m pip install pypdf -q --user

echo       Installing reportlab (PDF generation)...
!PYTHON! -m pip install reportlab -q --user
!PYTHON! -c "import pypdf" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install pypdf -q

echo       Installing Pillow (image processing)...
!PYTHON! -m pip install Pillow -q --user
!PYTHON! -c "from PIL import Image" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install Pillow -q

echo       Installing reportlab (PDF generation)...
!PYTHON! -m pip install reportlab -q --user
!PYTHON! -c "import reportlab" >nul 2>&1
if !errorlevel! neq 0 !PYTHON! -m pip install reportlab -q

:: Final check
!PYTHON! -c "import flask, jwt, docx, requests, pypdf, reportlab" >nul 2>&1
if !errorlevel! neq 0 (
    echo.
    echo  [ERROR] Some packages still missing.
    echo.
    echo  Open Command Prompt and run:
    echo  !PYTHON! -m pip install flask PyJWT python-docx requests
    echo.
    echo  Then run start.bat again.
    pause
    exit /b
)
echo       All packages ready

:packages_done

:: --------------------------------------------------------
:: STEP 5 - Check port and start
:: --------------------------------------------------------
echo  [5/5] Starting server...
set PORT=5000
for /f "tokens=2 delims==" %%p in ('findstr /B "PORT=" ".env" 2^>nul') do set PORT=%%p
set PORT=!PORT: =!

netstat -ano 2>nul | findstr ":!PORT! " | findstr "LISTENING" >nul 2>&1
if !errorlevel! == 0 (
    echo       Port !PORT! busy, switching to 5001
    set PORT=5001
    powershell -Command "(Get-Content '.env') -replace 'PORT=.*','PORT=5001' | Set-Content '.env'" >nul 2>&1
)

:: Open browser after 3 seconds
start /b cmd /c "timeout /t 3 /nobreak >nul && start http://localhost:!PORT!"

cls
echo.
echo  ============================================
echo   DocXMate is running!
echo  ============================================
echo.
echo   Open your browser at:
echo   http://localhost:!PORT!
echo.
echo   Your browser will open automatically.
echo   Keep this window open while using the app.
echo   To stop: press Ctrl+C
echo  ============================================
echo.

!PYTHON! server.py

echo.
echo  Server stopped. Common fixes:
echo  "No module named flask" - run: !PYTHON! -m pip install flask
echo  "Address in use"        - change PORT=5001 in backend\.env
echo.
pause
