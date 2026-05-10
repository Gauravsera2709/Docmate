@echo off
title Installing DocXMate packages
cls
echo.
echo DocXMate - Installing Python Packages
echo ======================================
echo.
echo This window will stay open the whole time.
echo It takes about 1-2 minutes.
echo.

set PYTHON=
py --version >nul 2>&1
if !errorlevel! == 0 (set PYTHON=py & goto :install)
python --version >nul 2>&1
if !errorlevel! == 0 (set PYTHON=python & goto :install)

echo ERROR: Python not found.
echo Download from https://www.python.org/downloads/
echo Check "Add Python to PATH" during install.
echo.
pause
exit /b

:install
for /f "tokens=*" %%v in ('!PYTHON! --version 2^>^&1') do echo Using %%v
echo.
echo Installing flask...
!PYTHON! -m pip install flask --user
echo.
echo Installing PyJWT...
!PYTHON! -m pip install PyJWT --user
echo.
echo Installing python-docx...
!PYTHON! -m pip install python-docx --user
echo.
echo Installing requests...
!PYTHON! -m pip install requests --user
echo.
echo ======================================
echo Checking everything installed OK...
echo ======================================
echo.
!PYTHON! -c "import flask; print('flask - OK')"
!PYTHON! -c "import jwt;   print('PyJWT - OK')"
!PYTHON! -c "import docx;  print('python-docx - OK')"
!PYTHON! -c "import requests; print('requests - OK')"
echo.
echo ======================================
echo Done! Close this window and
echo double-click start.bat to launch.
echo ======================================
echo.
pause
