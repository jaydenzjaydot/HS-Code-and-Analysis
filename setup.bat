@echo off
REM Quick Setup Script for HS Code Analysis System (Windows)
REM Run this to set up everything automatically

echo ======================================================================
echo   HS CODE ANALYSIS SYSTEM - QUICK SETUP (Windows)
echo ======================================================================
echo.

REM Check if UV is installed
where uv >nul 2>nul
if %ERRORLEVEL% NEQ 0 (
    echo WARNING: UV is not installed. Installing UV...
    echo.
    powershell -c "irm https://astral.sh/uv/install.ps1 | iex"
    
    REM Add UV to PATH for current session
    set PATH=%USERPROFILE%\.cargo\bin;%PATH%
) else (
    echo UV is already installed
)

echo.
echo ======================================================================
echo   STEP 1: Creating Virtual Environment
echo ======================================================================
uv venv

echo.
echo ======================================================================
echo   STEP 2: Installing Dependencies
echo ======================================================================
uv pip install -r requirements.txt

echo.
echo ======================================================================
echo   STEP 3: Creating Project Directories
echo ======================================================================
if not exist "data" mkdir data
if not exist "output" mkdir output
if not exist "output\reports" mkdir output\reports
if not exist "output\charts" mkdir output\charts
if not exist "output\exports" mkdir output\exports

echo Created: data\
echo Created: output\reports\
echo Created: output\charts\
echo Created: output\exports\

echo.
echo ======================================================================
echo   SETUP COMPLETE!
echo ======================================================================
echo.
echo To activate the virtual environment and start using the system:
echo.
echo   .venv\Scripts\activate
echo   python complete_hs_system.py
echo.
echo Or run directly without activation:
echo.
echo   uv run python complete_hs_system.py
echo.
echo Available scripts:
echo   - complete_hs_system.py  (Main system with CLI)
echo   - gui_interface.py        (Desktop GUI application)
echo   - advanced_analytics.py   (Analytics and visualization)
echo.
echo ======================================================================
echo   Documentation: README.md
echo   Troubleshooting: See UV_SETUP_GUIDE.md
echo ======================================================================
echo.
pause