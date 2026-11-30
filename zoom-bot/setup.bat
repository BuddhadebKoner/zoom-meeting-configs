@echo off
echo ============================================
echo   Zoom Bot — First-time Setup
echo ============================================

echo.
echo [1/4] Creating virtual environment ...
python -m venv venv

echo.
echo [2/4] Activating venv ...
call venv\Scripts\activate.bat

echo.
echo [3/4] Installing Python packages ...
pip install -r requirements.txt

echo.
echo [4/4] Installing Playwright Chromium browser ...
playwright install chromium

echo.
echo ============================================
echo   Setup complete!
echo   Run the bot with:
echo     venv\Scripts\activate
echo     python zoom_bot.py
echo ============================================
pause
