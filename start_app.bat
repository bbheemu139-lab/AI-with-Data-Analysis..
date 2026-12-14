@echo off
title AI Data Analyst - Starting...
color 5F

echo.
echo  ================================================
echo    AI DATA ANALYST PLATFORM  ^|  By Bheemu
echo    Starting... Browser opens automatically!
echo  ================================================
echo.

:: Kill old python instances
taskkill /F /IM python.exe >nul 2>&1
timeout /t 1 /nobreak >nul

:: Go to app folder
cd /d "%~dp0"

:: Start Streamlit
start "" /B python -m streamlit run "ai_data_analyst_single.py" --server.port 8501 --server.headless false --browser.gatherUsageStats false

:: Wait for server to start then open browser
echo  Loading... please wait 4 seconds...
timeout /t 4 /nobreak >nul
start "" "http://localhost:8501"

echo.
echo  ================================================
echo   App running at: http://localhost:8501
echo   Close this window to STOP the app
echo  ================================================
echo.
echo  Press Ctrl+C to stop the server.
echo.

:: Keep alive
:keep
timeout /t 10 /nobreak >nul
goto keep
