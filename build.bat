@echo off
REM build.bat — builds the distributable Work Activity Tracker app (Windows).
REM Run from a normal (non-elevated) terminal in the repo folder.

echo Installing build dependencies...
python -m pip install -r requirements.txt pyinstaller || goto :err

echo.
echo Building with PyInstaller (this takes a few minutes)...
python -m PyInstaller --noconfirm WorkActivityTracker.spec || goto :err

echo.
echo ============================================================
echo Build complete:
echo   dist\WorkActivityTracker\WorkActivityTracker.exe
echo.
echo To distribute: zip the entire dist\WorkActivityTracker folder
echo and attach the zip to a GitHub Release on your (private) repo.
echo End users: install Ollama once from ollama.com, unzip, run the exe.
echo ============================================================
pause
exit /b 0

:err
echo.
echo BUILD FAILED - see the messages above.
pause
exit /b 1
