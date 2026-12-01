@echo off
rem Windows build: PyInstaller + copy cnsdata (log: build.log)
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (py -3 tools\build_win.py) else (python tools\build_win.py)
echo.
echo Done. See build.log
pause
