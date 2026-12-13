@echo off
setlocal
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (
  set "PY=python"
) else (
  where py >nul 2>nul
  if %errorlevel%==0 (
    set "PY=py"
  ) else (
    echo Python was not found. Install Python, or use VS Code Live Server.
    pause
    exit /b 1
  )
)

echo.
echo GST Return Kit demo
echo Serving %CD%
echo A server window will open. Close that window to stop the server.
echo.

start "GST Return Kit demo server" %PY% -m http.server 8080
timeout /t 2 >nul
start "" "http://localhost:8080/"
