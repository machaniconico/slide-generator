@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv-web\Scripts\python.exe" (
  py -3 -m venv .venv-web
  if errorlevel 1 goto failed
)
".venv-web\Scripts\python.exe" -c "import flask, pptx, lxml" >nul 2>&1
if errorlevel 1 (
  ".venv-web\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 goto failed
)
".venv-web\Scripts\python.exe" web_app.py --open
if errorlevel 1 goto failed
exit /b 0

:failed
echo.
echo Could not start Slide Studio. Check the error above.
echo Python 3 is required. The default URL is http://127.0.0.1:8765
pause
exit /b 1
