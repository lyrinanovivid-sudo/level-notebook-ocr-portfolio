@echo off
setlocal
cd /d "%~dp0"
if errorlevel 1 goto PATH_ERROR

echo =======================================
echo Level Notebook OCR - Local Launcher
echo =======================================
echo Working directory: %CD%

if not exist "app.py" goto FILE_ERROR
if not exist "requirements.txt" goto FILE_ERROR

set "PYCMD=python"
where py >nul 2>&1
if not errorlevel 1 set "PYCMD=py -3"

%PYCMD% --version
if errorlevel 1 goto PY_ERROR

if not exist ".venv\Scripts\python.exe" (
  echo [1/3] Creating Python environment...
  %PYCMD% -m venv .venv
  if errorlevel 1 goto ERROR
)

echo [2/3] Installing required packages...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto ERROR

echo [3/3] Starting local app...
echo Open http://127.0.0.1:8501 in your browser.
".venv\Scripts\python.exe" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.headless false --browser.gatherUsageStats false
if errorlevel 1 goto ERROR
goto END

:PATH_ERROR
echo ERROR: Cannot open extracted folder.
goto ERROR
:FILE_ERROR
echo ERROR: app.py or requirements.txt missing. Extract ALL ZIP files to one folder.
goto ERROR
:PY_ERROR
echo ERROR: Python not found. Install Python 3.10+ and reopen this launcher.
goto ERROR
:ERROR
echo.
echo Please send a screenshot of the error messages above.
pause
exit /b 1
:END
echo App stopped.
pause
endlocal
