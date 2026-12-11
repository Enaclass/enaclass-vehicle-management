@echo off
setlocal
cd /d "%~dp0"
title ENACLASS Vehicle Assignment
echo ================================================
echo ENACLASS Vehicle Assignment
echo ================================================
echo.
where py >nul 2>nul
if errorlevel 1 goto no_python
if not exist ".venv\Scripts\python.exe" (
  echo [1/3] Creating virtual environment...
  py -m venv .venv
  if errorlevel 1 goto setup_error
)
call ".venv\Scripts\activate.bat"
if errorlevel 1 goto setup_error
echo [2/3] Updating pip...
python -m pip install --upgrade pip
if errorlevel 1 goto setup_error
echo [3/3] Installing required packages...
python -m pip install --only-binary=:all: -r requirements.txt
if errorlevel 1 goto setup_error
echo.
echo Starting ENACLASS...
python -m streamlit run app.py
if errorlevel 1 goto run_error
goto end
:no_python
echo Python was not found. Install Python 3.11 or newer, then retry.
pause
goto end
:setup_error
echo.
echo Package installation failed. Keep this window open and read the error above.
pause
goto end
:run_error
echo.
echo The application could not start. Keep this window open and read the error above.
pause
:end
