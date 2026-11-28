@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "VENV_PY=%~dp0venv\Scripts\python.exe"
if not exist "%VENV_PY%" (
  echo [ERROR] Project virtual environment Python was not found:
  echo         %VENV_PY%
  pause
  exit /b 1
)

"%VENV_PY%" -c "import pytest" >nul 2>&1
if errorlevel 1 (
  echo [ERROR] pytest is not installed in the project venv.
  echo         Daily use does not need pytest. To run tests only, install it with:
  echo         venv\Scripts\python.exe -m pip install -r requirements-dev.txt
  echo         Nothing is installed automatically.
  pause
  exit /b 2
)

rem Default: the public gate. Tests that need the owner's private reference workbook
rem are reported as deselected, never as passing.
rem Optional: Run_Tests.bat --all   (only when the private workbook really exists)
set "SAMPLE=%~dp0data\input\Book2_AI_V4_2_Monitored.xlsx"
if /I "%~1"=="--all" (
  if not exist "%SAMPLE%" (
    echo [ERROR] --all was requested but the private reference workbook is missing:
    echo         %SAMPLE%
    echo         Run without --all to execute the public gate instead.
    pause
    exit /b 3
  )
  echo Running the FULL suite because the private reference workbook is present.
  "%VENV_PY%" -m pytest tests -o addopts="" -q -ra
) else (
  echo Running the public gate: private-workbook tests are deselected and are NOT
  echo counted as successes.
  "%VENV_PY%" -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
)
set "EXITCODE=%ERRORLEVEL%"
echo.
if not "%EXITCODE%"=="0" (
  echo [RESULT] exit code %EXITCODE% - the gate did not pass.
) else (
  echo [RESULT] exit code 0 - the executed tests passed; deselected tests are not successes.
)
pause
exit /b %EXITCODE%
