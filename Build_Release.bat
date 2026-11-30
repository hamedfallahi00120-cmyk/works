@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem Rebuild the integrated release ZIP with the project interpreter.
rem The package is written to .\dist together with its .sha256 sidecar.
rem No dependency is installed and no environment is created by this script.
rem
rem The build refuses to run without test evidence for the exact HEAD commit.
rem Use:  Build_Release.bat --test-evidence-from-ci
rem Verify a package with the --verify switch and --require-ci-evidence.
rem See docs\RELEASE_INTEGRITY.md.

set "VENV_PY=%~dp0venv\Scripts\python.exe"
if not exist "%VENV_PY%" (
  echo [ERROR] Project virtual environment Python was not found:
  echo         %VENV_PY%
  pause
  exit /b 1
)

echo Building the release package into "%~dp0dist"
"%VENV_PY%" "%~dp0scripts\build_release.py" --output-dir "%~dp0dist" %*
set "EXITCODE=%ERRORLEVEL%"
if not "%EXITCODE%"=="0" echo [HINT] build refused or verification failed; see docs\RELEASE_INTEGRITY.md
echo.
pause
exit /b %EXITCODE%
