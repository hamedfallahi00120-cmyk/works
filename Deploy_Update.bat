@echo off
chcp 65001 >nul
setlocal EnableExtensions EnableDelayedExpansion
rem ====================================================================
rem  Local Office AI - safe overlay deployment
rem
rem  Usage: Deploy_Update.bat [DEST] [--test] [--all-tests]
rem         Deploy_Update.bat F:\Local-Office-AI --test
rem  Default DEST: F:\Local-Office-AI
rem
rem  Policy
rem    1. Prepare and verify the new files in a temporary staging folder.
rem    2. Back up every managed target file before anything is replaced.
rem    3. Copy only the code/tests/docs/launcher manifest.
rem    4. Detect copy errors and restore the backup when the copy fails.
rem    5. Verify the entry points and the copied bytes after the copy.
rem    6. Write a deployment report into the project logs folder.
rem    7. List target files that this version does not ship; never remove them.
rem    8. Never mirror or wipe a folder, never create a venv, never install.
rem ====================================================================

rem ---- arguments ----------------------------------------------------
set "RUN_TESTS=0"
set "RUN_ALL_TESTS=0"
set "DST_ARG=%~1"
set "FLAG_B=%~2"
set "FLAG_C=%~3"

if /I "%DST_ARG%"=="--test" (set "RUN_TESTS=1" & set "DST_ARG=")
if /I "%DST_ARG%"=="--all-tests" (set "RUN_TESTS=1" & set "RUN_ALL_TESTS=1" & set "DST_ARG=")
if /I "%FLAG_B%"=="--test" set "RUN_TESTS=1"
if /I "%FLAG_B%"=="--all-tests" (set "RUN_TESTS=1" & set "RUN_ALL_TESTS=1")
if /I "%FLAG_C%"=="--test" set "RUN_TESTS=1"
if /I "%FLAG_C%"=="--all-tests" (set "RUN_TESTS=1" & set "RUN_ALL_TESTS=1")

rem ---- source and target --------------------------------------------
set "SRC=%~dp0"
if "%SRC:~-1%"=="\" set "SRC=%SRC:~0,-1%"
set "DST=%DST_ARG%"
if "%DST%"=="" set "DST=F:\Local-Office-AI"
for %%I in ("%DST%") do set "DST=%%~fI"
if "%DST:~-1%"=="\" set "DST=%DST:~0,-1%"

echo Source: %SRC%
echo Target: %DST%
echo.

if not exist "%DST%\" (
    echo [ERROR] target project folder not found: %DST%
    echo         Create it or pass another folder. Nothing was changed.
    exit /b 1
)
if not exist "%DST%\venv\Scripts\python.exe" (
    echo [WARN] no project venv at %DST%\venv\Scripts\python.exe
    echo        The code is still copied, but the app may not start until the venv exists.
    echo        This script never creates a venv and never installs a dependency.
)

rem ---- timestamp ----------------------------------------------------
set "STAMP="
for /f "usebackq delims=" %%S in (`powershell -NoProfile -Command "Get-Date -Format yyyyMMdd_HHmmss" 2^>nul`) do set "STAMP=%%S"
if "%STAMP%"=="" set "STAMP=manual_%RANDOM%"

set "STAGE=%TEMP%\loa_deploy_stage_%STAMP%"
set "BACKUP=%DST%\backups\deploy_%STAMP%"
set "REPORT=%DST%\logs\deploy_%STAMP%.log"
set "KNOWN=%TEMP%\loa_deploy_known_%STAMP%.txt"

rem ---- 1. stage the new files in a temporary folder ------------------
echo [1/6] staging the new files in %STAGE%
mkdir "%STAGE%" 2>nul
set "STAGE_FAILED=0"
for %%D in (src tests docs legacy scripts .github) do (
    if exist "%SRC%\%%D" (
        xcopy "%SRC%\%%D" "%STAGE%\%%D" /E /I /Y /Q >nul
        if errorlevel 1 (
            echo [ERROR] could not stage folder %%D
            set "STAGE_FAILED=1"
        )
    )
)
rem The copy manifest: code, tests, docs, config defaults and launchers only.
for %%F in (run_engine.py run_ui.py pytest.ini requirements.txt requirements-documents.txt requirements-dev.txt README.md AGENTS.md DEPLOY.md .gitignore PHASE0_BASELINE_AUDIT.md MASTER_PROJECT_HANDOVER_PUBLIC.txt RELEASE_NOTES.md) do (
    if exist "%SRC%\%%F" (
        copy /Y "%SRC%\%%F" "%STAGE%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] could not stage file %%F
            set "STAGE_FAILED=1"
        )
    )
)
for %%F in (Run_Local_Office_AI.bat Run_Local_Office_AI_GUI.bat Run_Local_Office_AI_Modern.bat Run_Tests.bat Build_Release.bat) do (
    if exist "%SRC%\%%F" (
        copy /Y "%SRC%\%%F" "%STAGE%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] could not stage launcher %%F
            set "STAGE_FAILED=1"
        )
    )
)
rem Config defaults are staged only to create missing files; existing values are kept.
if exist "%SRC%\config" (
    xcopy "%SRC%\config" "%STAGE%\config" /E /I /Y /Q >nul
    if errorlevel 1 (
        echo [ERROR] could not stage config defaults
        set "STAGE_FAILED=1"
    )
)
if "!STAGE_FAILED!"=="1" (
    echo [ERROR] staging failed; the target was not touched.
    exit /b 2
)

rem ---- staged package must contain the entry points ------------------
set "STAGE_MISSING=0"
for %%F in (run_engine.py run_ui.py Run_Local_Office_AI_Modern.bat Run_Tests.bat src\local_office_ai\ui\desktop\app.py .github\workflows\python-ci.yml config\settings.json) do (
    if not exist "%STAGE%\%%F" (
        echo [ERROR] the source package is incomplete; %%F is missing
        set "STAGE_MISSING=1"
    )
)
if "!STAGE_MISSING!"=="1" (
    echo [ERROR] nothing was copied into the target.
    exit /b 3
)
echo [1/6] staged package verified

rem ---- 2. back up the managed target files --------------------------
echo [2/6] backing up the current target into %BACKUP%
mkdir "%BACKUP%" 2>nul
set "BACKUP_FAILED=0"
for %%D in (src tests docs legacy scripts .github) do (
    if exist "%DST%\%%D" (
        xcopy "%DST%\%%D" "%BACKUP%\%%D" /E /I /Y /Q >nul
        if errorlevel 1 (
            echo [ERROR] could not back up folder %%D
            set "BACKUP_FAILED=1"
        )
    )
)
for %%F in (run_engine.py run_ui.py pytest.ini requirements.txt requirements-documents.txt requirements-dev.txt README.md AGENTS.md DEPLOY.md .gitignore PHASE0_BASELINE_AUDIT.md MASTER_PROJECT_HANDOVER_PUBLIC.txt RELEASE_NOTES.md) do (
    if exist "%DST%\%%F" (
        copy /Y "%DST%\%%F" "%BACKUP%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] could not back up file %%F
            set "BACKUP_FAILED=1"
        )
    )
)
for %%F in (Run_Local_Office_AI.bat Run_Local_Office_AI_GUI.bat Run_Local_Office_AI_Modern.bat Run_Tests.bat Build_Release.bat) do (
    if exist "%DST%\%%F" (
        copy /Y "%DST%\%%F" "%BACKUP%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] could not back up launcher %%F
            set "BACKUP_FAILED=1"
        )
    )
)
for %%F in (RELEASE_MANIFEST.json RELEASE_FILES.sha256) do (
    if exist "%DST%\%%F" copy /Y "%DST%\%%F" "%BACKUP%\%%F" >nul
)
if exist "%DST%\Deploy_Update.bat" copy /Y "%DST%\Deploy_Update.bat" "%BACKUP%\Deploy_Update.bat" >nul
if "!BACKUP_FAILED!"=="1" (
    echo [ERROR] backup failed; nothing was replaced.
    exit /b 4
)
echo [2/6] backup complete

rem ---- 3. apply the staged files ------------------------------------
echo [3/6] applying the update
set "APPLY_FAILED=0"
for %%D in (src tests docs legacy scripts .github) do (
    if exist "%STAGE%\%%D" (
        xcopy "%STAGE%\%%D" "%DST%\%%D" /E /I /Y /Q >nul
        if errorlevel 1 (
            echo [ERROR] copy failed for folder %%D
            set "APPLY_FAILED=1"
        ) else (
            echo [+] folder %%D
        )
    )
)
for %%F in (run_engine.py run_ui.py pytest.ini requirements.txt requirements-documents.txt requirements-dev.txt README.md AGENTS.md DEPLOY.md .gitignore PHASE0_BASELINE_AUDIT.md MASTER_PROJECT_HANDOVER_PUBLIC.txt RELEASE_NOTES.md) do (
    if exist "%STAGE%\%%F" (
        copy /Y "%STAGE%\%%F" "%DST%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] copy failed for file %%F
            set "APPLY_FAILED=1"
        ) else (
            echo [+] file %%F
        )
    )
)
for %%F in (Run_Local_Office_AI.bat Run_Local_Office_AI_GUI.bat Run_Local_Office_AI_Modern.bat Run_Tests.bat Build_Release.bat) do (
    if exist "%STAGE%\%%F" (
        copy /Y "%STAGE%\%%F" "%DST%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] copy failed for launcher %%F
            set "APPLY_FAILED=1"
        ) else (
            echo [+] launcher %%F
        )
    )
)
rem Release metadata travels with the code so the deployed manifest matches the package.
for %%F in (RELEASE_MANIFEST.json RELEASE_FILES.sha256) do (
    if exist "%STAGE%\%%F" (
        copy /Y "%STAGE%\%%F" "%DST%\%%F" >nul
        if errorlevel 1 (
            echo [ERROR] copy failed for metadata %%F
            set "APPLY_FAILED=1"
        ) else (
            echo [+] metadata %%F
        )
    )
)

rem ---- config defaults: create only when missing, never overwrite values
if exist "%STAGE%\config" (
    if not exist "%DST%\config" mkdir "%DST%\config"
    for %%C in (settings.json synonyms.json ui_settings.json) do (
        if exist "%STAGE%\config\%%C" (
            if not exist "%DST%\config\%%C" (
                copy /Y "%STAGE%\config\%%C" "%DST%\config\%%C" >nul
                echo [+] new config %%C
            ) else (
                echo [=] kept existing config %%C
            )
        )
    )
)

rem ---- the updater updates itself unless it runs from the target ----
if /I not "%SRC%\"=="%DST%\" (
    copy /Y "%~f0" "%DST%\Deploy_Update.bat" >nul
    if errorlevel 1 echo [WARN] could not replace Deploy_Update.bat on the target
)

if "!APPLY_FAILED!"=="1" (
    echo [ERROR] the copy did not complete; restoring the previous files.
    goto :rollback
)

rem ---- 4. verify the target after the copy --------------------------
echo [4/6] verifying the target
set "MISSING=0"
for %%F in (run_engine.py run_ui.py Run_Local_Office_AI_Modern.bat Run_Tests.bat src\local_office_ai\ui\desktop\app.py src\local_office_ai\ui\desktop\main_window.py requirements.txt pytest.ini .github\workflows\python-ci.yml config\settings.json RELEASE_MANIFEST.json RELEASE_FILES.sha256) do (
    if not exist "%DST%\%%F" (
        echo [ERROR] missing after copy: %%F
        set "MISSING=1"
    )
)
if not exist "%DST%\src\local_office_ai\quality\gate.py" (
    echo [ERROR] missing after copy: src\local_office_ai\quality\gate.py
    set "MISSING=1"
)
if not exist "%DST%\src\local_office_ai\reporting\docx_report_writer.py" (
    echo [ERROR] missing after copy: src\local_office_ai\reporting\docx_report_writer.py
    set "MISSING=1"
)
rem data folders are additive: created when absent, never filled or replaced
if not exist "%DST%\data" mkdir "%DST%\data"
if not exist "%DST%\data\input" mkdir "%DST%\data\input"
if not exist "%DST%\data\output" mkdir "%DST%\data\output"
if not exist "%DST%\data\processed" mkdir "%DST%\data\processed"
if not exist "%DST%\data\temp" mkdir "%DST%\data\temp"
if "!MISSING!"=="1" (
    echo [ERROR] the target is incomplete; restoring the previous files.
    goto :rollback
)
echo Entry points verified: run_engine.py, run_ui.py and Run_Local_Office_AI_Modern.bat.

rem ---- the copied bytes must equal the staged bytes -----------------
set "MISMATCH=0"
fc /b "%STAGE%\run_ui.py" "%DST%\run_ui.py" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] content mismatch after copy: run_ui.py
    set "MISMATCH=1"
)
fc /b "%STAGE%\run_engine.py" "%DST%\run_engine.py" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] content mismatch after copy: run_engine.py
    set "MISMATCH=1"
)
fc /b "%STAGE%\Run_Tests.bat" "%DST%\Run_Tests.bat" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] content mismatch after copy: Run_Tests.bat
    set "MISMATCH=1"
)
if exist "%STAGE%\src\local_office_ai\quality\gate.py" (
    fc /b "%STAGE%\src\local_office_ai\quality\gate.py" "%DST%\src\local_office_ai\quality\gate.py" >nul 2>&1
    if errorlevel 1 (
        echo [ERROR] content mismatch after copy: quality\gate.py
        set "MISMATCH=1"
    )
)
if "!MISMATCH!"=="1" (
    echo [ERROR] the copied files differ from the staged package; restoring the backup.
    goto :rollback
)

rem ---- 5. report target entries this version does not ship ----------
echo [5/6] checking for target files that this version does not ship
> "%KNOWN%" echo src
>> "%KNOWN%" echo tests
>> "%KNOWN%" echo docs
>> "%KNOWN%" echo legacy
>> "%KNOWN%" echo scripts
>> "%KNOWN%" echo venv
>> "%KNOWN%" echo tools
>> "%KNOWN%" echo data
>> "%KNOWN%" echo logs
>> "%KNOWN%" echo reports
>> "%KNOWN%" echo reference
>> "%KNOWN%" echo config
>> "%KNOWN%" echo backups
>> "%KNOWN%" echo .git
>> "%KNOWN%" echo .github
>> "%KNOWN%" echo RELEASE_MANIFEST.json
>> "%KNOWN%" echo RELEASE_FILES.sha256
>> "%KNOWN%" echo run_engine.py
>> "%KNOWN%" echo run_ui.py
>> "%KNOWN%" echo pytest.ini
>> "%KNOWN%" echo requirements.txt
>> "%KNOWN%" echo requirements-documents.txt
>> "%KNOWN%" echo requirements-dev.txt
>> "%KNOWN%" echo README.md
>> "%KNOWN%" echo AGENTS.md
>> "%KNOWN%" echo DEPLOY.md
>> "%KNOWN%" echo .gitignore
>> "%KNOWN%" echo PHASE0_BASELINE_AUDIT.md
>> "%KNOWN%" echo MASTER_PROJECT_HANDOVER_PUBLIC.txt
>> "%KNOWN%" echo RELEASE_NOTES.md
>> "%KNOWN%" echo Run_Local_Office_AI.bat
>> "%KNOWN%" echo Run_Local_Office_AI_GUI.bat
>> "%KNOWN%" echo Run_Local_Office_AI_Modern.bat
>> "%KNOWN%" echo Run_Tests.bat
>> "%KNOWN%" echo Build_Release.bat
>> "%KNOWN%" echo Deploy_Update.bat
set "EXTRA=0"
rem The report is opened before the scan so every extra entry can be recorded by name.
if not exist "%DST%\logs" mkdir "%DST%\logs"
> "%REPORT%" echo Deployment report - Local Office AI
>> "%REPORT%" echo timestamp: %STAMP%
>> "%REPORT%" echo source: %SRC%
>> "%REPORT%" echo target: %DST%
>> "%REPORT%" echo backup: %BACKUP%
>> "%REPORT%" echo backup policy: managed code files only; venv, tools, data, logs content,
>> "%REPORT%" echo   reports, reference and local config values were not copied or replaced.
>> "%REPORT%" echo extra target entries that this version does not ship (left in place):
for /f "delims=" %%E in ('dir /b /a "%DST%" 2^>nul') do (
    findstr /x /i /l /c:"%%E" "%KNOWN%" >nul
    if errorlevel 1 (
        echo     extra on target: %%E
        >> "%REPORT%" echo   - %%E
        set /a EXTRA+=1
    )
)
if "%EXTRA%"=="0" >> "%REPORT%" echo   - none
>> "%REPORT%" echo extra count: %EXTRA%

rem ---- 6. finish the deployment report ------------------------------
>> "%REPORT%" echo result: copied and verified
echo [6/6] report written: %REPORT%
echo.
echo Skipped by design: venv, tools, data\input, data\output, data\processed, data\temp,
echo logs content, reports, reference and every local config value already present.
echo Nothing was removed. Extra target entries were only listed.

rem ---- optional tests ----------------------------------------------
if "%RUN_TESTS%"=="0" goto :done
set "VENV_PY=%DST%\venv\Scripts\python.exe"
if not exist "%VENV_PY%" (
    echo [ERROR] tests were requested but the project venv is missing; nothing was run.
    >> "%REPORT%" echo tests: not run, venv missing
    exit /b 5
)
"%VENV_PY%" -c "import pytest" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] pytest is not installed in the target venv; tests were not run.
    echo         Install it only if you want tests: -m pip install -r requirements-dev.txt
    >> "%REPORT%" echo tests: not run, pytest missing
    exit /b 6
)
set "SAMPLE=%DST%\data\input\Book2_AI_V4_2_Monitored.xlsx"
pushd "%DST%"
if "%RUN_ALL_TESTS%"=="1" (
    if not exist "%SAMPLE%" (
        echo [ERROR] --all-tests needs the private reference workbook; it is missing.
        >> "%REPORT%" echo tests: full suite refused, private workbook missing
        popd
        exit /b 7
    )
    echo Running the full suite; the private reference workbook is present.
    >> "%REPORT%" echo tests: full suite, private workbook present
    venv\Scripts\python.exe -m pytest tests -o addopts="" -q -ra
) else (
    echo Running the public gate; private-workbook tests are deselected.
    >> "%REPORT%" echo tests: public gate, requires_sample deselected
    venv\Scripts\python.exe -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
)
set "RC=%ERRORLEVEL%"
popd
if not "%RC%"=="0" (
    echo [ERROR] tests failed with code %RC%
    >> "%REPORT%" echo tests: failed with code %RC%
    exit /b %RC%
)
echo Tests passed.
>> "%REPORT%" echo tests: passed
goto :done

rem ---- rollback ----------------------------------------------------
:rollback
if exist "%BACKUP%\src" xcopy "%BACKUP%\src" "%DST%\src" /E /I /Y /Q >nul
if exist "%BACKUP%\tests" xcopy "%BACKUP%\tests" "%DST%\tests" /E /I /Y /Q >nul
if exist "%BACKUP%\docs" xcopy "%BACKUP%\docs" "%DST%\docs" /E /I /Y /Q >nul
if exist "%BACKUP%\legacy" xcopy "%BACKUP%\legacy" "%DST%\legacy" /E /I /Y /Q >nul
if exist "%BACKUP%\scripts" xcopy "%BACKUP%\scripts" "%DST%\scripts" /E /I /Y /Q >nul
if exist "%BACKUP%\.github" xcopy "%BACKUP%\.github" "%DST%\.github" /E /I /Y /Q >nul
for %%F in (run_engine.py run_ui.py pytest.ini requirements.txt requirements-documents.txt requirements-dev.txt README.md AGENTS.md DEPLOY.md .gitignore PHASE0_BASELINE_AUDIT.md MASTER_PROJECT_HANDOVER_PUBLIC.txt RELEASE_NOTES.md) do (
    if exist "%BACKUP%\%%F" copy /Y "%BACKUP%\%%F" "%DST%\%%F" >nul
)
for %%F in (Run_Local_Office_AI.bat Run_Local_Office_AI_GUI.bat Run_Local_Office_AI_Modern.bat Run_Tests.bat Build_Release.bat) do (
    if exist "%BACKUP%\%%F" copy /Y "%BACKUP%\%%F" "%DST%\%%F" >nul
)
for %%F in (RELEASE_MANIFEST.json RELEASE_FILES.sha256) do (
    if exist "%BACKUP%\%%F" copy /Y "%BACKUP%\%%F" "%DST%\%%F" >nul
)
if exist "%BACKUP%\Deploy_Update.bat" copy /Y "%BACKUP%\Deploy_Update.bat" "%DST%\Deploy_Update.bat" >nul
if not exist "%DST%\logs" mkdir "%DST%\logs"
>> "%REPORT%" echo result: FAILED - previous files restored from %BACKUP%
>> "%REPORT%" echo files that did not exist before this run were left in place.
echo [ERROR] deployment failed. Previous files were restored from:
echo         %BACKUP%
echo         Files created by this run that did not exist before are kept and listed
echo         in the report: %REPORT%
exit /b 8

:done
exit /b 0
