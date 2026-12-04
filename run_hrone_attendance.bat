@echo off
setlocal

REM =====================================================
REM HRONE Attendance Report - Scheduled Run
REM Supports: --shift day  OR  --shift night
REM =====================================================

REM Always run from the folder containing this BAT file
cd /d "%~dp0"

REM Conda configuration
set "CONDA_ACTIVATE=C:\Users\VN\AppData\Local\miniconda3-pbe\Scripts\activate.bat"
set "CONDA_ENV=hrone_attn"

REM Python script
set "PYTHON_FILE=attendance_report.py"

REM Create a logs folder beside this BAT file
set "LOG_DIR=%~dp0logs"
if not exist "%LOG_DIR%" mkdir "%LOG_DIR%"
set "LOG_FILE=%LOG_DIR%\attendance_report.log"

REM Run everything through the log, including errors
call :run %* >> "%LOG_FILE%" 2>&1
set "RUN_EXIT_CODE=%ERRORLEVEL%"

REM Return the same exit code to Windows Task Scheduler
exit /b %RUN_EXIT_CODE%


:run
echo.
echo =====================================================
echo Attendance report started: %date% %time%
echo Project folder: %CD%
echo Arguments: %*
echo =====================================================

REM Check that the Conda activation script exists
if not exist "%CONDA_ACTIVATE%" (
    echo ERROR: Conda activation script not found:
    echo %CONDA_ACTIVATE%
    exit /b 1
)

REM Check that the Python script exists
if not exist "%PYTHON_FILE%" (
    echo ERROR: Python file not found: %PYTHON_FILE%
    exit /b 1
)

REM Check that a shift argument was supplied
if "%~1"=="" (
    echo ERROR: No shift argument supplied.
    echo Expected: --shift day  OR  --shift night
    exit /b 1
)

REM Activate the Conda environment
call "%CONDA_ACTIVATE%" "%CONDA_ENV%"
if errorlevel 1 (
    echo ERROR: Could not activate Conda environment: %CONDA_ENV%
    exit /b 1
)

echo Conda environment activated: %CONDA_ENV%
echo Python executable:
where python
python --version

echo.
echo Running: python "%PYTHON_FILE%" %*
python "%PYTHON_FILE%" %*
set "PYTHON_EXIT_CODE=%ERRORLEVEL%"

echo.
if "%PYTHON_EXIT_CODE%"=="0" (
    echo RESULT: SUCCESS
) else (
    echo RESULT: FAILED - Python exit code: %PYTHON_EXIT_CODE%
)
echo Attendance report finished: %date% %time%
echo =====================================================

exit /b %PYTHON_EXIT_CODE%
