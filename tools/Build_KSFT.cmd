@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Sync-KSFT-VBA.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   %SCRIPT%
    echo.
    pause
    exit /b 1
)

rem Usage: Build_KSFT.cmd [Development^|Production] [workbook path]
rem Builds an .xlsm from src\workbook\SFT_Template.xlsx and imports the VBA
rem components that tools\vba-projects.json lists for the mode, the worksheet
rem and ThisWorkbook code included. Defaults: Development, and
rem test-results\K-SFT_<Mode>.xlsm. It runs no test and records no Excel run:
rem for that, use Record-KSFT-ExcelRun.cmd.
set "MODE=%~1"
if not defined MODE set "MODE=Development"
if /i "%MODE%"=="Development" (
    set "MODE=Development"
) else if /i "%MODE%"=="Production" (
    set "MODE=Production"
) else (
    echo ERROR: the mode must be Development or Production, not "%MODE%".
    echo.
    pause
    exit /b 1
)

set "WORKBOOK=%~2"
if not defined WORKBOOK set "WORKBOOK=%CD%\test-results\K-SFT_%MODE%.xlsm"
for %%I in ("%WORKBOOK%") do set "WORKBOOK=%%~fI"

echo K-SFT workbook build
echo.
echo Repository:
echo   %CD%
echo Mode:
echo   %MODE%
echo Workbook to create:
echo   %WORKBOOK%
echo.

if exist "%WORKBOOK%" (
    echo A file of that name exists and will be replaced.
    choice /c YN /m "Replace it"
    if errorlevel 2 (
        echo.
        echo NOT CHANGED: the workbook was not built.
        echo.
        pause
        exit /b 2
    )
    echo.
)

for %%I in ("%WORKBOOK%") do if not exist "%%~dpI" mkdir "%%~dpI"

echo Building the workbook from src\workbook\SFT_Template.xlsx and
echo importing the %MODE% modules...
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -WorkbookPath "%WORKBOOK%" -RepoRoot "%REPO_ROOT%" -FromTemplate -Mode %MODE% -IncludeSheets
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo SUCCESS: the workbook is built:
    echo   %WORKBOOK%
    echo Open it, enable macros, and compile the project ^(Debug ^> Compile^).
) else if "%RC%"=="2" (
    echo NOT CHANGED: nothing was imported; the workbook was not changed.
) else (
    echo FAILED: the build returned exit code %RC%.
)
echo.
pause
exit /b %RC%
