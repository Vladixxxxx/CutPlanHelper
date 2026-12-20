@echo off
setlocal EnableExtensions
pushd "%~dp0"
echo CutPlanHelper isolated startup check
echo Current Windows version:
ver
echo.
if not exist "%~dp0CutPlanHelper.exe" (
  echo ERROR: CutPlanHelper.exe must be beside this script.
  popd
  exit /b 2
)
start "" /wait "%~dp0CutPlanHelper.exe" --self-test "%~dp0self-test.json"
set "RESULT=%ERRORLEVEL%"
echo.
if "%RESULT%"=="0" (
  echo PASS: isolated startup and GUI checks completed.
) else (
  echo FAIL: see self-test.json for details.
)
echo Report: "%~dp0self-test.json"
echo Windows 7 SP1 x64 is confirmed ONLY when the report also has:
echo "native_windows7_sp1_x64": true
popd
if /i not "%~1"=="--no-pause" pause
exit /b %RESULT%
