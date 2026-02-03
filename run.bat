@echo off
setlocal
pushd "%~dp0" || (echo pushd failed & pause & exit /b 1)

set "TOOL_DIR=%CD%\tool"

if not exist "%TOOL_DIR%\fill_template.ps1" (
  echo NOT FOUND: "%TOOL_DIR%\fill_template.ps1"
  pause
  popd
  exit /b 1
)

if not exist "%TOOL_DIR%\template.xlsx" (
  echo NOT FOUND: "%TOOL_DIR%\template.xlsx"
  echo Put template.xlsx in tool folder.
  pause
  popd
  exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass ^
  -File "%TOOL_DIR%\fill_template.ps1" ^
  -RawDir "%CD%" ^
  -TemplatePath "%TOOL_DIR%\template.xlsx" ^
  -DeleteSourceCsv

pause
popd
