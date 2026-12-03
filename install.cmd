@echo off
setlocal EnableExtensions

set "QUIET=0"
if /I "%~1"=="--quiet" set "QUIET=1"
if /I "%~1"=="/q" set "QUIET=1"

set "SRC=%~dp0"
if "%SRC:~-1%"=="\" set "SRC=%SRC:~0,-1%"
set "DEST=%USERPROFILE%\.gemini\config\plugins\office-preview"

echo Installing Office ^& Document Preview to:
echo   %DEST%
echo.

if not exist "%DEST%" mkdir "%DEST%"
if errorlevel 1 (
  echo [ERROR] Failed to create target directory: %DEST%
  if "%QUIET%"=="0" pause
  exit /b 1
)

copy /Y "%SRC%\plugin.json" "%DEST%\plugin.json" >nul || goto :err
copy /Y "%SRC%\mcp_config.json" "%DEST%\mcp_config.json" >nul || goto :err
if exist "%SRC%\LICENSE" copy /Y "%SRC%\LICENSE" "%DEST%\LICENSE" >nul || goto :err
if exist "%SRC%\README.md" copy /Y "%SRC%\README.md" "%DEST%\README.md" >nul || goto :err

robocopy "%SRC%\assets" "%DEST%\assets" /E /NFL /NDL /NJH /NJS /NC /NS /NP >nul
if errorlevel 8 goto :err

robocopy "%SRC%\dist" "%DEST%\dist" /E /NFL /NDL /NJH /NJS /NC /NS /NP >nul
if errorlevel 8 goto :err

robocopy "%SRC%\rules" "%DEST%\rules" /E /NFL /NDL /NJH /NJS /NC /NS /NP >nul
if errorlevel 8 goto :err

robocopy "%SRC%\skills" "%DEST%\skills" /E /NFL /NDL /NJH /NJS /NC /NS /NP >nul
if errorlevel 8 goto :err

if not exist "%DEST%\scripts" mkdir "%DEST%\scripts"
copy /Y "%SRC%\scripts\mcp-server.mjs" "%DEST%\scripts\mcp-server.mjs" >nul || goto :err
copy /Y "%SRC%\scripts\native-renderer.mjs" "%DEST%\scripts\native-renderer.mjs" >nul || goto :err

echo [OK] Installed successfully!
echo Open Antigravity -^> Customizations -^> Installed to see "Office & Document Preview".
echo.
if "%QUIET%"=="0" pause
exit /b 0

:err
echo [ERROR] Installation failed while copying plugin files.
if "%QUIET%"=="0" pause
exit /b 1