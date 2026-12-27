@echo off
title Support Hub update
cd /d "%~dp0"
if not exist "Files\Setup.ps1" (
  echo Please extract the whole zip first: right-click it and choose Extract All.
  pause
  exit /b 1
)
set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if exist "%PWSH%" goto run
for /f "delims=" %%P in ('where pwsh 2^>nul') do set "PWSH=%%P"
if exist "%PWSH%" goto run
echo Installing PowerShell 7 from Microsoft...
winget install --id Microsoft.PowerShell --source winget
set "PWSH=%ProgramFiles%\PowerShell\7\pwsh.exe"
if exist "%PWSH%" goto run
echo.
echo PowerShell 7 could not be found. Install it from the Microsoft Store, then double-click this file again.
pause
exit /b 1
:run
"%PWSH%" -NoProfile -ExecutionPolicy Bypass -File "Files\Setup.ps1" -Update
echo.
pause
