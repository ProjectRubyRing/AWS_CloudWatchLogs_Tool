@echo off
rem ----------------------------------------------------------------------
rem  AWS CloudWatch Logs Analysis Tool - GUI launcher
rem  This file is ASCII only: other encodings can break on some code pages.
rem  Japanese messages are shown by PowerShell (docs\messages\*.txt).
rem
rem  -ExecutionPolicy RemoteSigned applies to this process only and does not
rem  change the Windows setting. A policy set by Group Policy always wins.
rem ----------------------------------------------------------------------
setlocal
set "CWL_PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "CWL_PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%CWL_PS%" goto :nops
if not exist "%~dp0Main.ps1" goto :nomain

rem  Files dropped onto this BAT arrive as plain paths. They are handed over in a
rem  variable, because "-File" cannot receive a list.
set "CWL_DROP="
if "%~1"=="" goto :start
set "CWL_FIRST=%~1"
if "%CWL_FIRST:~0,1%"=="-" goto :start
set CWL_DROP=%*
title AWS CloudWatch Logs Analysis Tool
"%CWL_PS%" -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0Main.ps1" -Mode GUI
goto :done

:start
title AWS CloudWatch Logs Analysis Tool
echo Starting AWS CloudWatch Logs Analysis Tool...
"%CWL_PS%" -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0Main.ps1" -Mode GUI %*

:done
set "CWL_EXIT=%ERRORLEVEL%"
if "%CWL_EXIT%"=="0" goto :end

echo.
echo The tool ended with exit code %CWL_EXIT%.
set "CWL_HELP=%~dp0docs\messages\start-failed.txt"
"%CWL_PS%" -NoProfile -Command "try { [Console]::OutputEncoding = if ([Text.Encoding]::Default.CodePage -in 932, 65001) { [Text.Encoding]::Default } else { New-Object Text.UTF8Encoding $false } } catch {}; if (Test-Path -LiteralPath $env:CWL_HELP) { Get-Content -LiteralPath $env:CWL_HELP -Encoding UTF8 }; Get-ExecutionPolicy -List | Out-String"
if not defined CWL_NOPAUSE pause
goto :end

:nops
echo ERROR: Windows PowerShell 5.1 was not found: %CWL_PS%
set "CWL_EXIT=6"
if not defined CWL_NOPAUSE pause
goto :end

:nomain
echo ERROR: Main.ps1 was not found next to this file: %~dp0
set "CWL_EXIT=6"
if not defined CWL_NOPAUSE pause

:end
endlocal & exit /b %CWL_EXIT%
