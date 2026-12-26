@echo off
rem ----------------------------------------------------------------------
rem  AWS CloudWatch Logs Analysis Tool - CLI launcher
rem  Usage: Start-CLI.bat [Main.ps1 parameters]
rem  Example: Start-CLI.bat -InputPath "C:\logs" -SearchPattern "ERROR|Timeout" -Regex
rem  Without parameters, every CSV file in the input folder is analysed.
rem  Exit codes: 0=success 1=unexpected 2=input error 3=partial 4=Excel failed
rem              5=cancelled 6=environment
rem ----------------------------------------------------------------------
setlocal
set "CWL_PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "CWL_PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%CWL_PS%" (
  echo ERROR: Windows PowerShell 5.1 was not found: %CWL_PS%
  endlocal & exit /b 6
)
"%CWL_PS%" -NoProfile -NonInteractive -STA -ExecutionPolicy RemoteSigned -File "%~dp0Main.ps1" -Mode CLI %*
endlocal & exit /b %ERRORLEVEL%
