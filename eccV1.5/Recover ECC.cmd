@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "ERRORLEVEL="
set "root=%~dp0"
set "pending=%root%Backups\EccUpdates\Pending.txt"
set "ps=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
set "code=1"
echo ECC interrupted update recovery
echo Folder: "%root%"
echo.
if not "%root:~1,2%"==":\" goto wrongFolder
if not exist "%root%Start ECC Preview.exe" goto wrongFolder
if not exist "%root%Tools\Recover-EccUpdate.ps1" goto wrongFolder
if not exist "%pending%" goto noPending
if exist "%pending%\" goto failed
if not exist "%ps%" goto missingTools
if not exist "%SystemRoot%\System32\choice.exe" goto missingTools

echo If the updater is still running, choose N and wait for it to finish.
echo Before continuing, close ECC, its launcher and all game servers.
echo Recovery checks the backup, restores previous files and tries to reopen ECC.
echo Changes made since the backup may be overwritten.
echo Keep Pending.txt and the backup in place.
echo.
"%SystemRoot%\System32\choice.exe" /C YN /M "Recover the interrupted update now?"
if not "%errorlevel%"=="1" goto cancelled
if not exist "%pending%" goto noPending

echo Recovering ECC. Leave this window open until recovery finishes.
"%ps%" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%root%Tools\Recover-EccUpdate.ps1" -Verbose
set "code=%errorlevel%"
if not "%code%"=="0" goto failed
if exist "%pending%" goto failed
echo Recovery finished. Check that ECC opened and verify your profiles and settings.
goto history

:failed
if "%code%"=="0" set "code=1"
echo Recovery could not be confirmed. Check the errors above.
if exist "%pending%" echo Keep Pending.txt and the backup intact. Check folder access and close any programs using ECC files.
if not exist "%pending%" echo The restore may have finished. Check whether ECC reopened before starting it manually.
:history
echo Update history, if available: "%root%Backups\EccUpdates\History.jsonl"
echo Startup log: "%root%Logs\Startup\Preview.log"
goto finish

:wrongFolder
echo Run this file beside Start ECC Preview.exe in a complete local portable ECC folder.
echo Check that Tools\Recover-EccUpdate.ps1 is present.
goto finish

:missingTools
echo Windows PowerShell 5.1 and choice.exe are required. Nothing was started.
goto finish

:noPending
echo No pending update was found. Nothing was restored.
set "code=0"
goto finish

:cancelled
echo Recovery cancelled. Nothing was restored.
set "code=2"

:finish
pause
exit /b %code%
