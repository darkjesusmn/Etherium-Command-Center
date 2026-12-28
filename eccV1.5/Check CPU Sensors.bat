@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "eccFile=%~dp0Tools\CheckCpuSensors.ps1"
set "eccHost=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
setlocal EnableDelayedExpansion
set "ERRORLEVEL="
set "TIME="
set "tick=!time: =0!"
set /a "begin=(1!tick:~0,2!-100)*3600000+(1!tick:~3,2!-100)*60000+(1!tick:~6,2!-100)*1000+(1!tick:~9,2!-100)*10" >nul
rem Reject non-hex input before echoing a parent. Separate cmd processes can share RANDOM seeds.
set "parent=!ECC_BOOTSTRAP_REQUEST!"
set "rest=!parent!"
for %%c in (0 1 2 3 4 5 6 7 8 9 a b c d e f) do set "rest=!rest:%%c=!"
if defined rest set "parent=none"
if "!parent:~31,1!"=="" set "parent=none"
if not "!parent:~32!"=="" set "parent=none"
set "ECC_BOOTSTRAP_REQUEST=unavailable"
set "newId=[guid]::NewGuid().ToString('N')"
set "eccPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "!eccPS!" for /f %%i in ('""!eccPS!" -NoProfile -NonInteractive -Command "!newId!""') do set "ECC_BOOTSTRAP_REQUEST=%%i"
set "link=source=Check CPU Sensors.bat request=!ECC_BOOTSTRAP_REQUEST! parent=!parent! attempt=1"
echo [DEBUG] !link! stage=validate target=Tools\CheckCpuSensors.ps1 route=Windows PowerShell
set "code=1"
set "result=refused"
if not exist "!eccFile!" (
    echo [ERROR] !link! Tools\CheckCpuSensors.ps1 was not found or is inaccessible. Check Read access and restore the matching ECC package before reopening Check CPU Sensors.bat.
    goto finish
)
if not exist "!eccHost!" (
    echo [ERROR] !link! Tools\CheckCpuSensors.ps1 requires Windows PowerShell. Check Windows installation and execution access before reopening Check CPU Sensors.bat.
    goto finish
)
echo [DEBUG] !link! stage=dispatch target=Tools\CheckCpuSensors.ps1
"!eccHost!" -NoProfile -ExecutionPolicy Bypass -File "!eccFile!"
set "code=!errorlevel!"
if not "!code!"=="0" (
    set "result=failed"
    echo [ERROR] !link! CheckCpuSensors.ps1 exited with code !code!, expected 0. Check Windows administrator approval, then open Logs\cpu-sensor-diagnostic.json and verify a fresh reading before rerunning Check CPU Sensors.bat.
    set "code=1"
) else (
    set "result=returned"
    echo [CONTEXT] !link! If Windows requested elevation, wait for the elevated diagnostic. Check the report for sensor availability.
)
:finish
if "!result!"=="refused" echo [CONTEXT] !link! Check CPU sensors refused before dispatch. Nothing started.
if "!result!"=="failed" echo [CONTEXT] !link! Check CPU sensors failed. Final effects unconfirmed. No automatic retry.
if "!code!"=="0" echo [CONTEXT] !link! Check CPU sensors result=!result!.
rem Console timing is local wall time at 10 ms resolution with one midnight rollover.
set "tick=!time: =0!"
set /a "ms=(1!tick:~0,2!-100)*3600000+(1!tick:~3,2!-100)*60000+(1!tick:~6,2!-100)*1000+(1!tick:~9,2!-100)*10-begin" >nul
if !ms! lss 0 set /a "ms+=86400000" >nul
echo [PERF] !link! result=!result! queueMs=0 executionMs=!ms! totalMs=!ms! retries=0 skipped=0 drops=0
exit /b !code!
