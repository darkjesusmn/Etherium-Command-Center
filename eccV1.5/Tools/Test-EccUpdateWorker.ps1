#requires -Version 5.1
[CmdletBinding()]param([switch]$SlowShutdown)
$ErrorActionPreference='Stop'
$fixture=Join-Path $PSScriptRoot ('worker-'+[guid]::NewGuid().ToString('N'))
$app="$fixture\Portable ECC $([char]0x00e9)$([char]0x6e2c)"
$store="$app\Backups\EccUpdates"
$dll="$app\Desktop\Host\bin\Portable\Ecc.Desktop.dll"
$settings="$app\Config\settings.json"
$worker="$app\Tools\EccUpdateWorker.ps1"
$stage="$app\Requirements\Updates"
function Get-WorkerFixtureFailure([string]$Token){
    $status=Get-Content -Raw -LiteralPath "$stage\$Token\Progress.json" | ConvertFrom-Json
    $events=Get-Content -LiteralPath "$store\History.jsonl" | ConvertFrom-Json | Where-Object request -EQ $status.request
    $errors=@($events | Where-Object level -EQ ERROR)
    if($errors.Count -ne 1 -or $errors[0].message -cne $status.message){throw 'Expected a single error matching terminal progress.'}
    $errors[0]
}
function Test-WorkerProgressLock([switch]$Release){
    $token=[guid]::NewGuid().ToString('N')
    $status="$stage\$token\Progress.json"
    $reader=$null
    $retries=0
    try{
        & $worker -Action Apply -Root $app -HostPid 0 -Version '3.0.0' -Channel Stable -PreviousVersion '1.0.0' -Token $token -Verbose 4>&1 | ForEach-Object {
            if($_ -is [Management.Automation.VerboseRecord]){
                if($_.Message -like '*Entered Verifying update.*'){ $reader=[IO.File]::OpenRead($status) }
                if($_.Message -like '*terminal progress busy retry=*'){
                    $retries++
                    if($Release){$reader.Dispose()}
                }
            }
        }
        throw 'Unexpected verifier acceptance.'
    }catch{if($_.Exception.Message -notlike 'Installed verifier rejected*'){throw}}
    finally{if($reader){$reader.Dispose()}}
    $progress=Get-Content -Raw -LiteralPath $status | ConvertFrom-Json
    $expected=if($Release){1}else{3}
    if($retries -ne $expected -or $progress.done -ne [bool]$Release -or
        ($Release -and !$progress.error) -or [IO.Directory]::GetFiles("$stage\$token").Count -ne 2){
        throw 'Progress contention leaked files, lost terminal progress or exceeded retry budget.'
    }
}
function Invoke-WorkerFixture([string]$Action,[string]$Version,[string]$ExpectedError='',[IO.FileStream]$ReleaseOnRetry){
    $token=[guid]::NewGuid().ToString('N')
    try{
        & $worker -Action $Action -Root $app -HostPid 0 -Version $Version -Channel Stable -PreviousVersion '1.0.0' -Token $token -Verbose:([bool]$ReleaseOnRetry) 4>&1 | ForEach-Object {
            if ($ReleaseOnRetry -and $_ -is [Management.Automation.VerboseRecord] -and $_.Message -like '*Waiting for file access.*'){ $ReleaseOnRetry.Dispose() }
        }
        if($ExpectedError){throw 'Expected refusal.'}
    }catch{
        if(!$ExpectedError -or $_.Exception.Message -notlike $ExpectedError){throw}
    }
    if ($Action -ne 'Apply' -or $ExpectedError){Start-Sleep -Milliseconds 350}
    $progress=Get-Content -Raw -LiteralPath "$app\Requirements\Updates\$token\Progress.json"|ConvertFrom-Json
    if(!$progress.done -or $progress.error -ne [bool]$ExpectedError -or (!$ExpectedError -and $progress.percent -ne 100)){
        throw "Terminal update progress missing or incorrect for $Action."
    }
    return $token
}
try{
    foreach($dir in 'Desktop\Host\bin\Portable','Config','Profiles','Tools','Modules'){
        [void][IO.Directory]::CreateDirectory("$app\$dir")
    }
    foreach($name in 'EccUpdateWorker','EccUpdateTransaction','EccUpdateBackup','Recover-EccUpdate'){
        [IO.File]::Copy("$PSScriptRoot\$name.ps1","$app\Tools\$name.ps1")
    }
    [IO.File]::WriteAllText($settings,'settings')
    [IO.File]::WriteAllText("$app\Profiles\sample",'profile')
    [IO.File]::WriteAllText("$app\Launch.ps1",'classic fixture')
    [IO.File]::WriteAllText($dll,'old')
    [IO.File]::WriteAllText("$app\Desktop\Host\Ecc.UpdateFiles.txt",'Desktop/Host/bin/Portable/Ecc.Desktop.dll')
    [IO.File]::WriteAllText("$app\Modules\PortableRequirements.ps1",'function Initialize-EccPortableRequirements([string]$Root,[switch]$Offline){[pscustomobject]@{DotNet="$Root\Start ECC Preview.exe"}}')
    Add-Type -OutputType ConsoleApplication -OutputAssembly "$app\Start ECC Preview.exe" -TypeDefinition @"
using System;
using System.IO;
using System.Diagnostics;
using System.Threading;
public static class SyntheticHost {
 public static int Main(string[] args){
    string root=AppDomain.CurrentDomain.BaseDirectory;
    string stage=root+@"Requirements\Updates\";
    if(args.Length==5 && args[1]=="--extract-update"){
        if(args[2]=="3.0.0")return 3;
        string portable=stage+args[4]+@"\Files\Desktop\Host\bin\Portable\";
        Directory.CreateDirectory(portable);
        File.WriteAllText(portable+"Ecc.Desktop.dll","new");
        using(var digest=System.Security.Cryptography.SHA256.Create()){
            var bytes=System.Text.Encoding.UTF8.GetBytes("new");
            Console.WriteLine(BitConverter.ToString(digest.ComputeHash(bytes)).Replace("-","")+@" Desktop\Host\bin\Portable\Ecc.Desktop.dll");
        }
        if(File.Exists(stage+"tamper"))File.WriteAllText(portable+"Ecc.Desktop.dll","bad");
        return 0;
    }
    string id=Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN");
    if(String.IsNullOrEmpty(id)){
        if(File.Exists(stage+"restore-exit"))return 23;
        return Ready();
    }
    string dir=stage+id+@"\";
    if(File.Exists(stage+"exit-early"))return 17;
    if(File.Exists(stage+"delay")){
        // A launcher can still be running before it has acquired Host.lock.
        File.WriteAllText(dir+"Healthy.txt","wrong");
        for(int n=0;n<200 && !File.Exists(dir+"Rejected.txt");n++)Thread.Sleep(50);
        if(File.Exists(stage+"hold")){
            for(int n=0;n<1000 && File.Exists(stage+"hold");n++)Thread.Sleep(50);
        }else Thread.Sleep(1200);
        File.WriteAllText(stage+"delay-ended","");
        return 1;
    }
    using(var lease=File.Open(root+@"Backups\EccUpdates\Host.lock",FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)){
        File.WriteAllText(dir+"HostPid.txt",Process.GetCurrentProcess().Id.ToString());
        if(File.Exists(root+"change"))File.WriteAllText(root+@"Config\settings.json","tampered");
        File.WriteAllText(dir+"Healthy.txt","2.0.0");
        for(int n=0;n<300;n++){
            if(File.Exists(dir+"Rejected.txt"))return 0;
            if(File.Exists(dir+"Accepted.txt")){
                if(File.Exists(stage+"accepted-exit"))return 24;
                return Ready();
            }
            Thread.Sleep(50);
        }
        return 1;
    }
 }
 static int Ready(){
    using(var signal=EventWaitHandle.OpenExisting(Environment.GetEnvironmentVariable("ECC_UPDATE_READY"))){
        signal.Set();
        Thread.Sleep(450);
    }
    return 0;
 }
}
"@
    [void](Invoke-WorkerFixture Apply '3.0.0' 'Installed verifier rejected*')
    [IO.File]::WriteAllText("$stage\tamper",'')
    [void](Invoke-WorkerFixture Apply '2.0.0' 'Extracted files differ from signed payload.*')
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::Exists("$store\Pending.txt")){throw 'Staged tampering reached commit.'}
    [IO.File]::Delete("$stage\tamper")
    'PASS modified extraction refused before backup and commit.'
    Test-WorkerProgressLock
    Test-WorkerProgressLock -Release
    'PASS bounded terminal progress retries and temporary file cleanup with real reader locks.'
    if([IO.File]::ReadAllText($dll) -ne 'old'){throw 'Bad package applied.'}
    [IO.File]::WriteAllText("$stage\exit-early",'')
    $token=Invoke-WorkerFixture Apply '2.0.0' 'Update rejected*'
    $failure=Get-WorkerFixtureFailure $token
    if($failure.healthReason -ne 'launcher-exited-17' -or $failure.outcome -ne 'Restored' -or
        ![IO.File]::Exists("$stage\$token\Rejected.txt") -or [IO.File]::Exists("$store\Pending.txt") -or
        [IO.File]::ReadAllText($dll) -ne 'old'){throw 'Early launcher exit was not rejected and restored.'}
    [IO.File]::Delete("$stage\exit-early")
    [IO.File]::WriteAllText("$stage\delay",'')
    $token=Invoke-WorkerFixture Apply '2.0.0' 'Update rejected*'
    $failure=Get-WorkerFixtureFailure $token
    if($failure.healthReason -ne 'health-version-mismatch' -or $failure.queueMs -lt 1100 -or
        ![IO.File]::Exists("$stage\delay-ended") -or [IO.File]::Exists("$store\Pending.txt") -or
        [IO.File]::ReadAllText($dll) -ne 'old'){throw 'Restored before the rejected launcher exited.'}
    [IO.File]::Delete("$stage\delay-ended")
    if($SlowShutdown){
        [IO.File]::WriteAllText("$stage\hold",'')
        try{
            $token=Invoke-WorkerFixture Apply '2.0.0' 'Rejected ECC launcher*'
            $failure=Get-WorkerFixtureFailure $token
            if($failure.outcome -ne 'TimedOut' -or $failure.queueMs -lt 40000 -or
                $failure.healthReason -ne 'health-version-mismatch' -or ![IO.File]::Exists("$stage\$token\Rejected.txt") -or
                ![IO.File]::Exists("$store\Pending.txt") -or [IO.File]::ReadAllText($dll) -ne 'new'){
                throw 'Launcher timeout lost pending recovery or changed the installed file.'
            }
        }finally{
            [IO.File]::Delete("$stage\hold")
            for($i=0;$i -lt 100 -and ![IO.File]::Exists("$stage\delay-ended");$i++){Start-Sleep -Milliseconds 50}
        }
        if(![IO.File]::Exists("$stage\delay-ended")){throw 'Delayed launcher did not finish.'}
        $locked=[IO.File]::Open($dll,'Open','Read','None')
        try{
            $token=Invoke-WorkerFixture Recover '' 'Portable backup Restore * reason=file-in-use'
            $blocked=Get-WorkerFixtureFailure $token
            if($blocked.message -notlike '*category=application operation=read retries=3 reason=file-in-use' -or
                $blocked.retries -ne 3 -or ![IO.File]::Exists("$store\Pending.txt")){throw 'Missing locked restore diagnostics or pending state.'}
        }finally{$locked.Dispose()}
        [void](Invoke-WorkerFixture Recover '')
        if([IO.File]::Exists("$store\Pending.txt") -or [IO.File]::ReadAllText($dll) -ne 'old' -or
            [IO.File]::ReadAllText($settings) -ne 'settings'){throw 'Recovery after release failed.'}
        "PASS launcher timeout after $($failure.queueMs) ms queued, retained pending state, locked restore diagnosis and recovery after release."
    }
    [IO.File]::Delete("$stage\delay")
    [IO.File]::WriteAllText("$app\change",'')
    [void](Invoke-WorkerFixture Apply '2.0.0' 'Update rejected*')
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'settings'){throw 'Bad recovery.'}
    [IO.File]::Delete("$app\change")
    $token=Invoke-WorkerFixture Apply '2.0.0'
    if(![IO.File]::Exists("$app\Requirements\Updates\$token\Accepted.txt") -or [IO.File]::ReadAllText($dll) -ne 'new'){throw 'Commit failed.'}
    $status=Get-Content -Raw -LiteralPath "$stage\$token\Progress.json" | ConvertFrom-Json
    $perf=Get-Content -LiteralPath "$store\History.jsonl" | ConvertFrom-Json | Where-Object { $_.request -eq $status.request -and $_.level -eq 'PERF' }
    $applied=@($perf.work.copies | Where-Object phase -EQ 'apply')
    if($applied.Count -ne 1 -or !$applied[0].complete -or $applied[0].verified -ne 1 -or $applied[0].copiedBytes -ne 3 -or
       $perf.work.trees.phase -notcontains 'runtimePaths' -or $perf.work.trees.phase -notcontains 'payload' -or
       $perf.timingsMs.launcherAndHealth -le 0 -or $perf.timingsMs.acceptedToReady -le 0 -or
       ($perf | ConvertTo-Json -Depth 6) -match 'settings.json|sample|Desktop.dll'){throw 'Missing or unsafe worker work receipt.'}
    'PASS bounded apply counts, private file redaction and startup timings.'
    [IO.File]::WriteAllText($settings,'later')
    [void](Invoke-WorkerFixture Rollback '0.9.0' 'Rollback selection changed*')
    $commit=Get-ChildItem -Path "$store\*\Committed.txt" | Select-Object -First 1
    $locked=[IO.File]::Open("$($commit.DirectoryName)\Files\Config\settings.json",'Open','Read','None')
    try{
        $token=Invoke-WorkerFixture Rollback '1.0.0' 'Portable backup Verify * reason=file-in-use'
        $blocked=Get-WorkerFixtureFailure $token
        if($blocked.message -notlike '*retry Rollback*category=configuration operation=verify retries=3 reason=file-in-use' -or
            $blocked.message -match 'settings.json|Pending.txt' -or $blocked.retries -ne 3 -or
            [IO.File]::Exists("$store\Pending.txt") -or ![IO.File]::Exists($commit.FullName)){throw 'Preflight verification lock incorrectly reported.'}
        $token=Invoke-WorkerFixture Rollback '1.0.0' -ReleaseOnRetry $locked
        $progress=Get-Content -Raw -LiteralPath "$stage\$token\Progress.json" | ConvertFrom-Json
        $perf=Get-Content -LiteralPath "$store\History.jsonl" | ConvertFrom-Json | Where-Object { $_.request -eq $progress.request -and $_.level -eq 'PERF' }
        if($perf.retries -ne 1 -or $perf.outcome -ne 'Restored'){throw 'Successful rollback lost transient retry count.'}
    }finally{$locked.Dispose()}
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'later'){throw 'Manual rollback lost data.'}
    [void](Invoke-WorkerFixture Apply '2.0.0')
    Start-Sleep -Milliseconds 300
    $commit=Get-ChildItem -Path "$store\*\Committed.txt" | Select-Object -First 1
    [IO.File]::WriteAllText("$($commit.DirectoryName)\Manual.txt",'')
    [IO.File]::Move($commit.FullName,"$store\Pending.txt")
    [IO.File]::WriteAllText($settings,'since-commit')
    $locked=[IO.File]::Open("$($commit.DirectoryName)\Files\Config\settings.json",'Open','Read','None')
    try{
        $token=Invoke-WorkerFixture Recover '' 'Portable backup Verify * reason=file-in-use'
        $blocked=Get-WorkerFixtureFailure $token
        if($blocked.message -notlike '*Recovery blocked*Keep Pending.txt*category=configuration operation=verify retries=3 reason=file-in-use' -or
            $blocked.message -match 'settings.json' -or $blocked.retries -ne 3 -or ![IO.File]::Exists("$store\Pending.txt")){throw 'Pending manual recovery lock incorrectly reported.'}
    }finally{$locked.Dispose()}
    & "$app\Tools\Recover-EccUpdate.ps1"
    Start-Sleep -Milliseconds 350
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'since-commit' -or [IO.File]::Exists("$store\Pending.txt")){throw 'Interrupted rollback recovery lost data.'}
    [IO.File]::WriteAllText("$stage\accepted-exit",'')
    $token=Invoke-WorkerFixture Apply '2.0.0' 'Desktop exited before startup*'
    $failure=Get-WorkerFixtureFailure $token
    if($failure.outcome -ne 'Committed' -or $failure.healthReason -ne 'launcher-exited-24' -or
        $failure.lastConfirmed -ne 'update-accepted' -or [IO.File]::Exists("$store\Pending.txt") -or
        ![IO.File]::Exists("$stage\$token\Accepted.txt") -or [IO.File]::Exists("$stage\$token\Rejected.txt") -or
        [IO.File]::ReadAllText($dll) -cne 'new'){throw 'Lost commit after accepted launcher exit.'}
    [IO.File]::Delete("$stage\accepted-exit")
    [IO.File]::WriteAllText("$app\Profiles\sample",'new profile')
    [IO.File]::WriteAllText($settings,'post-acceptance')
    [IO.File]::WriteAllText("$app\Launch.ps1",'new classic fixture')
    . "$app\Tools\EccUpdateTransaction.ps1"
    try{
        Invoke-EccOfflineTransaction -Root $app -Rollback -ExpectedVersion '1.0.0' -BeforeRestore {throw 'interrupted'}
        throw 'Did not interrupt rollback.'
    }catch{if($_.Exception.Message -ne 'interrupted'){throw}}
    $pending=[IO.File]::ReadAllText("$store\Pending.txt")
    if($pending -cnotmatch '^rollback ([a-f0-9]{32}) [A-F0-9]{64}$'){throw 'Missing rollback scope.'}
    $folder="$store\$($Matches[1])"
    [IO.File]::Delete("$folder\Manual.txt")
    [IO.File]::WriteAllText("$store\Pending.txt",$pending.Substring(9))
    $token=Invoke-WorkerFixture Recover '' 'Recovery scope is unclear.'
    $failure=Get-WorkerFixtureFailure $token
    if($failure.message -notlike 'Recovery scope is unclear.*' -or [IO.File]::ReadAllText($dll) -cne 'new' -or
        [IO.File]::ReadAllText("$app\Profiles\sample") -cne 'new profile' -or ![IO.File]::Exists("$store\Pending.txt")){throw 'Ambiguous legacy recovery changed data.'}
    [IO.File]::WriteAllText("$store\Pending.txt",$pending)
    [IO.File]::WriteAllText("$stage\restore-exit",'')
    $token=Invoke-WorkerFixture Recover '' 'Previous files restored. Desktop readiness*'
    $failure=Get-WorkerFixtureFailure $token
    if($failure.outcome -ne 'RelaunchFailed' -or $failure.healthReason -ne 'launcher-exited-23' -or
        [IO.File]::Exists("$store\Pending.txt") -or [IO.File]::ReadAllText($dll) -cne 'old' -or
        [IO.File]::ReadAllText($settings) -cne 'post-acceptance' -or
        [IO.File]::ReadAllText("$app\Launch.ps1") -cne 'new classic fixture' -or
        [IO.File]::ReadAllText("$app\Profiles\sample") -cne 'new profile'){throw 'Rollback lost data or incorrectly reported a ready desktop.'}
    [IO.File]::Delete("$stage\restore-exit")
    'PASS post-acceptance exit retained the commit, ambiguous recovery refused, lost manual marker preserved newer profile and settings, restored launcher exit distinguished from restore failure.'
    [void](Invoke-WorkerFixture Apply '2.0.0')
    Start-Sleep -Milliseconds 300
    [IO.File]::WriteAllText("$app\Start ECC Preview.exe",'invalid fixture launcher')
    $token=Invoke-WorkerFixture Rollback '1.0.0' 'Previous files restored. ECC could not reopen*'
    $failedLaunch=Get-WorkerFixtureFailure $token
    if($failedLaunch.outcome -ne 'RelaunchFailed' -or $failedLaunch.message -notlike '*open Start ECC Preview.exe manually*' -or
        $failedLaunch.message -match 'Pending.txt|Recover-EccUpdate|worker-' -or [IO.File]::ReadAllText($dll) -cne 'old' -or
        [IO.File]::Exists("$store\Pending.txt")){throw 'Relaunch failure confused with incomplete restore.'}
    $history=Get-Content -LiteralPath "$store\History.jsonl" | ConvertFrom-Json | Where-Object { $_.request -eq $failedLaunch.request -and $_.stage -eq 'Reopening ECC' }
    foreach($level in 'DEBUG','CONTEXT','PERF','ERROR'){if($history.level -notcontains $level){throw 'Missing relaunch history.'}}
    'PASS preflight and pending rollback locks, transient retry count, failed relaunch after verified restore.'
    'PASS simulated verifier refusal, early exit and delayed launcher rejection, data-change rejection, health and lock handoff, stale rollback target refusal, settings-preserving rollback, interrupted rollback recovery, history.'
}finally{
    if ([IO.Path]::GetFullPath($fixture) -eq $fixture -and (Split-Path $fixture) -eq $PSScriptRoot -and (Split-Path $fixture -Leaf) -match '^worker-[0-9a-f]{32}$'){
        Remove-Item -LiteralPath $fixture -Recurse -Force
    }
}
