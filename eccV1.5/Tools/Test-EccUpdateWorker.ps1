#requires -Version 5.1
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
$fixture=Join-Path $PSScriptRoot ('worker-'+[guid]::NewGuid().ToString('N'))
$app="$fixture\Portable ECC"
$store="$app\Backups\EccUpdates"
$dll="$app\Desktop\Host\bin\Portable\Ecc.Desktop.dll"
$settings="$app\Config\settings.json"
$worker="$app\Tools\EccUpdateWorker.ps1"
function Invoke-WorkerFixture([string]$Action,[string]$Version,[string]$ExpectedError=''){
    $token=[guid]::NewGuid().ToString('N')
    try{
        & $worker -Action $Action -Root $app -HostPid 0 -Version $Version -Channel Stable -PreviousVersion '1.0.0' -Token $token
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
        return 0;
    }
    string id=Environment.GetEnvironmentVariable("ECC_UPDATE_TOKEN");
    if(String.IsNullOrEmpty(id)){return 0;}
    string dir=stage+id+@"\";
    using(var lease=File.Open(root+@"Backups\EccUpdates\Host.lock",FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None)){
        File.WriteAllText(dir+"HostPid.txt",Process.GetCurrentProcess().Id.ToString());
        if(File.Exists(root+"change"))File.WriteAllText(root+@"Config\settings.json","tampered");
        File.WriteAllText(dir+"Healthy.txt","2.0.0");
        for(int n=0;n<300;n++){
            if(File.Exists(dir+"Accepted.txt") || File.Exists(dir+"Rejected.txt"))return 0;
            Thread.Sleep(50);
        }
        return 1;
    }
 }
}
"@
    [void](Invoke-WorkerFixture Apply '3.0.0' 'Installed verifier rejected*')
    if([IO.File]::ReadAllText($dll) -ne 'old'){throw 'Bad package applied.'}
    [IO.File]::WriteAllText("$app\change",'')
    [void](Invoke-WorkerFixture Apply '2.0.0' 'Update rejected*')
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'settings'){throw 'Bad recovery.'}
    [IO.File]::Delete("$app\change")
    $token=Invoke-WorkerFixture Apply '2.0.0'
    if(![IO.File]::Exists("$app\Requirements\Updates\$token\Accepted.txt") -or [IO.File]::ReadAllText($dll) -ne 'new'){throw 'Commit failed.'}
    [IO.File]::WriteAllText($settings,'later')
    [void](Invoke-WorkerFixture Rollback '0.9.0' 'Rollback selection changed*')
    [void](Invoke-WorkerFixture Rollback '1.0.0')
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'later'){throw 'Manual rollback lost data.'}
    [void](Invoke-WorkerFixture Apply '2.0.0')
    Start-Sleep -Milliseconds 300
    $commit=Get-ChildItem -Path "$store\*\Committed.txt" | Select-Object -First 1
    [IO.File]::WriteAllText("$($commit.DirectoryName)\Manual.txt",'')
    [IO.File]::Move($commit.FullName,"$store\Pending.txt")
    [IO.File]::WriteAllText($settings,'since-commit')
    & "$app\Tools\Recover-EccUpdate.ps1"
    Start-Sleep -Milliseconds 350
    if([IO.File]::ReadAllText($dll) -ne 'old' -or [IO.File]::ReadAllText($settings) -ne 'since-commit' -or [IO.File]::Exists("$store\Pending.txt")){throw 'Interrupted rollback recovery lost data.'}
    $history=Get-Content -LiteralPath "$store\History.jsonl" | ForEach-Object {ConvertFrom-Json $_}
    foreach($level in 'DEBUG','CONTEXT','PERF','ERROR'){if($history.level -notcontains $level){throw 'Missing history.'}}
    'PASS simulated verifier refusal, data-change rejection, health and lock handoff, stale rollback target refusal, settings-preserving rollback, interrupted rollback recovery, history.'
}finally{
    if ([IO.Path]::GetFullPath($fixture) -eq $fixture -and (Split-Path $fixture) -eq $PSScriptRoot -and (Split-Path $fixture -Leaf) -match '^worker-[0-9a-f]{32}$'){
        Remove-Item -LiteralPath $fixture -Recurse -Force
    }
}
