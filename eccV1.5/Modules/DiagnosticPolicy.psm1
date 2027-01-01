$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Human output is controlled by the current settings snapshot in each runspace.
# DebugMode wins even when false. Only its absence allows EnableDebugLogging.
# EnablePerformanceDebugMode alone never authorizes timing details. REC has an
# independent owner and switch. Neither observer controls the functional action.
# Producers gate expensive formatting. Adapters check again at fallback boundaries
# because a failed writer may overlap a settings edit or a snapshot replacement.
# A timing threshold can raise severity to WARN without making the line public
# in Normal mode. Carry DebugOnly for that case. Operational WARN/ERROR stays on.
function Test-EccHumanDebugEnabled {
    param([System.Collections.IDictionary]$Settings)
    try{
        if(-not $Settings){return $false}
        if($Settings.Contains('DebugMode')){return ($Settings['DebugMode'] -eq $true)}
        return ($Settings['EnableDebugLogging'] -eq $true)
    }catch{return $false}
}

function Set-EccDiagnosticPublication {
    param([hashtable]$SharedState,
        [ValidateSet('GUI','ServerManager','Operations','ProfileStore','ProfileManager','Launch','Shutdown')][string]$Owner,
        [ValidateSet('Queued','Unavailable','Failed')][string]$Outcome)
    # A bounded health record survives a broken sink without retaining its payload
    # or recursively reporting through that sink. Queued proves admission only.
    # The short shared-state lock protects counters across worker/UI runspaces;
    # no I/O, formatting of private data, or callback runs while it is held.
    try{
        if(-not $SharedState){return}
        $episode=$null
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if(-not $SharedState.DiagnosticPublication){$SharedState.DiagnosticPublication=@{}}
            $health=$SharedState.DiagnosticPublication[$Owner]
            if(-not $health){$health=@{Attempted=0L;Queued=0L;Unavailable=0L;Failed=0L;LastOutcome='';LastAtUtc=''};$SharedState.DiagnosticPublication[$Owner]=$health}
            if($Outcome -ne 'Queued' -and $health.LastOutcome -ne $Outcome){$episode=$Outcome}
            elseif($Outcome -eq 'Queued' -and $health.LastOutcome -in @('Failed','Unavailable')){$episode='Recovered'}
            $health.Attempted++;$health[$Outcome]++;$health.LastOutcome=$Outcome;$health.LastAtUtc=[datetime]::UtcNow.ToString('o')
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        if($episode -and ('Ecc.Diagnostics' -as [type])){[Ecc.Diagnostics]::Note('diagnostic-publication-'+$Owner+'-'+$episode)}
    }catch{} # Evidence failure must not replace an action's result or original error.
}

function Write-EccDiagnosticQueue {
    param([hashtable]$SharedState,
        [ValidateSet('GUI','ServerManager','Operations','ProfileStore','ProfileManager','Launch')][string]$Owner,
        [string]$Message,[ValidateSet('INFO','WARN','ERROR','DEBUG')][string]$Level='DEBUG',[switch]$DebugOnly)
    # This helper owns one queue attempt. The GUI owns later journal/display
    # delivery. A failed call can already have accepted the line, so never retry
    # the originating work or report a rollback based on this return value.
    if(($DebugOnly -or $Level -eq 'DEBUG') -and -not (Test-EccHumanDebugEnabled $SharedState.Settings)){return 'Suppressed'}
    try{
        if($null -eq $SharedState.LogQueue){Set-EccDiagnosticPublication $SharedState $Owner Unavailable;return 'Unavailable'}
        $entry='[{0}][{1}][{2}] {3}' -f [datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss'),$Level,$Owner,$Message
        $SharedState.LogQueue.Enqueue($entry)
        Set-EccDiagnosticPublication $SharedState $Owner Queued
        return 'Queued'
    }catch{Set-EccDiagnosticPublication $SharedState $Owner Failed;return 'Failed'}
}
function Write-EccShutdownProgressNotice {
    param([hashtable]$SharedState,[string]$Message,[string]$Level='INFO',[switch]$ProjectZomboid)
    try {
        $queue=$SharedState.ShutdownDisplayQueue
        if ($null -eq $queue) { $queue=$SharedState.LogQueue }
        if ($null -eq $queue) {
            Set-EccDiagnosticPublication $SharedState Shutdown Unavailable
            return
        }
        $line=if ($ProjectZomboid) { "[INFO][Shutdown][PZ] $Message" }
              else { "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$Level][Shutdown] $Message" }
        [void]$queue.Enqueue($line)
        Set-EccDiagnosticPublication $SharedState Shutdown Queued
    } catch {
        # The queue may already contain the notice. Preserve the caller's shutdown result.
        Set-EccDiagnosticPublication $SharedState Shutdown Failed
    }
}
function Set-EccGuiLogRoute {
    param([hashtable]$SharedState,
        [ValidateSet('Module','Direct')][string]$Adapter,
        [ValidateSet('Writer','Queue','Console')][string]$Route,
        [ValidateSet('Returned','Unavailable','Unconfirmed')][string]$Outcome)
    # Observe the existing caller's sink boundary, without owning/replaying it.
    # A throwing sink may have accepted bytes first: Unconfirmed is deliberately
    # not "nothing delivered". Returned is only a call receipt, not persistence,
    # Program Log application, console visibility or successful game behavior.
    # Two adapters and three fixed routes bound retention; no payload, raw error,
    # delegate, control or sink reference enters this map. No per-line timings.
    try{
        if(-not $SharedState){return}
        $transition=$null
        [Threading.Monitor]::Enter($SharedState.SyncRoot)
        try{
            if($null -eq $SharedState.GuiLogRouteHealth){$SharedState.GuiLogRouteHealth=@{}}
            $map=$SharedState.GuiLogRouteHealth
            if($map -isnot [Collections.IDictionary]){return}
            if(-not $map.Contains($Adapter)){$map[$Adapter]=@{}}
            $routes=$map[$Adapter]
            if(-not $routes.Contains($Route)){$routes[$Route]=@{Observations=0L;Calls=0L;Returned=0L;Unavailable=0L;Unconfirmed=0L;Recoveries=0L;Revision=0L;LastOutcome='';LastChangeUtc='';ThreadId=0}}
            $health=$routes[$Route];$previous=$health.LastOutcome
            $health.Observations++;$health[$Outcome]++
            if($Outcome -ne 'Unavailable'){$health.Calls++}
            if($previous -ne $Outcome){
                $health.Revision++;$health.LastOutcome=$Outcome;$health.LastChangeUtc=[datetime]::UtcNow.ToString('o');$health.ThreadId=[Threading.Thread]::CurrentThread.ManagedThreadId
                if($Outcome -ne 'Returned'){$transition=$Outcome}
                elseif($previous -in @('Unavailable','Unconfirmed')){$health.Recoveries++;$transition='Recovered'}
            }
        }finally{[Threading.Monitor]::Exit($SharedState.SyncRoot)}
        # Release the shared lock before optional REC or console publication.
        # Recovery is per route: a working fallback cannot recover its writer.
        # Stable failures/unavailability and healthy calls remain quiet. REC is
        # independent of human Debug; neither observer may trigger sink replay.
        if(-not $transition){return}
        try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::Note('gui-log-route-'+$Adapter+'-'+$Route+'-'+$transition)}}catch{}
        # Never explain a failed console through that same failed console route.
        # Writer/queue diagnostics use the independent console, never Write-Log
        # or the observed queue, and are best effort without recursive fallback.
        if($Route -ne 'Console' -and (Test-EccHumanDebugEnabled $SharedState.Settings)){
            $label=if($Adapter -eq 'Module'){'module log adapter'}else{'direct log adapter'}
            $explanation=switch($transition){
                Unavailable {'the sink is unavailable; ECC continues through this adapter''s existing fallback'}
                Unconfirmed {'the sink call threw; it may already have accepted data, and ECC continues through the existing fallback'}
                Recovered {'the sink call returned again after an unavailable or uncertain episode'}
            }
            try{Write-Host ('ECC GUI {0}, {1} route on calling thread {2}: {3}. This records routing only; durable storage and visible delivery remain separate.' -f $label,$Route,[Threading.Thread]::CurrentThread.ManagedThreadId,$explanation) -ForegroundColor Gray}catch{}
        }
    }catch{} # Optional routing evidence never changes the original log caller.
}
# Transcript capture and startup logging run before the C# host is available.
function Assert-EccPortableWrite {
    param([string]$Path)
    $root=[IO.Path]::GetFullPath((Split-Path -Parent $PSScriptRoot)).TrimEnd('\')
    if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics].GetMethod('AssertPortableWrite')){
        [Ecc.Diagnostics]::AssertPortableWrite($root,$Path)
        return
    }
    $full=[IO.Path]::GetFullPath($Path)
    if(![IO.Path]::IsPathRooted($Path) -or !$full.StartsWith($root+'\',[StringComparison]::OrdinalIgnoreCase) -or $full.Substring($root.Length).Contains(':')){
        throw 'ECC files must stay under the portable root.'
    }
    $existingFile=$false
    for($item=$full;$item;$item=[IO.Path]::GetDirectoryName($item)){
        try{
            $attributes=[IO.File]::GetAttributes($item)
            if($attributes -band [IO.FileAttributes]::ReparsePoint){throw 'ECC files cannot use redirected paths.'}
            if($item -eq $full -and !($attributes -band [IO.FileAttributes]::Directory)){$existingFile=$true}
        }catch [IO.FileNotFoundException],[IO.DirectoryNotFoundException]{}
    }
    # Reuse the startup validator if a claim could have appeared since launch.
    $profiles=Join-Path $root 'Profiles'
    $present=$false
    try{$null=[IO.File]::GetAttributes($profiles);$present=$true}
    catch [IO.FileNotFoundException],[IO.DirectoryNotFoundException]{}
    if($present){
        $ErrorActionPreference='Stop'
        & (Join-Path $root 'Desktop\WorkerTiming.ps1') -PortableRoot $root -StorageOnly
    }
    # Standalone workers can load this policy before Diagnostics. Query the
    # file itself since hard links have no reparse flag or distinct target.
    if($existingFile){
        if(-not ('Ecc.PortableFileCheck' -as [type])){
            Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace Ecc {
    public static class PortableFileCheck {
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint creation,uint flags,IntPtr template);
        [DllImport("kernel32.dll",SetLastError=true)]
        static extern bool GetFileInformationByHandleEx(SafeFileHandle handle,int kind,[Out] byte[] data,uint length);
        public static bool Single(string path) {
            var info=new byte[24];
            using(var file=CreateFile(path,0,7,IntPtr.Zero,3,0x00200000,IntPtr.Zero))
                return !file.IsInvalid && GetFileInformationByHandleEx(file,1,info,24) && BitConverter.ToUInt32(info,16)==1 &&
                       GetFileInformationByHandleEx(file,9,info,8) && (BitConverter.ToUInt32(info,0)&0x400)==0;
        }
    }
}
'@
        }
        if(![Ecc.PortableFileCheck]::Single($full)){throw 'ECC storage cannot use linked or unverified files.'}
    }
}
Export-ModuleMember -Function Assert-EccPortableWrite,Test-EccHumanDebugEnabled,Set-EccDiagnosticPublication,Write-EccDiagnosticQueue,Write-EccShutdownProgressNotice,Set-EccGuiLogRoute

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.DiagnosticPolicy' $script:eccImportClock $false}
