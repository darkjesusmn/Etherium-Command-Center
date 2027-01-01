#requires -Version 7.5
$ErrorActionPreference='Stop'
$work=Join-Path $PSScriptRoot ('Host/obj/update-history-'+[guid]::NewGuid().ToString('N'))
$oldTemp=$env:TEMP
$oldTmp=$env:TMP
try {
    [void][IO.Directory]::CreateDirectory($work)
    $env:TEMP=$env:TMP=$work
    $source=Get-Content -Raw -LiteralPath "$PSScriptRoot/Host/UpdateHandoff.cs"
    function Get-HistorySection([string]$start,[string]$end){
        $first=$source.IndexOf($start,[StringComparison]::Ordinal)
        $last=$source.IndexOf($end,$first,[StringComparison]::Ordinal)
        if($first -lt 0 -or $last -le $first){throw "Missing section $start"}
        $source.Substring($first,$last-$first)
    }
    $code=@'
#nullable enable
using System;
using System.IO;
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Channels;
using System.Threading.Tasks;
namespace Ecc.Desktop;
internal static class UpdateHandoff {
    // PATHS
    // LEDGER
}
internal sealed class EccUpdates { internal object Status=>new {}; }
public sealed class HistoryFixture(string root) {
    private UpdateHandoff.Ledger ledger=new("",[]);
    private string offlineVersion="";
    // REPLAY
    public string Replay(int expected,bool recording){
        DesktopPreferences.Verbose=DesktopTrace.DebugEnabled=true;
        DesktopPreferences.Recording=recording;
        DesktopPreferences.MultiDayBudget=false;
        using var trace=new DesktopTrace(Path.Combine(root,Guid.NewGuid().ToString("N")),true);
        LoadUpdateLedger(CancellationToken.None).GetAwaiter().GetResult();
        if(ledger.transactions.Length!=expected)throw new Exception("History rows lost");
        static JsonElement[] Updates(object[] rows)=>JsonSerializer.SerializeToElement(rows).EnumerateArray()
            .Where(r=>r.GetProperty("area").GetString()=="ECC Updates").ToArray();
        var journal=Updates(DesktopTrace.Journal());
        var capture=Updates(DesktopTrace.TakeRecordingEvents());
        if(recording?JsonSerializer.Serialize(journal)!=JsonSerializer.Serialize(capture):capture.Length!=0)
            throw new Exception("Recording mismatch");
        return JsonSerializer.Serialize(new {journal,incidents=DesktopTrace.Incidents(),view=UpdateView(new())});
    }
}
'@
    $code=$code.Replace('// PATHS',(Get-HistorySection 'internal static string Storage' 'internal static FileStream OpenHost'))
    $code=$code.Replace('// LEDGER',(Get-HistorySection 'internal sealed record Ledger' 'internal sealed partial class DesktopWindow').TrimEnd().TrimEnd('}'))
    $code=$code.Replace('// REPLAY',(Get-HistorySection 'private async Task LoadUpdateLedger' 'private static int browserUpdateId'))
    $bodies=foreach($name in 'DesktopTrace','DesktopRecording','DesktopPreferences','DiagnosticExports'){
        (Get-Content "$PSScriptRoot/Host/$name.cs" -Raw).Split('namespace Ecc.Desktop;')[1].Split('internal sealed partial class DesktopWindow')[0]
    }
    $bodies += & "$PSScriptRoot/Test-StorageGuards.ps1"
    Add-Type -TypeDefinition ($code+[Environment]::NewLine+($bodies -join [Environment]::NewLine))
    $store=Join-Path $work 'Backups/EccUpdates'
    [void][IO.Directory]::CreateDirectory($store)
    $history=Join-Path $store 'History.jsonl'
    $fixture=[Ecc.Desktop.HistoryFixture]::new($work)
    $rows=@(
        '{"request":"a","level":"ERROR","outcome":"Failed","message":"Interrupted"}'
        '{"request":"a","level":"PERF","outcome":"Failed","message":"Elapsed"}'
        '{"request":"b","level":"DEBUG","outcome":"Started","message":"Recovering"}'
        '{"request":"b","level":"CONTEXT","outcome":"Restored","message":"Recovered"}'
        '{"request":"b","level":"PERF","outcome":"Restored","message":"Elapsed"}'
    )
    # Interrupted workers may leave no final PERF. The new request can also lack its opening rows.
    $rows[0,3,4] | Set-Content -LiteralPath $history
    $replay=($fixture.Replay(3,$false)|ConvertFrom-Json).journal
    if(($replay.level -join '|') -cne 'CONTEXT|PERF' -or $replay[0].detail -notmatch 'Previous files restored'){
        throw 'Prior request leaked through an incomplete history'
    }
    foreach($legacy in $false,$true){
        if($legacy){$rows=$rows -replace '"request":"[ab]",',''}
        $rows | Set-Content -LiteralPath $history
        $replay=($fixture.Replay(5,$false)|ConvertFrom-Json).journal
        if(($replay.level -join '|') -cne 'DEBUG|CONTEXT|PERF' -or $replay[1].detail -notmatch 'Previous files restored'){
            throw "Incorrect recovery replay (legacy=$legacy) $replay"
        }
    }
    @(
        '{"request":"c","level":"ERROR","outcome":"Restored","message":"Update rejected"}'
        '{"request":"c","level":"CONTEXT","outcome":"Restored","message":"Previous files restored"}'
        '{"request":"c","level":"PERF","outcome":"Restored","message":"Elapsed"}'
    ) | Add-Content -LiteralPath $history
    $replay=($fixture.Replay(8,$false)|ConvertFrom-Json).journal
    if($replay.Count -ne 3 -or $replay[0].level -ne 'ERROR' -or $replay[0].detail -notmatch 'Update rejected and previous files restored'){throw "Latest rejection lost: $replay"}
    $request=[guid]::NewGuid().ToString('N')
    foreach($rec in $false,$true){
        $events=foreach($pair in 'DEBUG Started','ERROR Display','CONTEXT Committed','PERF Committed'){
            $level,$outcome=$pair.Split(' ')
            @{timestamp='2026-01-02T03:04:05.1234567Z';actor='Worker';version='2.1.3-beta.5';level=$level;outcome=$outcome
                request=$request;action='Apply';message='PRIVATE_FIXTURE_MARKER';elapsedMs=1234;token='PRIVATE_FIXTURE_MARKER'
                healthReason='PRIVATE_FIXTURE_MARKER';unknown=@{data='PRIVATE_FIXTURE_MARKER'}}|ConvertTo-Json -Compress
        }
        $events|Set-Content -LiteralPath $history
        $json=$fixture.Replay(4,$rec)
        $result=$json|ConvertFrom-Json
        $replay=$result.journal
        if($json -match "PRIVATE_FIXTURE_MARKER|$request|interrupted" -or $result.incidents.Count -ne 0 -or
            ($replay.level -join '|') -cne 'DEBUG|ERROR|CONTEXT|PERF' -or $replay[1].detail -notmatch 'Progress display unavailable' -or
            $replay[2].detail -notmatch 'Update committed' -or $replay[3].ms -ne 1234){throw "Display error replay (REC=$rec): $json"}
        $item=$result.view.transactions[0]
        if(($item.PSObject.Properties.Name|Sort-Object) -join ',' -cne 'actor,elapsedMs,level,message,outcome,timestamp,version' -or
            $item.version -cne '2.1.3-beta.5' -or $item.elapsedMs -ne 1234 -or $item.actor -ne 'Worker'){throw "Unsafe history projection: $json"}
    }
    foreach($case in @{'Committed'='startup confirmation failed.*Check whether ECC is running';'TimedOut'='timed out';'Failed'='Update interrupted';'RelaunchFailed'='Previous files restored.*Check whether ECC is running'}.GetEnumerator()){
        @{request=$request;level='ERROR';outcome=$case.Key;message='Update interrupted. PRIVATE_FIXTURE_MARKER'
            actor='PRIVATE_FIXTURE_MARKER';version='PRIVATE_FIXTURE_MARKER';timestamp='PRIVATE_FIXTURE_MARKER';elapsedMs=-1}|
            ConvertTo-Json -Compress|Set-Content -LiteralPath $history
        $json=$fixture.Replay(1,$false)
        $result=$json|ConvertFrom-Json
        if($json -match "PRIVATE_FIXTURE_MARKER|$request" -or $result.journal[0].detail -notmatch $case.Value -or
            $result.incidents[0].detail -notmatch $case.Value -or $null -ne $result.view.transactions[0].elapsedMs){throw "Failure mapping: $json"}
    }
    @{request=$request;level='ERROR';outcome='Failed';message='Recovery scope is unclear. PRIVATE_FIXTURE_MARKER'} |
        ConvertTo-Json -Compress | Set-Content -LiteralPath $history
    $json=$fixture.Replay(1,$false)
    if($json -match 'PRIVATE_FIXTURE_MARKER' -or $json -notmatch 'Keep Pending.txt and compare'){throw 'Unsafe recovery guidance'}
    @(
        '{"level":"DEBUG","outcome":"Checking","stage":"Verifying backup","action":"Rollback"}'
        '{"level":"DEBUG","outcome":"Checking","stage":"PRIVATE_FIXTURE_MARKER","action":"PRIVATE_FIXTURE_MARKER"}'
        '{"level":"ERROR","outcome":"PRIVATE_FIXTURE_MARKER","message":"PRIVATE_FIXTURE_MARKER"}'
        '{"level":"CONTEXT","outcome":"Restored","action":"Rollback"}'
        '{"level":"PERF","outcome":"Restored","action":"Rollback","elapsedMs":0}'
    ) | Set-Content -LiteralPath $history
    $json=$fixture.Replay(4,$true)
    $result=$json|ConvertFrom-Json
    if($json -match 'PRIVATE_FIXTURE_MARKER|rejected' -or $result.incidents.Count -ne 0 -or
        $result.journal[0].detail -notmatch 'Verifying backup' -or $result.journal[3].ms -ne 0 -or
        $result.journal[3].detail -notmatch 'Rollback worker'){throw "Rollback mapping: $json"}
    $log=Get-ChildItem -LiteralPath $work -File -Filter '*.log' -Recurse | Get-Content
    if(!$log -or $log -match "PRIVATE_FIXTURE_MARKER|$request" -or !($log -match '\[PERF\] ECC Updates .*1234[.,]0 ms')){throw 'Unsafe or missing journal file timing'}
    'PASS real Journal, REC, file timing, private update view, legacy grouping, display, commit, restored rejection, timeout and interruption'
} finally {
    $env:TEMP=$oldTemp
    $env:TMP=$oldTmp
    if((Split-Path $work -Parent) -eq (Join-Path $PSScriptRoot 'Host/obj') -and (Split-Path $work -Leaf) -match '^update-history-[0-9a-f]{32}$'){
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
