# The launcher runs separately from WebView2. A host-wide Start-Transcript
# would capture arbitrary output, credentials and environment details. Instead
# record only lifecycle codes, elapsed time and the launcher's own child ID.
function New-EccDesktopTranscript([string]$Root) {
    return @{
        Root=$Root;Id=[guid]::NewGuid().ToString('N');Clock=[Diagnostics.Stopwatch]::StartNew()
        Lease=$null;Writer=$null;Path=$null;Failed=$false;Skipped=0;Recovered=0
        LastProgress=-1;Closed=$false;Parent=if($startupRequest -cmatch '\A[a-f0-9]{32}\z'){$startupRequest}else{'none'}
    }
}
function Assert-EccDesktopTranscriptStorage($Session) {
    $app=[IO.Path]::GetDirectoryName($PSScriptRoot)
    if(![string]::Equals($app,([string]$Session.Root).TrimEnd('\'),[StringComparison]::OrdinalIgnoreCase)){
        throw 'Use the current portable ECC launcher folder.'
    }
    $folder=LocalPath ([IO.Path]::Combine($app,'Logs\Desktop\Transcripts'))
    $console=[IO.Path]::Combine($folder,'console.log')
    if($Session.Path -and ![string]::Equals($Session.Path,$console,[StringComparison]::OrdinalIgnoreCase)){
        throw 'The launcher transcript path changed.'
    }
    # A startup check cannot cover later profile edits or hard links created
    # while the stream is open. Recheck before the lease, writes and rotation.
    $policy=LocalPath ([IO.Path]::Combine($app,'Modules\DiagnosticPolicy.psm1'))
    Import-Module $policy -Scope Local -ErrorAction Stop -DisableNameChecking
    DiagnosticPolicy\Assert-EccPortableWrite ([IO.Path]::Combine($folder,'.console.lock'))
    DiagnosticPolicy\Assert-EccPortableWrite $console
}
function Move-EccDesktopTranscript($Session) {
    Assert-EccDesktopTranscriptStorage $Session
    $path=$Session.Path
    if (![IO.File]::Exists($path)) { return }
    # Use Classic's same-folder rotation contract. Load its operations types
    # lazily, after the UI closes or when recovering an interrupted session.
    $module=Join-Path (Split-Path $PSScriptRoot) 'Modules\Transcript.psm1'
    Import-Module $module -Scope Local -ErrorAction Stop -DisableNameChecking
    $plan=Transcript\Get-EccTranscriptPlan -Path $path -MaxBytes 0
    if (!$plan.Rotate) { throw 'Cannot rotate a prior transcript.' }
    $null=Transcript\Move-EccTranscriptArchive -Path $path -Archive $plan.Archive
}
function Close-EccDesktopTranscriptHandles($Session) {
    if ($Session.Writer) { try {$Session.Writer.Dispose()} catch {} finally {$Session.Writer=$null} }
    if ($Session.Lease) { try {$Session.Lease.Dispose()} catch {} finally {$Session.Lease=$null} }
}
function Write-EccDesktopTranscript($Session,[string]$Event,[int]$Value=0) {
    if (!$Session -or $Session.Closed) { return }
    $message=switch ($Event) {
        'start' {'Launcher opened.'}
        'stage' {
            if ($Value -lt 0 -or $Value -gt 100 -or ($Value -eq $Session.LastProgress -and !$Session.Failed)) {return}
            $Session.LastProgress=$Value
            if ($Value -le 2) {'Checking desktop package.'}
            elseif ($Value -le 79) {"Checking and preparing prerequisites ($Value%)."}
            elseif ($Value -lt 90) {'Preparing local application storage.'}
            elseif ($Value -lt 100) {'Starting local host and WebView2.'}
            else {'Desktop ready.'}
        }
        'spawn' {"Started desktop process $Value."}
        'failed' {'Startup attempt failed. Check the startup log and package.'}
        'retry' {'Retrying startup.'}
        'recover' {'Checking transcript storage.'}
        'exit' {"Desktop exited with code $Value."}
        'close' {'Launcher ended.'}
        default {return}
    }
    try {
        Assert-EccDesktopTranscriptStorage $Session
        if (!$Session.Writer) {
            $folder=LocalPath ([IO.Path]::Combine($Session.Root,'Logs\Desktop\Transcripts'))
            [void][IO.Directory]::CreateDirectory($folder)
            $lock=LocalPath ([IO.Path]::Combine($folder,'.console.lock'))
            $Session.Lease=[IO.File]::Open($lock,'OpenOrCreate','ReadWrite','None')
            $Session.Path=LocalPath ([IO.Path]::Combine($folder,'console.log'))
            $prior=[IO.File]::Exists($Session.Path)
            if ($prior) { Move-EccDesktopTranscript $Session }
            Assert-EccDesktopTranscriptStorage $Session
            $stream=[IO.File]::Open($Session.Path,'CreateNew','Write','Read')
            try {
                $Session.Writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false))
                $Session.Writer.AutoFlush=$true
            } catch { $stream.Dispose();throw }
            Assert-EccDesktopTranscriptStorage $Session
            $Session.Writer.WriteLine(('{0:o} [CONTEXT] Launcher session {1}.' -f [datetime]::UtcNow,$Session.Id))
            $Session.Writer.WriteLine("[DEBUG] Transcript.ps1 request=$($Session.Id) parent=$($Session.Parent) stage=acquire attempt=$($Session.Skipped+1) target=console.log")
            if ($prior) {$Session.Writer.WriteLine('[WARN] Archived a previous transcript without a confirmed close.')}
            if ($Session.Failed) {
                $Session.Writer.WriteLine("[WARN] Recovered transcript storage. $($Session.Skipped) entries could not be confirmed.")
                $Session.Failed=$false
                $Session.Recovered++
                $Session.Writer.WriteLine("[ERROR] Earlier console.log writes were unconfirmed. Storage recovered. Check this transcript for gaps.")
            }
        }
        $level=if ($Event -eq 'failed' -or ($Event -eq 'exit' -and $Value)) {'ERROR'} else {'CONTEXT'}
        $Session.Writer.WriteLine(('{0:o} [{1}] {2} Elapsed {3} ms.' -f [datetime]::UtcNow,$level,$message,$Session.Clock.ElapsedMilliseconds))
    } catch {
        Close-EccDesktopTranscriptHandles $Session
        $Session.Skipped++
        if (!$Session.Failed) {
            $notice="[ERROR] Transcript.ps1 request=$($Session.Id) console.log unavailable or already owned. Startup can continue. Check for another launcher and verify write access to Logs\Desktop\Transcripts."
            if(Get-Command Write-SetupLog -CommandType Function -ErrorAction SilentlyContinue){Write-SetupLog $notice}
            else{[Console]::Error.WriteLine($notice)}
        }
        $Session.Failed=$true
    }
}
function Stop-EccDesktopTranscript($Session) {
    if (!$Session -or $Session.Closed) {return}
    try {
        Write-EccDesktopTranscript $Session close
        if ($Session.Writer) {
            Assert-EccDesktopTranscriptStorage $Session
            $Session.Writer.WriteLine("[PERF] Transcript.ps1 request=$($Session.Id) sessionMs=$($Session.Clock.ElapsedMilliseconds) drops=$($Session.Skipped) recovered=$($Session.Recovered)")
            $Session.Writer.Dispose()
            $Session.Writer=$null
            Move-EccDesktopTranscript $Session
        }
    } catch {
        $notice="[ERROR] Transcript.ps1 request=$($Session.Id) archive unconfirmed. Verify write access to Logs\Desktop\Transcripts. The next launch will retry."
        if(Get-Command Write-SetupLog -CommandType Function -ErrorAction SilentlyContinue){Write-SetupLog $notice}
        else{[Console]::Error.WriteLine($notice)}
    } finally {
        $Session.Closed=$true
        Close-EccDesktopTranscriptHandles $Session
    }
}
