$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# State belongs to the caller's module. Only fixed roles and scalar facts
# survive a visit. Never key this table by a profile, filename or cache key.
function New-EccCatalogCacheState {
    param([scriptblock]$Notice,[scriptblock]$Trace)
    @{Slots=@{};Notice=$Notice;Trace=$Trace;Generation=0L}
}

function Set-EccCacheObservation {
    param($State,
        [ValidateSet('pz_item','pz_vehicle','pz_item_lookup','pz_vehicle_lookup','minecraft','minecraft_jar','minecraft_sync','minecraft_bundle','hytale_bundle','pz_item_bundle','pz_vehicle_bundle','minecraft_manifest','hytale_manifest','pz_manifest','pz_vehicle_manifest','pz_import','launch','defaults')][string]$Role,
        [ValidateSet('read','save')][string]$Action,
        [ValidateSet('missing','hit','portable_hit','invalid','schema_missing','unreadable','cancelled','save_failed','published','empty')][string]$Outcome,
        [int]$Rows=0,[bool]$Portable=$false,[bool]$CleanupPending=$false)
    # Diagnostic failures must never change data, cancellation or publication.
    try {
        $key=$Role+'_'+$Action
        $old=$State.Slots[$key]
        $failure=$Outcome -in 'invalid','schema_missing','unreadable','save_failed'
        $success=$Outcome -in 'hit','portable_hit','published','empty'
        $State.Generation++
        $row=@{Role=$Role;Action=$Action;Outcome=$Outcome;Rows=$Rows;Portable=$Portable
            Generation=$State.Generation;ObservedUtc=[datetime]::UtcNow;Failures=[long]$old.Failures+[int]$failure
            Blocked=($failure -or ($old.Blocked -and !$success));CleanupPending=$CleanupPending
            UsableInMemory=($Rows -gt 0);Publication=if($Action -eq 'read'){'not_attempted'}elseif($Outcome -eq 'published'){'returned'}else{'unconfirmed'}}
        $State.Slots[$key]=$row
        if($null -ne $State.Visit){$State.Visit[$key]=$row.Clone()}
        if($State.Trace -and ($Role -notmatch '(_manifest|_import)$' -or $old.Outcome -ne $Outcome)){
            $event=switch($Outcome){
                schema_missing {'invalid'}
                portable_hit {'hit'}
                published {'saved'}
                save_failed {'save-failed'}
                missing {'miss'}
                default {$Outcome}
            }
            try{
                if($Portable){[void](& $State.Trace 'catalog-cache-portable-fallback' 0)}
                [void](& $State.Trace ('catalog-cache-'+$event) $Rows)
            }catch{}
        }
        if($failure -and !$old.Blocked){
            $detail=if($Action -eq 'save'){'The in-memory result is unchanged. Publication is unconfirmed.'}else{'The cached data could not be used.'}
            if($CleanupPending){$detail+=' Temporary file cleanup is unconfirmed.'}
            [void](& $State.Notice WARN "Catalog $Role $Action outcome $Outcome. $detail")
        }elseif($old.Blocked -and $success){
            [void](& $State.Notice INFO "Catalog $Role $Action returned successfully after a previous failure.")
        }
    } catch {}
}

function Read-EccCatalogCache {
    param($State,[string]$Role,[scriptblock]$Locate,[object[]]$Arguments,[scriptblock]$Fallback,
        [scriptblock]$Resolve,[ValidateSet('rows','pz','object')][string]$Shape='rows',[string]$RequiredField)
    if($script:eccModuleProbe){$eccCall=[Diagnostics.Stopwatch]::StartNew();$eccFault=$false}
    try{
    $phase='read';$portable=$false
    try {
        $ErrorActionPreference='Stop'
        $path=& $Locate @Arguments
        if(!(Test-Path -LiteralPath $path -ErrorAction Stop)){
            $path=if($Fallback){& $Fallback @Arguments}
            if(!$path -or !(Test-Path -LiteralPath $path -ErrorAction Stop)){
                Set-EccCacheObservation $State $Role read missing
                return $null
            }
            $portable=$true
        }
        $text=Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop
        $phase='parse'
        if($Shape -ne 'object' -and $text -match '^\s*\[\s*\]\s*$'){
            Set-EccCacheObservation $State $Role read empty 0 $portable
            return @()
        }
        $raw=ConvertFrom-Json -InputObject $text -ErrorAction Stop
        if($null -eq $raw){throw 'No cache document.'}
        if($Shape -eq 'object'){
            if($RequiredField -and $raw.$RequiredField -isnot [Management.Automation.PSCustomObject]){
                Set-EccCacheObservation $State $Role read schema_missing 0 $portable
                return $null
            }
            if($raw -isnot [Management.Automation.PSCustomObject]){throw 'Invalid document shape.'}
        }else{
            foreach($entry in @($raw)){
                if($entry -isnot [Management.Automation.PSCustomObject] -or ($Shape -eq 'pz' -and !$entry.FullType) -or (!$entry.FullType -and !$entry.ItemId)){throw 'Invalid cache row.'}
            }
        }
        $phase='resolve'
        if($Resolve){[void](& $Resolve $raw)}
        $outcome=if($portable){'portable_hit'}else{'hit'}
        Set-EccCacheObservation $State $Role read $outcome @($raw).Count $portable
        return $raw
    }catch{
        if($_.Exception.GetBaseException() -is [OperationCanceledException] -or $_.Exception -is [Management.Automation.PipelineStoppedException]){
            Set-EccCacheObservation $State $Role read cancelled 0 $portable
            throw
        }
        $outcome=if($phase -eq 'parse'){'invalid'}else{'unreadable'}
        Set-EccCacheObservation $State $Role read $outcome 0 $portable
        return $null
    }

    }catch{$eccFault=$true;throw}finally{if($script:eccModuleProbe){& $script:eccModuleProbe 'Read-EccCatalogCache' $eccCall $eccFault}}
}

function Assert-EccCachePath([string]$Path){
    if(('Ecc.Diagnostics' -as [type]) -and [Ecc.Diagnostics].GetMethod('AssertPortableWrite')){
        [Ecc.Diagnostics]::AssertPortableWrite((Split-Path -Parent $PSScriptRoot),$Path)
    }else{
        Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1) -ErrorAction Stop
        Assert-EccPortableWrite $Path
    }
}
function Write-EccCatalogCache {
    param($State,[string]$Role,[scriptblock]$Locate,[object[]]$Arguments,$Document,[scriptblock]$Serialize,$Receipt)
    if($script:eccModuleProbe){$eccCall=[Diagnostics.Stopwatch]::StartNew();$eccFault=$false}
    try{
    $outcome='save_failed';$temp=$null;$cleanupPending=$false
    try{
        $ErrorActionPreference='Stop'
        $path=& $Locate @Arguments
        Assert-EccCachePath $path
        $json=if($Document -is [array] -and !$Document.Length){'[]'}else{& $Serialize $Document}
        if($json -isnot [string] -or [string]::IsNullOrWhiteSpace($json)){throw 'Empty serialization.'}
        # Publish from a sibling so a failed write cannot truncate a prior
        # usable cache. A returned replace does not certify durable storage.
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
        $candidate=[IO.Path]::Combine([IO.Path]::GetDirectoryName($path),[IO.Path]::GetRandomFileName())
        $stream=[IO.File]::Open($candidate,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        $temp=$candidate
        try{
            $writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false))
            try{$writer.Write($json)}finally{$writer.Dispose()}
        }finally{$stream.Dispose()}
        if([IO.File]::Exists($path)){[IO.File]::Replace($temp,$path,[NullString]::Value)}
        else{[IO.File]::Move($temp,$path)}
        $temp=$null
        $outcome='published'
    }catch{
        if($_.Exception.GetBaseException() -is [OperationCanceledException] -or $_.Exception -is [Management.Automation.PipelineStoppedException]){
            $outcome='cancelled'
            throw
        }
    }finally{
        if($temp){try{[IO.File]::Delete($temp)}catch{$cleanupPending=$true}}
        $count=if($null -eq $Document){0}else{@($Document).Count}
        Set-EccCacheObservation $State $Role save $outcome $count $false $cleanupPending
        try{if($Receipt){$Receipt.CachePublication=$outcome}}catch{} # Optional status cannot replace cancellation.
    }

    }catch{$eccFault=$true;throw}finally{if($script:eccModuleProbe){& $script:eccModuleProbe 'Write-EccCatalogCache' $eccCall $eccFault}}
}
Export-ModuleMember -Function New-EccCatalogCacheState,Read-EccCatalogCache,Write-EccCatalogCache,Set-EccCacheObservation,Assert-EccCachePath

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.CatalogCache' $script:eccImportClock $false}
