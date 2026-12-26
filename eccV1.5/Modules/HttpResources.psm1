$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Request-local ownership only. Telemetry contains fixed scalar observations;
# no resource, exception, credential or response text escapes through health.
$script:HttpHealthRoles=@{}
$script:HttpHealthBinding=$null
function New-EccHttpResourceScope {
    param([ValidateSet('discord_api','discord_webhook','launcher_exit','launcher_fallback','palworld_error','satisfactory_api','server_http')][string]$Role,$State)
    $slots=@{}
    foreach($name in @('requestStream','response','responseStream','reader','errorResponse','errorStream','errorReader')){
        $slots[$name]=@{Value=$null;State='not_acquired';Failure='none';Error=$null}
    }
    @{Id=[guid]::NewGuid().ToString('N');Role=$Role;State=$State;Slots=$slots;Primary=$null;Inspection='none';Clock=[Diagnostics.Stopwatch]::StartNew();Last=$null;Completed=$false}
}
function Get-EccHttpFailureKind {
    param($ErrorRecord)
    $currentException=$ErrorRecord.Exception
    while($currentException){
        if($currentException -is [OperationCanceledException]){return 'cancelled'}
        if($currentException -is [Net.WebException]){if($currentException.Status -eq [Net.WebExceptionStatus]::Timeout){return 'timeout'};return 'transport'}
        if($currentException -is [IO.IOException]){return 'io'}
        if($currentException -is [UnauthorizedAccessException]){return 'access'}
        if(-not $currentException.InnerException){break};$currentException=$currentException.InnerException
    }
    'other'
}
function Set-EccHttpPrimary {
    param($Scope,$ErrorRecord)
    if($null -eq $Scope.Primary){$Scope.Primary=$ErrorRecord}
}
function Add-EccHttpResource {
    param($Scope,[ValidateSet('requestStream','response','responseStream','reader','errorResponse','errorStream','errorReader')][string]$Name,$Value)
    if($null -eq $Value){return}
    foreach($slot in $Scope.Slots.Values){if([object]::ReferenceEquals($slot.Value,$Value)){return}}
    if($Scope.Slots[$Name].State -ne 'not_acquired'){throw 'HTTP resource slot already owns a different resource.'}
    $Scope.Slots[$Name].Value=$Value;$Scope.Slots[$Name].State='acquired'
}
function Close-EccHttpResource {
    param($Scope,[ValidateSet('requestStream','response','responseStream','reader','errorResponse','errorStream','errorReader')][string]$Name,[switch]$ThrowOnFailure)
    $slot=$Scope.Slots[$Name]
    if($slot.State -ne 'acquired'){return}
    try{$slot.Value.Close();$slot.State='returned'}
    catch{$slot.State='failed';$slot.Failure=Get-EccHttpFailureKind $_;$slot.Error=$_;if($ThrowOnFailure){throw}}
}
function New-EccHttpResourceReader {
    param($Scope,[ValidateSet('reader','errorReader')][string]$Name,$Stream)
    # Matches the WinPS5.1 default UTF-8 replacement/BOM/buffer behavior while
    # leaving the independently owned stream open for its own close attempt.
    $reader=[IO.StreamReader]::new($Stream,[Text.Encoding]::UTF8,$true,1024,$true)
    Add-EccHttpResource $Scope $Name $reader
    return $reader
}
function Get-EccHttpErrorInfo {
    param($Scope,$ErrorRecord,[switch]$ReadBody)
    $result=@{Status=$null;Body='';Kind=(Get-EccHttpFailureKind $ErrorRecord)}
    try{
        $currentException=$ErrorRecord.Exception
        while($currentException -and $currentException -isnot [Net.WebException] -and $currentException.InnerException){$currentException=$currentException.InnerException}
        $response=$currentException.Response
        if($null -ne $response){
            Add-EccHttpResource $Scope errorResponse $response
            try{
                $delay=$response.Headers['Retry-After']
                if($delay -match '^\d{1,7}(\.\d+)?$'){$result.RetryAfter=[double]::Parse($delay,[Globalization.CultureInfo]::InvariantCulture)}
            }catch{}
            try{$code=$response.StatusCode;if($code -is [int] -or $code -is [Net.HttpStatusCode]){$result.Status=[int]$code}}catch{$Scope.Inspection=Get-EccHttpFailureKind $_}
            if($ReadBody){
                try{
                    $stream=$response.GetResponseStream();Add-EccHttpResource $Scope errorStream $stream
                    if($null -ne $stream){
                        $reader=New-EccHttpResourceReader $Scope errorReader $stream
                        $result.Body=$reader.ReadToEnd()
                        Close-EccHttpResource $Scope errorReader -ThrowOnFailure
                        Close-EccHttpResource $Scope errorStream -ThrowOnFailure
                    }
                }catch{$result.Body='';$Scope.Inspection=Get-EccHttpFailureKind $_}
            }
        }
    }catch{$Scope.Inspection=Get-EccHttpFailureKind $_}
    return $result
}
function Complete-EccHttpResourceScope {
    param($Scope,[switch]$ThrowOnCleanupWithoutPrimary)
    if($Scope.Completed){return}
    # Every independently acquired owner gets one direct close attempt. A
    # failed close is not retried or advertised as release by this scope.
    foreach($name in @('errorReader','errorStream','errorResponse','reader','responseStream','response','requestStream')){Close-EccHttpResource $Scope $name}
    $Scope.Completed=$true
    $firstCleanup=$null
    $row=@{id=$Scope.Id;role=$Scope.Role;primary='none';inspection=$Scope.Inspection;acquired=0L;returned=0L;unconfirmed=0L;elapsedMs=$Scope.Clock.ElapsedMilliseconds;observedUtc=[datetime]::UtcNow.ToString('o')}
    if($Scope.Primary){$row.primary=Get-EccHttpFailureKind $Scope.Primary}
    foreach($name in @('requestStream','response','responseStream','reader','errorResponse','errorStream','errorReader')){
        $slot=$Scope.Slots[$name];$row[$name+'State']=$slot.State;$row[$name+'Failure']=$slot.Failure
        if($slot.State -ne 'not_acquired'){$row.acquired++}
        if($slot.State -eq 'returned'){$row.returned++}
        if($slot.State -eq 'failed'){$row.unconfirmed++;if($null -eq $firstCleanup){$firstCleanup=$slot.Error}}
        $slot.Value=$null
    }
    $Scope.Last=$row
    try{
        if($Scope.Primary){$Scope.Primary.Exception.Data['Ecc.HttpResourceHealth']=$row;$Scope.Primary.Exception.GetBaseException().Data['Ecc.HttpResourceHealth']=$row}
    }catch{}
    # Fixed role map, weak state binding, one latest row per role. No exception
    # or resource is retained by this longer-lived observer.
    try{
        $bound=$null;if($script:HttpHealthBinding){$bound=$script:HttpHealthBinding.Target}
        if(-not $script:HttpHealthRoles -or -not [object]::ReferenceEquals($bound,$Scope.State)){
            $script:HttpHealthRoles=@{};$script:HttpHealthBinding=if($null -ne $Scope.State){[WeakReference]::new($Scope.State)}else{$null}
        }
        if(-not $script:HttpHealthRoles.ContainsKey($Scope.Role)){$script:HttpHealthRoles[$Scope.Role]=@{Calls=0L;Failures=0L;Suppressed=0L;Issue=$false;Clock=[Diagnostics.Stopwatch]::StartNew();LastNotice=0L}}
        $health=$script:HttpHealthRoles[$Scope.Role];$health.Calls++
        $issue=$row.unconfirmed -gt 0 -or $row.inspection -ne 'none'
        $transition='none'
        if($issue){
            $health.Failures++
            if(-not $health.Issue){$transition='failure';$health.LastNotice=$health.Clock.ElapsedMilliseconds}
            elseif($health.Clock.ElapsedMilliseconds-$health.LastNotice -ge 30000){$transition='summary';$health.LastNotice=$health.Clock.ElapsedMilliseconds}
            else{$health.Suppressed++}
            $health.Issue=$true
        }elseif($health.Issue -and $row.acquired -gt 0){$transition='close_calls_returned';$health.Issue=$false}
        $row.transition=$transition;$row.calls=$health.Calls;$row.cleanupIssueScopes=$health.Failures;$row.suppressedScopes=$health.Suppressed
        if($null -ne $Scope.State){
            $latest=@{};if($Scope.State.HttpResourceHealth){foreach($key in @('discord_api','discord_webhook','launcher_exit','launcher_fallback','palworld_error','satisfactory_api','server_http')){if($Scope.State.HttpResourceHealth[$key]){$latest[$key]=$Scope.State.HttpResourceHealth[$key]}}}
            $latest[$Scope.Role]=$row;$Scope.State.HttpResourceHealth=$latest
        }
        if($transition -ne 'none'){
            try{if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::HttpResourceOutcome($row)}}catch{}
        }
        if($transition -ne 'none' -and $null -ne $Scope.State){
            $level=if($transition -eq 'close_calls_returned'){'INFO'}else{'WARN'}
            try{if($null -ne $Scope.State.LogQueue){$Scope.State.LogQueue.Enqueue("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')][$level][HttpResources] role=$($Scope.Role); transition=$transition; primary=$($row.primary); acquired=$($row.acquired); closeReturned=$($row.returned); unconfirmed=$($row.unconfirmed); suppressedScopes=$($health.Suppressed). Close-call return does not prove physical release or delivery.")}}catch{}
        }
    }catch{}
    if($ThrowOnCleanupWithoutPrimary -and $null -eq $Scope.Primary -and $null -ne $firstCleanup){throw $firstCleanup}
}
Export-ModuleMember -Function New-EccHttpResourceScope,Get-EccHttpFailureKind,Set-EccHttpPrimary,Add-EccHttpResource,Close-EccHttpResource,New-EccHttpResourceReader,Get-EccHttpErrorInfo,Complete-EccHttpResourceScope

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.HttpResources' $script:eccImportClock $false}
