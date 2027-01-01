# C# source for the standalone desktop tests that compile a subset of the host.
# Call in a child scope. Most tests already include the complete DiagnosticExports class.
param([System.Collections.IDictionary]$Hashes,[switch]$IncludeDiagnostics)
$ErrorActionPreference='Stop'
if($PSScriptRoot -notmatch '^[A-Z]:\\'){throw 'Use a local desktop checkout.'}
if($null -ne $Hashes){$Hashes['Desktop/Test-StorageGuards.ps1']=(Get-FileHash -LiteralPath $PSCommandPath).Hash}

function Read-GuardSection([string]$Name,[string]$Start,[string]$End=''){
    $relative="Desktop/Host/$Name.cs"
    $path=Join-Path $PSScriptRoot "Host/$Name.cs"
    for($part=$path;$part;$part=Split-Path $part){
        if((Get-Item -LiteralPath $part -Force).Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Linked guard source.'}
    }
    if($null -ne $Hashes -and !$Hashes.Contains($relative)){$Hashes[$relative]=(Get-FileHash -LiteralPath $path).Hash}
    $raw=[IO.File]::ReadAllText($path)
    $first=$raw.IndexOf($Start,[StringComparison]::Ordinal)
    if($first -lt 0){throw "Missing start marker in $Name"}
    $last=if($End){$raw.IndexOf($End,$first,[StringComparison]::Ordinal)}else{$raw.Length}
    if($last -le $first){throw "Missing end marker in $Name"}
    $raw.Substring($first,$last-$first)
}

$guards=@"
internal sealed partial class StorageInventory {
$(Read-GuardSection PortableWrites 'private static readonly string[] OwnedFolders' 'internal static string CapturePath')
$(Read-GuardSection StorageInventory '[DllImport' 'internal static Report Scan')
$(Read-GuardSection StorageGameFolders 'private static bool ContainsFolder' 'private static bool PlainPath')
}
"@
if($IncludeDiagnostics){
    $guards+=[Environment]::NewLine+@"
internal static class DiagnosticExports {
$(Read-GuardSection DiagnosticExports 'internal static void Check' 'private object ExportJournal')
$(Read-GuardSection DiagnosticExports '[StructLayout(LayoutKind.Sequential)]')
"@
}
$guards
