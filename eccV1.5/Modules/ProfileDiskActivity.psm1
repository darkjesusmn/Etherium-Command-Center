if(-not ('Ecc.ProfileDiskActivity' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot ProfileDiskActivity.cs) -ReferencedAssemblies System.Core}
function New-EccProfileDiskActivity {
    param([double]$StartSeconds=([double][Diagnostics.Stopwatch]::GetTimestamp()/[Diagnostics.Stopwatch]::Frequency))
    [Ecc.ProfileDiskActivity]::new($StartSeconds)
}
Export-ModuleMember -Function New-EccProfileDiskActivity
