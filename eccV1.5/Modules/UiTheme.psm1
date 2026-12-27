$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Add-Type -AssemblyName System.Windows.Forms,System.Drawing
if(-not ('Ecc.UiThemes' -as [type])){
    Add-Type -LiteralPath (Join-Path $PSScriptRoot UiTheme.cs) -ReferencedAssemblies System.Windows.Forms,System.Drawing,System.Core
}
function Get-EccDesktopMode {
    param([string]$Root = (Split-Path -Parent $PSScriptRoot))
    # A local, disposable preference. Never modify the operator's saved theme.
    try {
        $file = [IO.FileInfo]::new((Join-Path $Root 'ecc-ui.mode'))
        if ($file.Exists -and $file.Length -le 64 -and
            [IO.File]::ReadAllText($file.FullName).Trim() -ceq 'eccV1.5') {
            return 'eccV1.5'
        }
    } catch { return 'Classic' }
    return 'Classic'
}
function Get-EccPresentationTheme {
    param([string]$Mode,[string]$Name)
    if ($Mode -eq 'eccV1.5' -and ([Ecc.UiThemes]::Get($Name)).Name -eq 'Midnight') {
        return 'eccV1.5'
    }
    return $Name
}
function Get-EccTheme {
    param([string]$Name='Midnight')
    if($script:eccModuleProbe){$eccCall=[Diagnostics.Stopwatch]::StartNew();$eccFault=$false}
    try{
    [Ecc.UiThemes]::Get($Name)

    }catch{$eccFault=$true;throw}finally{if($script:eccModuleProbe){& $script:eccModuleProbe 'Get-EccTheme' $eccCall $eccFault}}
}
Export-ModuleMember -Function Get-EccTheme,Get-EccDesktopMode,Get-EccPresentationTheme

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.UiTheme' $script:eccImportClock $false}
