# Read-only coverage check using the same thumbnail resolver as the desktop worker.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\DesktopImages.ps1"
Add-Type -AssemblyName System.Drawing
$Root=Split-Path $PSScriptRoot
$modules=Join-Path $Root Modules
$symbols=[regex]::Matches([IO.File]::ReadAllText("$PSScriptRoot\Web\images.js"),"(?m)^  \['([^']+)',\s*'M")|ForEach-Object {$_.Groups[1].Value}
foreach($game in 'ProjectZomboid','Minecraft','Hytale'){
    foreach($kind in 'Item','Vehicle'){
        if($kind -eq 'Vehicle' -and $game -ne 'ProjectZomboid'){continue}
        $catalog=Get-Content -Raw -Encoding UTF8 "$Root\Config\${game}Vanilla${kind}Catalog.json"|ConvertFrom-Json
        $used=0
        $missing=@()
        $script:desktopImages.maps["$game/$kind"]=@(@{base="$Root\Packaging\CatalogAssets\$game"})
        foreach($item in $catalog){
            $row=@{}
            Add-DesktopThumbnail $game $kind $item $row
            if($row.thumbnail){continue}
            if(!$row.imageError -and $item.FullType -cin $symbols){$used++;continue}
            $missing+=$item.FullType
        }
        "$game $kind · $($catalog.Count) entries · $used ECC symbols · $($missing.Count) missing"
        if($missing){throw ($missing -join ', ')}
    }
}
