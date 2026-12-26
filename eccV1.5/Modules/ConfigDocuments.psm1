$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot 'Operations.psm1')
Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1')
Add-Type -AssemblyName System.Web.Extensions
if(-not ('Ecc.ConfigFiles' -as [type])){Add-Type -LiteralPath (Join-Path $PSScriptRoot 'ConfigFiles.cs')}
function _GetConfigValueKind {
        param([string]$Value)

        $trimmed = if ($null -eq $Value) { '' } else { $Value.Trim() }
        if ($trimmed -match '^(?i:true|false|yes|no|on|off)$') { return 'bool' }
        $intVal = 0
        if ([int]::TryParse($trimmed, [ref]$intVal)) { return 'int' }
        $doubleVal = 0.0
        if ([double]::TryParse($trimmed, [ref]$doubleVal)) { return 'number' }
        if ($trimmed.Length -gt 90) { return 'multiline' }
        return 'text'
    }
function _ConvertGeneratedJsonValueToText {
        param([object]$Value)

        if ($null -eq $Value) { return '' }
        if ($Value -is [bool]) {
            if ($Value) { return 'true' }
            return 'false'
        }
        return [string]$Value
    }
function _AddGeneratedJsonEntries {
        param(
            [object]$Node,
            [string]$Path,
            [string]$Section,
            [System.Collections.ArrayList]$Entries,
            [ref]$EntryIndex
        )

        if ($null -eq $Node) {
            $keyName = if ([string]::IsNullOrWhiteSpace($Path)) { 'value' } else { ($Path -split '\.')[-1] }
            [void]$Entries.Add([pscustomobject][ordered]@{
                Type='entry'; Raw=''; Section=$Section; Key=$keyName; Value=''; OriginalValue=''; Kind='text';
                EntryId="entry_$($EntryIndex.Value)"; Format='json'; JsonPath=$Path; JsonValueType='null'
            })
            $EntryIndex.Value++
            return
        }

        if ($Node -is [System.Collections.IDictionary]) {
            foreach ($key in @($Node.Keys)) {
                $childPath = if ([string]::IsNullOrWhiteSpace($Path)) { [string]$key } else { "$Path.$key" }
                $childSection = if ([string]::IsNullOrWhiteSpace($Path)) { 'General' } else { $Path }
                _AddGeneratedJsonEntries -Node $Node[$key] -Path $childPath -Section $childSection -Entries $Entries -EntryIndex $EntryIndex
            }
            return
        }

        if ($Node -is [System.Management.Automation.PSCustomObject]) {
            foreach ($prop in @($Node.PSObject.Properties)) {
                $childPath = if ([string]::IsNullOrWhiteSpace($Path)) { [string]$prop.Name } else { "$Path.$($prop.Name)" }
                $childSection = if ([string]::IsNullOrWhiteSpace($Path)) { 'General' } else { $Path }
                _AddGeneratedJsonEntries -Node $prop.Value -Path $childPath -Section $childSection -Entries $Entries -EntryIndex $EntryIndex
            }
            return
        }

        if ($Node -is [System.Collections.IList] -and -not ($Node -is [string])) {
            for ($i = 0; $i -lt $Node.Count; $i++) {
                $childPath = if ([string]::IsNullOrWhiteSpace($Path)) { "[$i]" } else { "$Path[$i]" }
                $childSection = if ([string]::IsNullOrWhiteSpace($Path)) { 'General' } else { $Path }
                _AddGeneratedJsonEntries -Node $Node[$i] -Path $childPath -Section $childSection -Entries $Entries -EntryIndex $EntryIndex
            }
            return
        }

        $jsonType = 'text'
        if ($Node -is [bool]) { $jsonType = 'bool' }
        elseif ($Node -is [int] -or $Node -is [long]) { $jsonType = 'int' }
        elseif ($Node -is [double] -or $Node -is [decimal] -or $Node -is [single]) { $jsonType = 'number' }

        $textValue = _ConvertGeneratedJsonValueToText -Value $Node
        $keyName = if ([string]::IsNullOrWhiteSpace($Path)) { 'value' } else { ($Path -split '\.')[-1] -replace '\[\d+\]$','' }
        if ([string]::IsNullOrWhiteSpace($keyName)) { $keyName = $Path }
        [void]$Entries.Add([pscustomobject][ordered]@{
            Type='entry'; Raw=''; Section=$Section; Key=$keyName; Value=$textValue; OriginalValue=$textValue; Kind=$jsonType;
            EntryId="entry_$($EntryIndex.Value)"; Format='json'; JsonPath=$Path; JsonValueType=$jsonType
        })
        $EntryIndex.Value++
    }
function _GetGeneratedJsonPathSegments {
        param([string]$Path)

        $segments = New-Object System.Collections.Generic.List[object]
        if ([string]::IsNullOrWhiteSpace($Path)) { return ,@() }

        foreach ($part in @($Path -split '\.')) {
            if ([string]::IsNullOrWhiteSpace($part)) { continue }
            $name = ($part -replace '\[\d+\]','')
            if (-not [string]::IsNullOrWhiteSpace($name)) { $segments.Add($name) | Out-Null }
            foreach ($match in [regex]::Matches($part, '\[(\d+)\]')) {
                $segments.Add([int]$match.Groups[1].Value) | Out-Null
            }
        }

        return ,@($segments)
    }
function _SetGeneratedJsonPathValue {
        param(
            [ref]$Root,
            [object[]]$Segments,
            [object]$Value
        )

        if ($null -eq $Segments -or $Segments.Count -eq 0) {
            $Root.Value = $Value
            return
        }

        if ($null -eq $Root.Value) {
            $Root.Value = if ($Segments[0] -is [int]) { New-Object System.Collections.ArrayList } else { [ordered]@{} }
        }

        $current = $Root.Value
        for ($i = 0; $i -lt $Segments.Count; $i++) {
            $segment = $Segments[$i]
            $isLast = ($i -eq ($Segments.Count - 1))
            $nextSegment = if (-not $isLast) { $Segments[$i + 1] } else { $null }

            if ($segment -is [int]) {
                if (-not ($current -is [System.Collections.IList])) {
                    throw "JSON path segment [$segment] expected an array container."
                }

                while ($current.Count -le $segment) {
                    [void]$current.Add($null)
                }

                if ($isLast) {
                    $current[$segment] = $Value
                } else {
                    if ($null -eq $current[$segment]) {
                        $current[$segment] = if ($nextSegment -is [int]) { New-Object System.Collections.ArrayList } else { [ordered]@{} }
                    }
                    $current = $current[$segment]
                }
                continue
            }

            if ($current -isnot [System.Collections.IDictionary]) {
                throw "JSON path segment '$segment' expected an object container."
            }

            if ($isLast) {
                $current[$segment] = $Value
            } else {
                if (-not $current.ContainsKey($segment) -or $null -eq $current[$segment]) {
                    $current[$segment] = if ($nextSegment -is [int]) { New-Object System.Collections.ArrayList } else { [ordered]@{} }
                }
                $current = $current[$segment]
            }
        }
    }
function _GetGeneratedXmlSiblingIndex {
        param([System.Xml.XmlNode]$Node)

        if ($null -eq $Node -or $null -eq $Node.ParentNode) { return 1 }
        $index = 0
        foreach ($sibling in @($Node.ParentNode.ChildNodes)) {
            if ($sibling.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            if ($sibling.Name -ne $Node.Name) { continue }
            $index++
            if ($sibling -eq $Node) { return $index }
        }
        return 1
    }
function _GetGeneratedXmlNodePath {
        param([System.Xml.XmlNode]$Node)

        if ($null -eq $Node) { return '' }
        $parts = New-Object System.Collections.Generic.List[string]
        $current = $Node
        while ($current -and $current.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            $parts.Insert(0, "/$($current.Name)[$(_GetGeneratedXmlSiblingIndex -Node $current)]")
            $current = $current.ParentNode
            if ($current -and $current.NodeType -eq [System.Xml.XmlNodeType]::Document) { break }
        }
        return ($parts -join '')
    }
function _AddGeneratedXmlEntries {
        param(
            [System.Xml.XmlNode]$Node,
            [System.Collections.ArrayList]$Entries,
            [ref]$EntryIndex
        )

        if ($null -eq $Node -or $Node.NodeType -ne [System.Xml.XmlNodeType]::Element) { return }

        $nodePath = _GetGeneratedXmlNodePath -Node $Node
        $section = if ($Node.ParentNode -and $Node.ParentNode.NodeType -eq [System.Xml.XmlNodeType]::Element) { $Node.ParentNode.Name } else { 'General' }
        $nameAttr = if ($Node.Attributes) { $Node.Attributes['name'] } else { $null }
        $valueAttr = if ($Node.Attributes) { $Node.Attributes['value'] } else { $null }
        $elementChildren = @($Node.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
        $textChildren = @($Node.ChildNodes | Where-Object {
            $_.NodeType -eq [System.Xml.XmlNodeType]::Text -or $_.NodeType -eq [System.Xml.XmlNodeType]::CDATA
        })
        $significantText = @($textChildren | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Value) })

        if ($nameAttr -and $valueAttr -and $elementChildren.Count -eq 0 -and $significantText.Count -eq 0) {
            $displayKey = [string]$nameAttr.Value
            $displayValue = [string]$valueAttr.Value
            if (-not [string]::IsNullOrWhiteSpace($displayKey)) {
                [void]$Entries.Add([pscustomobject][ordered]@{
                    Type='entry'; Raw=''; Section=$section; Key=$displayKey; Value=$displayValue; OriginalValue=$displayValue;
                    Kind=(_GetConfigValueKind -Value $displayValue); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                    XmlPath=$nodePath; XmlKind='attribute_pair'; XmlName='value'; XmlKeyName='name'; XmlKeyValue=$displayKey
                })
                $EntryIndex.Value++

                foreach ($attr in @($Node.Attributes)) {
                    if ($attr.Name -in @('name','value')) { continue }
                    $value = [string]$attr.Value
                    [void]$Entries.Add([pscustomobject][ordered]@{
                        Type='entry'; Raw=''; Section=$section; Key=("{0}.{1}" -f $displayKey, $attr.Name); Value=$value; OriginalValue=$value;
                        Kind=(_GetConfigValueKind -Value $value); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                        XmlPath=$nodePath; XmlKind='attribute'; XmlName=$attr.Name
                    })
                    $EntryIndex.Value++
                }
                return
            }
        }

        foreach ($attr in @($Node.Attributes)) {
            $value = [string]$attr.Value
            [void]$Entries.Add([pscustomobject][ordered]@{
                Type='entry'; Raw=''; Section=$section; Key="@$($attr.Name)"; Value=$value; OriginalValue=$value;
                Kind=(_GetConfigValueKind -Value $value); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                XmlPath=$nodePath; XmlKind='attribute'; XmlName=$attr.Name
            })
            $EntryIndex.Value++
        }

        if ($elementChildren.Count -gt 0 -and $significantText.Count -gt 0) {
            $refusal=[Management.Automation.RuntimeException]::new("Mixed-content XML at $nodePath needs the raw editor.")
            $refusal.Data['EccConfigFallback']='mixed_xml';throw $refusal
        }

        if ($elementChildren.Count -eq 0) {
            $textValue = ''
            if ($textChildren.Count -gt 0) { $textValue = [string]::Join('', @($textChildren | ForEach-Object { [string]$_.Value })) }
            [void]$Entries.Add([pscustomobject][ordered]@{
                Type='entry'; Raw=''; Section=$section; Key=$Node.Name; Value=$textValue; OriginalValue=$textValue;
                Kind=(_GetConfigValueKind -Value $textValue); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                XmlPath=$nodePath; XmlKind='text'; XmlName=$Node.Name
            })
            $EntryIndex.Value++
        } else {
            foreach ($child in $elementChildren) {
                _AddGeneratedXmlEntries -Node $child -Entries $Entries -EntryIndex $EntryIndex
            }
        }
    }
function _ConvertGeneratedJsonControlValue {
        param(
            [string]$Value,
            [string]$JsonValueType
        )

        switch ("$JsonValueType".ToLowerInvariant()) {
            'bool' {
                $normalized = [string]$Value
                return @('true','yes','on','1') -contains $normalized.Trim().ToLowerInvariant()
            }
            'int' {
                $intVal = 0
                [void][int]::TryParse([string]$Value, [ref]$intVal)
                return $intVal
            }
            'number' {
                $numVal = 0.0
                [void][double]::TryParse([string]$Value, [ref]$numVal)
                return $numVal
            }
            'null' { return $null }
            default { return [string]$Value }
        }
    }
function _ParseLegacyConfig {
        param(
            [string]$Content,
            [string]$Extension,$Operation
        )

        # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan76 = [Ecc.Diagnostics]::Begin('function:_ParseGeneratedConfig', 'ConfigDocuments.psm1:284', $null)
        [Ecc.Diagnostics]::CountMetric('configCharacters', $Content.Length)
        try {
        $supported = @('.ini','.cfg','.conf','.properties','.txt')
        $extLower = "$Extension".ToLowerInvariant()
        if ($extLower -eq '.json') {
            try {
                $jsonRoot = $null
                if (-not [string]::IsNullOrWhiteSpace($Content)) {
                    $jsonRoot = $Content | ConvertFrom-Json -ErrorAction Stop
                }
                $entries = New-Object System.Collections.ArrayList
                $entryIndex = 0
                _AddGeneratedJsonEntries -Node $jsonRoot -Path '' -Section 'General' -Entries $entries -EntryIndex ([ref]$entryIndex)
                $hasEditable = @($entries | Where-Object { $_.Type -eq 'entry' }).Count -gt 0
                if (-not $hasEditable) {
                    return @{ Supported = $false; Reason = 'No editable JSON settings were detected in this file.'; Lines = @(); Entries = @(); FallbackCategory='no_editable' }
                }
                return @{ Supported = $true; Reason = ''; Lines = @(); Entries = @($entries) }
            } catch {
                return @{ Supported = $false; Reason = "This JSON file could not be parsed for the generated editor: $($_.Exception.Message)"; Lines = @(); Entries = @(); FallbackCategory='parse_failed' }
            }
        }
        if ($extLower -eq '.xml') {
            try {
                $xmlDoc = New-Object System.Xml.XmlDocument
                $xmlDoc.PreserveWhitespace = $true; $xmlDoc.XmlResolver=$null
                $xmlDoc.LoadXml([string]$Content)
                $entries = New-Object System.Collections.ArrayList
                $entryIndex = 0
                if ($xmlDoc.DocumentElement) {
                    _AddGeneratedXmlEntries -Node $xmlDoc.DocumentElement -Entries $entries -EntryIndex ([ref]$entryIndex)
                }
                $hasEditable = @($entries | Where-Object { $_.Type -eq 'entry' }).Count -gt 0
                if (-not $hasEditable) {
                    return @{ Supported = $false; Reason = 'No editable XML settings were detected in this file.'; Lines = @(); Entries = @(); FallbackCategory='no_editable' }
                }
                return @{ Supported = $true; Reason = ''; Lines = @(); Entries = @($entries) }
            } catch {
                $category=if([string]::IsNullOrWhiteSpace($Content)){'empty'}else{_GetEccConfigFallbackTag $_.Exception 'parse_failed'}
                return @{ Supported = $false; Reason = "This XML file needs the raw editor: $($_.Exception.Message)"; Lines = @(); Entries = @(); FallbackCategory=$category }
            }
        }
        if ($extLower -eq '.lua') {
            $lines = @()
            if ($null -ne $Content) { $lines = $Content -split "\r\n|\n|\r" }
            $entries = New-Object System.Collections.ArrayList
            $sectionStack = New-Object System.Collections.Generic.List[string]
            $entryIndex = 0
            $sawEditable = $false
            $rootName = ''

            foreach ($line in $lines) { [Ecc.ConfigFiles]::Check($Operation)
                if ($line -match '^\s*$') {
                    [void]$entries.Add([pscustomobject][ordered]@{ Type='blank'; Raw=$line; Section=if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { '' } })
                    continue
                }
                if ($line -match '^\s*--') {
                    [void]$entries.Add([pscustomobject][ordered]@{ Type='comment'; Raw=$line; Section=if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { '' } })
                    continue
                }
                if ($line -match '^\s*([A-Za-z0-9_]+)\s*=\s*\{\s*(--.*)?$') {
                    $name = $Matches[1]
                    $isRoot = ($sectionStack.Count -eq 0)
                    if ($isRoot) {
                        $rootName = $name
                    } else {
                        [void]$entries.Add([pscustomobject][ordered]@{ Type='section'; Raw=$line; Section=$name; Name=$name; IsLuaSection=$true })
                    }
                    $sectionStack.Add($name)
                    [void]$entries.Add([pscustomobject][ordered]@{ Type='lua_table_start'; Raw=$line; Section=$name; Name=$name; IsRoot=$isRoot })
                    continue
                }
                if ($line -match '^\s*\}\s*,?\s*(--.*)?$') {
                    $sectionName = if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { '' }
                    [void]$entries.Add([pscustomobject][ordered]@{ Type='lua_table_end'; Raw=$line; Section=$sectionName })
                    if ($sectionStack.Count -gt 0) { $sectionStack.RemoveAt($sectionStack.Count - 1) }
                    continue
                }
                if ($line -match '^\s*([A-Za-z0-9_]+)\s*=\s*((?:true|false|-?\d+(?:\.\d+)?|"(?:\\.|[^"\\])*"|''(?:\\.|[^''\\])*''))(\s*,?\s*(?:--.*)?)$') {
                    $key = $Matches[1]
                    $value = $Matches[2].Trim()
                    $trailing = $Matches[3]
                    if ($value -like '{*' -or $value -match '^function\b') {
                        [void]$entries.Add([pscustomobject][ordered]@{
                            Type='raw'; Raw=$line; Section=if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { $rootName }
                        })
                        continue
                    }
                    $kind = _GetConfigValueKind -Value ($value.Trim('"'))
                [void]$entries.Add([pscustomobject][ordered]@{
                    Type='entry'; Raw=$line; Section=if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { $rootName };
                    Key=$key; Value=$value; OriginalValue=$value; Kind=$kind; EntryId="entry_$entryIndex"; Format='lua'; TrailingComma=$trailing; LuaSuffix=$trailing
                })
                    $entryIndex++
                    $sawEditable = $true
                    continue
                }

                [void]$entries.Add([pscustomobject][ordered]@{
                    Type='raw'; Raw=$line; Section=if ($sectionStack.Count -gt 0) { $sectionStack[$sectionStack.Count - 1] } else { $rootName }
                })
                continue
            }

            if (-not $sawEditable) {
                return @{ Supported = $false; Reason = 'No editable Lua settings were detected in this file.'; Lines = $lines; Entries = @($entries); FallbackCategory='no_editable' }
            }

            return @{ Supported = $true; Reason = ''; Lines = $lines; Entries = @($entries) }
        }
        if ($supported -notcontains $extLower) {
            return @{ Supported = $false; Reason = "Generated editor is not enabled for $Extension files yet."; Lines = @(); Entries = @(); FallbackCategory='unsupported_format' }
        }

        $lines = @()
        if ($null -ne $Content) { $lines = $Content -split "\r\n|\n|\r" }
        $entries = New-Object System.Collections.ArrayList
        $currentSection = 'General'
        $entryIndex = 0

        foreach ($line in $lines) { [Ecc.ConfigFiles]::Check($Operation)
            if ($line -match '^\s*$') {
                [void]$entries.Add([pscustomobject][ordered]@{ Type='blank'; Raw=$line; Section=$currentSection })
                continue
            }
            if ($line -match '^\s*[#;]') {
                [void]$entries.Add([pscustomobject][ordered]@{ Type='comment'; Raw=$line; Section=$currentSection })
                continue
            }
            if ($line -match '^\s*\[(.+?)\]\s*$') {
                $currentSection = $Matches[1].Trim()
                [void]$entries.Add([pscustomobject][ordered]@{ Type='section'; Raw=$line; Section=$currentSection; Name=$currentSection })
                continue
            }
            if ($line -match '^(\s*)([^=:#]+?)(\s*)(=|:)(\s*)(.*)$') {
                $key = $Matches[2].Trim()
                $value = $Matches[6]
                $kind = _GetConfigValueKind -Value $value
                [void]$entries.Add([pscustomobject][ordered]@{
                    Type='entry'; Raw=$line; Section=$currentSection; Key=$key; Value=$value; OriginalValue=$value; Kind=$kind;
                    Leading=$Matches[1]; SepLeft=$Matches[3]; Separator=$Matches[4]; SepRight=$Matches[5];
                    EntryId="entry_$entryIndex"
                })
                $entryIndex++
                continue
            }

            # Keep unfamiliar lines verbatim instead of rejecting the whole file.
            # The generated editor will still expose any recognized key/value rows,
            # while save serialization preserves passthrough lines unchanged.
            [void]$entries.Add([pscustomobject][ordered]@{
                Type='raw'; Raw=$line; Section=$currentSection
            })
            continue
        }

        $hasEditable = @($entries | Where-Object { $_.Type -eq 'entry' }).Count -gt 0
        if (-not $hasEditable) {
            return @{ Supported = $false; Reason = 'No editable key/value settings were detected in this file.'; Lines = $lines; Entries = @($entries); FallbackCategory='no_editable' }
        }

        return @{ Supported = $true; Reason = ''; Lines = $lines; Entries = @($entries) }

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan76, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan76) }
    }

function _GetEccConfigFallbackTag {
    param([Exception]$Exception,[string]$Default='unknown')
    # Read only tags authored at refusal sites. Exception messages and config
    # paths/keys remain private operator guidance, never diagnostic categories.
    for($i=0;$Exception -and $i -lt 8;$i++){
        if($Exception -is [OperationCanceledException]){return 'cancelled'}
        $tag=$Exception.Data['EccConfigFallback']
        if($tag -in 'mixed_xml','depth_limit','entry_limit'){return $tag}
        $Exception=$Exception.InnerException
    }
    return $Default
}
function _ConfigJsonCodec { $codec=[Web.Script.Serialization.JavaScriptSerializer]::new();$codec.MaxJsonLength=1048576;$codec.RecursionLimit=256;$codec }
function _ConfigJsonEntries($node,[object[]]$segments,[string]$section,$entries,$operation){
    [Ecc.ConfigFiles]::Check($operation)
    if($segments.Count -gt 128){$refusal=[Management.Automation.RuntimeException]::new('JSON nesting exceeds the generated editor limit.');$refusal.Data['EccConfigFallback']='depth_limit';throw $refusal}
    if($node -is [Collections.IDictionary]){
        foreach($key in $node.Keys){_ConfigJsonEntries $node[$key] (@($segments)+@([string]$key)) ($segments -join '.') $entries $operation};return
    }
    if($node -is [Collections.IList]){
        for($i=0;$i -lt $node.Count;$i++){_ConfigJsonEntries $node[$i] (@($segments)+@([int]$i)) ($segments -join '.') $entries $operation};return
    }
    if($entries.Count -gt 50000){$refusal=[Management.Automation.RuntimeException]::new('Too many settings for the generated editor.');$refusal.Data['EccConfigFallback']='entry_limit';throw $refusal}
    $type=if($null -eq $node){'null'}elseif($node -is [bool]){'bool'}elseif($node -is [int] -or $node -is [long]){'int'}elseif($node -is [ValueType]){'number'}else{'text'}
    $text=if($type -eq 'null'){''}elseif($type -eq 'bool'){([string]$node).ToLowerInvariant()}elseif($node -is [IFormattable]){$node.ToString($null,[Globalization.CultureInfo]::InvariantCulture)}else{[string]$node}
    $key=if($segments.Count){[string]$segments[-1]}else{'value'}
    $entries.Add([pscustomobject]@{Type='entry';EntryId="entry_$($entries.Count)";Key=$key;Section=$(if($section){$section}else{'General'});Kind=$type;Value=$text;OriginalValue=$text;Format='json';JsonValueType=$type;JsonSegments=$segments})|Out-Null
}
function ConvertTo-EccConfigModel {
    param([string]$Content,[string]$Extension,$Operation)
    [Ecc.ConfigFiles]::Decision($Operation,'config-parse-start',0)
    $format=if($Extension.ToLowerInvariant() -in '.json','.xml','.lua','.ini','.cfg','.conf','.properties','.txt'){$Extension.ToLowerInvariant().Substring(1)}else{'other'}
    $fallbackCategory='unknown';$observedEntries=0;$entries=$null
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt24342 = [Ecc.Diagnostics]::Begin('function:ConvertTo-EccConfigModel', 'ConfigDocuments.psm1:476', $null)
        try {
        [Ecc.ConfigFiles]::Report($Operation,'Parsing generated settings')
    if($Extension.ToLowerInvariant() -eq '.json'){
        try{
            if([string]::IsNullOrWhiteSpace($Content)){$fallbackCategory='empty';throw 'JSON file is empty.'}
            $node=(_ConfigJsonCodec).DeserializeObject($Content);$entries=[Collections.Generic.List[object]]::new()
            _ConfigJsonEntries $node @() 'General' $entries $Operation
            $model=@{Supported=($entries.Count -gt 0);Reason=$(if($entries.Count){''}else{'This JSON has no scalar settings; use Raw.'});Entries=$entries.ToArray();Lines=@();FallbackCategory=$(if($entries.Count){'none'}else{'no_editable'})}
        }catch [OperationCanceledException]{throw}catch{
            if($fallbackCategory -ne 'empty'){$fallbackCategory=if($Content.Length -gt 1048576){'size_limit'}else{_GetEccConfigFallbackTag $_.Exception 'parse_failed'}}
            if($entries){$observedEntries=$entries.Count}
            $model=@{Supported=$false;Reason="JSON generated editor unavailable: $($_.Exception.Message)";Entries=@();Lines=@();FallbackCategory=$fallbackCategory}
        }
    }else{$model=_ParseLegacyConfig -Content $Content -Extension $Extension -Operation $Operation}
    [Ecc.ConfigFiles]::Check($Operation);$model.Source=$Content;$model.Extension=$Extension
    $model.Editable=@($model.Entries|Where-Object Type -eq entry)
    if($model.Supported){$model.FallbackCategory='none'}
    elseif(-not $model.FallbackCategory){$model.FallbackCategory='unknown'}
    if($model.Editable.Count -gt $observedEntries){$observedEntries=$model.Editable.Count}
    try{[Ecc.Diagnostics]::ConfigModelOutcome($(if($model.Supported){'ready'}else{'raw'}),$format,$model.FallbackCategory,$observedEntries,$Content.Length)}catch{}
    if($model.Supported){[Ecc.ConfigFiles]::Decision($Operation,'config-model-ready',$model.Editable.Count)}else{[Ecc.ConfigFiles]::Decision($Operation,'config-raw-fallback',0)}
    $model

        } catch {
            if($entries -and $entries.Count -gt $observedEntries){$observedEntries=$entries.Count}
            try{[Ecc.Diagnostics]::ConfigModelOutcome($(if((_GetEccConfigFallbackTag $_.Exception) -eq 'cancelled'){'cancelled'}else{'failed'}),$format,'unknown',$observedEntries,$Content.Length)}catch{}
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt24342, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt24342) }
    }
function _ConfigTypedValue($entry,[string]$value){
    switch($entry.Kind){
        int {$number=0L;if(-not [long]::TryParse($value,[Globalization.NumberStyles]::Integer,[Globalization.CultureInfo]::InvariantCulture,[ref]$number)){throw "$($entry.Key): expected an integer."};if($entry.Format -eq 'json'){return $number}}
        number {$number=0.0;if(-not [double]::TryParse($value,[Globalization.NumberStyles]::Float,[Globalization.CultureInfo]::InvariantCulture,[ref]$number) -or [double]::IsNaN($number) -or [double]::IsInfinity($number)){throw "$($entry.Key): expected a finite number."};if($entry.Format -eq 'json'){return $number}}
        bool {if($value.Trim().ToLowerInvariant() -notin @('true','false','yes','no','on','off','1','0')){throw "$($entry.Key): expected true or false."};if($entry.Format -eq 'json'){return $value.Trim().ToLowerInvariant() -in @('true','yes','on','1')}}
        null {if($value){throw "$($entry.Key): use Raw to change a null value's type."};return $null}
    }
    if($entry.Format -ne 'json' -and $value -match '[\r\n]'){throw "$($entry.Key): newlines require the Raw editor."}
    $value
}
function ConvertFrom-EccConfigModel {
    param([hashtable]$Model,[hashtable]$Values=@{},[string]$NewLine="`r`n",$Operation)
    [Ecc.ConfigFiles]::Decision($Operation,'config-serialize-start',$Values.Count)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt26621 = [Ecc.Diagnostics]::Begin('function:ConvertFrom-EccConfigModel', 'ConfigDocuments.psm1:509', $null)
        try {
        if(-not $Model.Supported){throw $Model.Reason}
    if(-not $Values.Count){[Ecc.ConfigFiles]::Decision($Operation,'config-serialize-unchanged',0);return $( $__eccDiagResultAt26621 = [string]$Model.Source; [Ecc.Diagnostics]::ResultObject($__eccDiagSpanAt26621, $__eccDiagResultAt26621); $__eccDiagResultAt26621 )}
    [Ecc.ConfigFiles]::Report($Operation,'Validating and serializing generated edits')
    $format=$Model.Extension.ToLowerInvariant();$typed=@{}
    foreach($entry in $Model.Editable){[Ecc.ConfigFiles]::Check($Operation);if($Values.ContainsKey($entry.EntryId)){$typed[$entry.EntryId]=_ConfigTypedValue $entry ([string]$Values[$entry.EntryId])}}
    [Ecc.ConfigFiles]::Decision($Operation,'config-values-validated',$typed.Count)
    if($format -eq '.json'){
        $codec=_ConfigJsonCodec;$node=$codec.DeserializeObject($Model.Source)
        foreach($entry in $Model.Editable){if($typed.ContainsKey($entry.EntryId)){_SetGeneratedJsonPathValue -Root ([ref]$node) -Segments $entry.JsonSegments -Value $typed[$entry.EntryId]}}
        return $( $__eccDiagResultAt26621 = $codec.Serialize($node); [Ecc.Diagnostics]::ResultObject($__eccDiagSpanAt26621, $__eccDiagResultAt26621); $__eccDiagResultAt26621 )
    }
    if($format -eq '.xml'){
        $doc=[Xml.XmlDocument]::new();$doc.PreserveWhitespace=$true;$doc.XmlResolver=$null;$doc.LoadXml($Model.Source)
        foreach($entry in $Model.Editable){
            if(-not $typed.ContainsKey($entry.EntryId)){continue}
            $parts=@($entry.XmlPath -split '/'|Where-Object {$_});$current=$doc.DocumentElement
            for($i=1;$i -lt $parts.Count;$i++){
                $match=[regex]::Match($parts[$i],'^(.+)\[(\d+)\]$');$nodes=@($current.ChildNodes|Where-Object {$_.NodeType -eq 'Element' -and $_.Name -eq $match.Groups[1].Value});$current=$nodes[[int]$match.Groups[2].Value-1]
            }
            if($entry.XmlKind -in @('attribute','attribute_pair')){if($entry.XmlName -like 'xmlns*'){throw 'Namespace declarations require Raw.'};$current.Attributes[$entry.XmlName].Value=[string]$typed[$entry.EntryId]}
            else{
                $textNodes=@($current.ChildNodes|Where-Object {$_.NodeType -in @('Text','CDATA')})
                if($textNodes.Count){$textNodes[0].Value=[string]$typed[$entry.EntryId];foreach($extra in @($textNodes|Select-Object -Skip 1)){$null=$current.RemoveChild($extra)}}
                elseif([string]$typed[$entry.EntryId]){$null=$current.AppendChild($doc.CreateTextNode([string]$typed[$entry.EntryId]))}
            }
        };return $( $__eccDiagResultAt26621 = $doc.OuterXml; [Ecc.Diagnostics]::ResultObject($__eccDiagSpanAt26621, $__eccDiagResultAt26621); $__eccDiagResultAt26621 )
    }
    $lines=[Collections.Generic.List[string]]::new()
    foreach($entry in $Model.Entries){
        [Ecc.ConfigFiles]::Check($Operation)
        if($entry.Type -eq 'section' -and $entry.IsLuaSection){continue}
        if($entry.Type -ne 'entry' -or -not $typed.ContainsKey($entry.EntryId)){$lines.Add([string]$entry.Raw);continue}
        $value=[string]$typed[$entry.EntryId]
        if($entry.Format -eq 'lua'){
            if($value -notmatch '^(?:true|false|-?\d+(?:\.\d+)?|"(?:\\.|[^"\\])*"|''(?:\\.|[^''\\])*'')$'){throw "$($entry.Key): Lua value must be a literal. Use Raw for expressions."}
            $prefix=[regex]::Match($entry.Raw,'^\s*[A-Za-z0-9_]+\s*=\s*').Value
            $lines.Add($prefix+$value+$entry.LuaSuffix)
        }else{$lines.Add("$($entry.Leading)$($entry.Key)$($entry.SepLeft)$($entry.Separator)$($entry.SepRight)$value")}
    }
    # Preserve each original line ending, including mixed endings and final newline.
    $endings=[regex]::Matches($Model.Source,"\r\n|\n|\r");$text=[Text.StringBuilder]::new()
    for($i=0;$i -lt $lines.Count;$i++){$null=$text.Append($lines[$i]);if($i -lt $endings.Count){$null=$text.Append($endings[$i].Value)}}
    $text.ToString()

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt26621, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            [Ecc.ConfigFiles]::Decision($Operation,'config-serialize-failed',0)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt26621) }
    }
function Get-EccConfigRoots {
    param([hashtable]$Profile,$Operation)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpanAt30122 = [Ecc.Diagnostics]::Begin('function:Get-EccConfigRoots', 'ConfigDocuments.psm1:562', $null)
        try {
        [Ecc.ConfigFiles]::Report($Operation,'Finding config folders')
    $roots=[Collections.Generic.List[string]]::new()
    foreach($candidate in @($Profile.ConfigRoot)+@($Profile.ConfigRoots)){
        if(-not $candidate){continue};[Ecc.ConfigFiles]::Check($Operation)
        $full=[IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$candidate))
        if(-not $roots.Contains($full)){$roots.Add($full)}
    }
    if(-not $roots.Count -and ($Profile.KnownGame -match '^Project.?Zomboid$' -or $Profile.GameName -match 'Project.?Zomboid')){$roots.Add((Join-Path $env:USERPROFILE 'Zomboid/Server'))}
    if(-not $roots.Count){throw 'This profile has no configured config folder.'}
    [Ecc.ConfigFiles]::Decision($Operation,'config-roots-ready',$roots.Count)
    $roots.ToArray()

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpanAt30122, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpanAt30122) }
    }
function _SaveEccConfigDocument {
    param([hashtable]$Arguments,$Operation)
    # This worker owns preparation and model rebuilding; native Save owns file
    # commit/verification/temporary cleanup. A later model error cannot undo a
    # verified write. Keep the private receipt with the original error for the
    # caller, without replaying Save or retaining document text in diagnostics.
    $receipt=[Ecc.ConfigFiles]::NewSaveReceipt();$receipt.DocumentStarted=[datetime]::UtcNow;$receipt.DocumentPhase='preparation'
    $elapsed=[Diagnostics.Stopwatch]::StartNew();$phase=[Diagnostics.Stopwatch]::StartNew()
    try{
        try{[Ecc.Diagnostics]::ConfigSaveBoundary($receipt,$Operation,'document_started')}catch{}
        try{
            if($Arguments.Generated){[Ecc.ConfigFiles]::Decision($Operation,'config-save-generated',0)}else{[Ecc.ConfigFiles]::Decision($Operation,'config-save-raw',0)}
            $text=if($Arguments.Generated){ConvertFrom-EccConfigModel $Arguments.Model $Arguments.Values $Arguments.NewLine $Operation}else{[string]$Arguments.Text}
            if(-not $Arguments.Generated){
                switch([IO.Path]::GetExtension($Arguments.File).ToLowerInvariant()){
                    '.json' {$null=(_ConfigJsonCodec).DeserializeObject($text)}
                    '.xml' {$check=[Xml.XmlDocument]::new();$check.XmlResolver=$null;$check.LoadXml($text)}
                }
                [Ecc.ConfigFiles]::Decision($Operation,'config-raw-preparation-ready',0)
            }
        }finally{$receipt.Phases.preparation=$phase.Elapsed.TotalMilliseconds}
        $receipt.DocumentPhase='native'
        $saved=[Ecc.ConfigFiles]::Save($Arguments.Root,$Arguments.File,$text,$Arguments.Hash,$Arguments.CodePage,$Arguments.Bom,$Operation,$receipt)
        $receipt.DocumentPhase='model';$receipt.Model='started';$phase.Restart()
        try{$saved.Model=ConvertTo-EccConfigModel $text ([IO.Path]::GetExtension($Arguments.File)) $Operation;$receipt.Model='returned'}finally{$receipt.Phases.model=$phase.Elapsed.TotalMilliseconds}
        return $saved
    }catch{
        $receipt.DocumentFailure=$_.Exception
        # Preserve the ErrorRecord and original stack. The receipt contains
        # original/cleanup errors separately and never claims rollback/release.
        try{$_.Exception.Data['Ecc.ConfigSaveReceipt']=$receipt}catch{}
        throw
    }finally{
        $elapsed.Stop();$receipt.DocumentElapsedMs=$elapsed.Elapsed.TotalMilliseconds;$receipt.DocumentEnded=[datetime]::UtcNow
        try{[Ecc.Diagnostics]::ConfigSaveBoundary($receipt,$Operation,'document_finished')}catch{}
    }
}
function Invoke-EccConfigAction {
    param([string]$Action,[hashtable]$Arguments,$Operation)
    $ErrorActionPreference='Stop';$span=[Ecc.Diagnostics]::Begin("Config:$Action",'ConfigDocuments.psm1:583',$null)
    try{
        $data=switch($Action){
            Roots {@{Roots=@(Get-EccConfigRoots $Arguments.Profile $Operation)}}
            List {
                [Ecc.ConfigFiles]::Report($Operation,"Discovering files in $($Arguments.Root)")
                if(-not [IO.Directory]::Exists($Arguments.Root)){throw "Config folder is missing or inaccessible: $($Arguments.Root)"}
                $files=@(Get-ChildItem -LiteralPath $Arguments.Root -File -ErrorAction Stop|Where-Object {$_.Extension.ToLowerInvariant() -in @('.ini','.txt','.cfg','.json','.xml','.yml','.yaml','.properties','.conf','.lua')}|Sort-Object Name)
                [Ecc.ConfigFiles]::Decision($Operation,'config-files-ready',$files.Count)
                @{Files=@($files|ForEach-Object {$_.Name})}
            }
            Load {$path=[Ecc.ConfigFiles]::PathFor($Arguments.Root,$Arguments.File);$read=[Ecc.ConfigFiles]::Read($path,$Operation);$read.Model=ConvertTo-EccConfigModel $read.Text ([IO.Path]::GetExtension($path)) $Operation;$read.Path=$path;$read}
            Parse {@{Text=$Arguments.Text;Model=(ConvertTo-EccConfigModel $Arguments.Text $Arguments.Extension $Operation)}}
            Filter {
                [Ecc.ConfigFiles]::Decision($Operation,'config-filter-start',$Arguments.Model.Editable.Count)
                [Ecc.ConfigFiles]::Report($Operation,'Searching generated settings');$needle=([string]$Arguments.Filter).Trim();$entries=$Arguments.Model.Editable
                $matches=[Collections.Generic.List[object]]::new()
                for($i=0;$i -lt $entries.Count;$i++){[Ecc.ConfigFiles]::Check($Operation);if(-not $needle -or ("$($entries[$i].Key) $($entries[$i].Section)").IndexOf($needle,[StringComparison]::OrdinalIgnoreCase) -ge 0){$matches.Add($entries[$i])}}
                [Ecc.ConfigFiles]::Decision($Operation,'config-filter-ready',$matches.Count)
                @{Entries=$matches.ToArray()}
            }
            Serialize {@{Text=(ConvertFrom-EccConfigModel $Arguments.Model $Arguments.Values $Arguments.NewLine $Operation)}}
            Save {_SaveEccConfigDocument $Arguments $Operation}
            default {throw "Unknown config action: $Action"}
        }
        [Ecc.ConfigFiles]::Decision($Operation,'config-action-ready',0)
        $result=@{Success=$true;Message="Config $Action completed.";Data=$data};[Ecc.Diagnostics]::ResultObject($span,$result);$result
    }catch{[Ecc.ConfigFiles]::Decision($Operation,'config-action-failed',0);[Ecc.Diagnostics]::Error($span,$_.Exception.GetType().FullName,$_.FullyQualifiedErrorId);throw}finally{[Ecc.Diagnostics]::End($span)}
}
function Start-EccConfigWork {
    param([string]$Action,[hashtable]$Arguments,[string]$Prefix,[Windows.Forms.Form]$Owner,[scriptblock]$OnCompleted,[string]$ModulesDir=$PSScriptRoot,[hashtable]$AdmissionReceipt)
    # The caller can distinguish copy/key failures before the native manager call
    # from uncertain throws inside it. Never infer refusal from an exception alone.
    if($AdmissionReceipt){$AdmissionReceipt.WrapperEntered=$true}
    $worker={param($Operation,$Arguments)
        try{Import-Module (Join-Path $Arguments.ModulesDir 'ConfigDocuments.psm1');Invoke-EccConfigAction $Arguments.Action $Arguments.Payload $Operation}
        finally{$Arguments.Payload.Clear()}
    }
    $key=if($Action -eq 'Save'){'server:'+$Prefix.ToUpperInvariant()}else{"config:$($Owner.GetHashCode()):$Action`:$([guid]::NewGuid().ToString('N'))"}
    Start-EccOperation -Name "Config $Action - $Prefix" -ResourceKey $key -Worker $worker -Arguments @{Action=$Action;Payload=$Arguments.Clone();ModulesDir=$ModulesDir} -CanCancel:($Action -ne 'Save') -Owner $Owner -OnCompleted $OnCompleted -AdmissionReceipt $AdmissionReceipt
}
Export-ModuleMember -Function ConvertTo-EccConfigModel,ConvertFrom-EccConfigModel,Invoke-EccConfigAction,Start-EccConfigWork

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ConfigDocuments' $script:eccImportClock $false}
