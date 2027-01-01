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
            if ($sibling.PSBase.Name -cne $Node.PSBase.Name) { continue }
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
            $parts.Insert(0, "/$($current.PSBase.Name)[$(_GetGeneratedXmlSiblingIndex -Node $current)]")
            $current = $current.ParentNode
            if ($current -and $current.NodeType -eq [System.Xml.XmlNodeType]::Document) { break }
        }
        return ($parts -join '')
    }
function _AddGeneratedXmlEntries {
        param(
            [System.Xml.XmlNode]$Node,
            [System.Collections.ArrayList]$Entries,
            [ref]$EntryIndex,
            [ref]$ElementIndex
        )

        if ($null -eq $Node -or $Node.NodeType -ne [System.Xml.XmlNodeType]::Element) { return }

        # Match XmlReader's element order, including containers without fields.
        # PowerShell can hide XmlNode.Name behind an attribute named "name".
        $ordinal = $ElementIndex.Value++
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
                    XmlIndex=$ordinal; XmlPath=$nodePath; XmlKind='attribute_pair'; XmlName='value'; XmlKeyName='name'; XmlKeyValue=$displayKey
                })
                $EntryIndex.Value++

                foreach ($attr in @($Node.Attributes)) {
                    if ($attr.Name -in @('name','value')) { continue }
                    $value = [string]$attr.Value
                    [void]$Entries.Add([pscustomobject][ordered]@{
                        Type='entry'; Raw=''; Section=$section; Key=("{0}.{1}" -f $displayKey, $attr.Name); Value=$value; OriginalValue=$value;
                        Kind=(_GetConfigValueKind -Value $value); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                        XmlIndex=$ordinal; XmlPath=$nodePath; XmlKind='attribute'; XmlName=$attr.Name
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
                XmlIndex=$ordinal; XmlPath=$nodePath; XmlKind='attribute'; XmlName=$attr.Name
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
                Type='entry'; Raw=''; Section=$section; Key=$Node.PSBase.Name; Value=$textValue; OriginalValue=$textValue;
                Kind=(_GetConfigValueKind -Value $textValue); EntryId="entry_$($EntryIndex.Value)"; Format='xml';
                XmlIndex=$ordinal; XmlPath=$nodePath; XmlKind='text'; XmlName=$Node.PSBase.Name
            })
            $EntryIndex.Value++
        } else {
            foreach ($child in $elementChildren) {
                _AddGeneratedXmlEntries -Node $child -Entries $Entries -EntryIndex $EntryIndex -ElementIndex $ElementIndex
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
                if($xmlDoc.DocumentType){throw 'Use an external editor for XML with a DTD.'}
                $entries = New-Object System.Collections.ArrayList
                $entryIndex = 0; $elementIndex = 0
                if ($xmlDoc.DocumentElement) {
                    _AddGeneratedXmlEntries -Node $xmlDoc.DocumentElement -Entries $entries -EntryIndex ([ref]$entryIndex) -ElementIndex ([ref]$elementIndex)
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
                $parts=$Matches
                $suffix=''
                if($extLower -in '.ini','.cfg','.conf'){
                    if($parts[5] -and $value -match '^[;#]\s'){
                        $suffix=$parts[5]+$value;$parts[5]='';$value=''
                    }elseif($value -match '^("(?:\\.|[^"\\])*"|''(?:\\.|[^''\\])*''|[^"'';#]*?)([ \t]+(?:[;#].*)?)$'){
                        $value=$Matches[1];$suffix=$Matches[2]
                    }
                }
                $kind = _GetConfigValueKind -Value $value
                [void]$entries.Add([pscustomobject][ordered]@{
                    Type='entry'; Raw=$line; Section=$currentSection; Key=$key; Value=$value; OriginalValue=$value; Kind=$kind;
                    Leading=$parts[1]; SepLeft=$parts[3]; Separator=$parts[4]; SepRight=$parts[5]; Suffix=$suffix;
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
function _EditConfigJson($model,$typed,$operation){
    # Walk scalar values in source order. Independently apply the typed edits
    # by key/index to check the result before any file can be opened for write.
    $codec=_ConfigJsonCodec
    $expected=$codec.DeserializeObject($model.Source)
    $token=[regex]'\G\s*(?:[{}\[\],]|"(?:\\.|[^"\\])*"\s*:|(?<scalar>"(?:\\.|[^"\\])*"|true|false|null|-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[Ee][+-]?\d+)?))\s*'
    $output=[Text.StringBuilder]::new()
    $end=$cursor=$index=0
    for($match=$token.Match($model.Source);$match.Success;$match=$match.NextMatch()){
        $end=$match.Index+$match.Length
        $span=$match.Groups['scalar']
        if(!$span.Success){continue}
        [Ecc.ConfigFiles]::Check($operation)
        $entry=$model.Editable[$index++]
        if(!$entry){throw 'Ambiguous JSON keys. Use Raw.'}
        if(!$typed.ContainsKey($entry.EntryId)){continue}
        $value=$typed[$entry.EntryId]
        _SetGeneratedJsonPathValue -Root ([ref]$expected) -Segments $entry.JsonSegments -Value $value
        $null=$output.Append($model.Source,$cursor,$span.Index-$cursor).Append($codec.Serialize($value))
        $cursor=$span.Index+$span.Length
    }
    if($end -ne $model.Source.Length -or $index -ne $model.Editable.Count){throw 'Ambiguous JSON structure. Use Raw.'}
    $result=$output.Append($model.Source.Substring($cursor)).ToString()
    if(!$codec.Serialize($expected).Equals($codec.Serialize($codec.DeserializeObject($result)))){throw 'JSON edit could not be verified. Use Raw.'}
    return $result
}
function _EditConfigXml($model,$typed,$operation){
    $changes=@{}
    foreach($entry in $model.Editable){
        if(!$typed.ContainsKey($entry.EntryId)){continue}
        if(!$changes.ContainsKey($entry.XmlIndex)){$changes[$entry.XmlIndex]=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)}
        $name=if($entry.XmlKind -eq 'text'){''}else{$entry.XmlName}
        if($name -cmatch '^xmlns(:|$)'){throw 'Namespace declarations require Raw.'}
        $changes[$entry.XmlIndex].Add($name,[string]$typed[$entry.EntryId])
    }
    # XmlReader reports UTF-16 positions in the original source. Work in its
    # document order so repeated siblings, comments and attribute quotes survive.
    $source=$model.Source
    $starts=[Collections.Generic.List[int]]::new()
    $starts.Add(0)
    foreach($line in [regex]::Matches($source,'\r\n|\r|\n')){$starts.Add($line.Index+$line.Length)}
    $output=[Text.StringBuilder]::new()
    $cursor=$count=0;$index=-1;$fields=$null
    $reader=[Xml.XmlReader]::Create([IO.StringReader]::new($source))
    try{
        while($reader.Read()){
            [Ecc.ConfigFiles]::Check($operation)
            if($reader.NodeType -eq 'Element'){
                $fields=$changes[(++$index)]
                if(!$fields){continue}
                $hasText=$false
                $tagOffset=$starts[$reader.LineNumber-1]+$reader.LinePosition-1
                for($i=0;$i -lt $reader.AttributeCount;$i++){
                    $reader.MoveToAttribute($i)
                    if(!$fields.ContainsKey($reader.Name) -and $i -lt $reader.AttributeCount-1){continue}
                    $offset=$starts[$reader.LineNumber-1]+$reader.LinePosition-1
                    $attr=([regex]'\G[^\s=]+\s*=\s*(["''])').Match($source,$offset)
                    if(!$attr.Success){throw 'Cannot locate XML attribute. Use Raw.'}
                    $begin=$offset+$attr.Length
                    # Literal /> inside an attribute is not an element terminator.
                    $tagOffset=$source.IndexOf($reader.QuoteChar,$begin)
                    if(!$fields.ContainsKey($reader.Name)){continue}
                    $value=[Security.SecurityElement]::Escape($fields[$reader.Name]).Replace("`t",'&#x9;')
                    $null=$output.Append($source,$cursor,$begin-$cursor).Append($value)
                    $cursor=$tagOffset
                    $count++
                }
                $null=$reader.MoveToElement()
                if($reader.IsEmptyElement -and $fields.ContainsKey('')){
                    $begin=$source.IndexOf('/>',$tagOffset,[StringComparison]::Ordinal)
                    $null=$output.Append($source,$cursor,$begin-$cursor).Append('>').Append([Security.SecurityElement]::Escape($fields[''])).Append('</').Append($reader.Name)
                    $cursor=$begin+1;$count++
                }
                if($reader.IsEmptyElement){$fields=$null}
            }elseif($fields -and $fields.ContainsKey('') -and $reader.NodeType -in 'Text','CDATA','EndElement'){
                if($hasText -and $reader.NodeType -eq 'EndElement'){$fields=$null;continue}
                if($hasText){throw 'Split XML text requires Raw.'}
                $begin=$starts[$reader.LineNumber-1]+$reader.LinePosition-1
                $value=$fields['']
                if($reader.NodeType -eq 'CDATA'){
                    if($value.Contains(']]>')){throw 'Invalid XML CDATA value.'}
                    $end=$source.IndexOf(']]>',$begin,[StringComparison]::Ordinal)
                }else{
                    $value=[Security.SecurityElement]::Escape($value)
                    if($reader.NodeType -eq 'EndElement'){$begin-=2;$end=$begin;$fields=$null}
                    else{$end=$source.IndexOf('<',$begin)}
                }
                $null=$output.Append($source,$cursor,$begin-$cursor).Append($value)
                $cursor=$end;$count++;$hasText=$true
            }
        }
    }finally{$reader.Dispose()}
    if($count -ne $typed.Count){throw 'Could not locate all XML fields. Use Raw.'}
    $result=$output.Append($source.Substring($cursor)).ToString()
    $check=[Xml.XmlDocument]::new();$check.XmlResolver=$null;$check.LoadXml($result)
    return $result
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
    if($typed.Count -ne $Values.Count){throw 'Unknown setting. Reload the document.'}
    if($format -in '.json','.xml'){
        $result=if($format -eq '.json'){_EditConfigJson $Model $typed $Operation}else{_EditConfigXml $Model $typed $Operation}
        [Ecc.Diagnostics]::ResultObject($__eccDiagSpanAt26621,$result)
        return $result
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
        }else{$lines.Add("$($entry.Leading)$($entry.Key)$($entry.SepLeft)$($entry.Separator)$($entry.SepRight)$value$($entry.Suffix)")}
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
function _LocalEditorFolder([string]$candidate){
    if($candidate -notmatch '^[a-z]:[\\/]' -or $candidate.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($candidate.Substring(0,1)).DriveType -ne 'Fixed'){return}
    $folder=[IO.DirectoryInfo]::new([IO.Path]::GetFullPath($candidate))
    if(!$folder.Parent){return}
    # Walk from the drive down so even checking a child does not traverse a linked parent.
    $parents=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    for($item=$folder;$item;$item=$item.Parent){
        $parents.Push($item)
    }
    while($parents.Count){
        $item=$parents.Pop()
        if(!$item.Exists -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){return}
    }
    $folder.FullName.TrimEnd('\','/')
}
$script:inactiveEditorFolder='(?:^|[\\/])(?:old(?:[ _.-][^\\/]*)?|\.ecc-(?:server-update-|[^\\/]*staging)[^\\/]*|(?:[^\\/]*[ _.-])?(?:backups?|archives?|archived|bak|rollback)(?:[ _.-][^\\/]*)?)(?:[\\/]|$)'
function _GetActiveEditorConfig($profile){
    # Recheck on List, Read and Save. Cached folder choices cannot identify
    # an edition or distinguish Java from Bedrock or the two ARK servers.
    if($profile.Contains('EditionId') -or $profile.KnownGame -in 'Minecraft','Terraria','Rust','Ark' -or
       ($profile.KnownGame -and [IO.Path]::GetFileName([string]$profile.Executable) -in 'bedrock_server.exe','TerrariaServer.exe','RustDedicated.exe','ShooterGameServer.exe','ArkAscendedServer.exe')){
        Import-Module (Join-Path $PSScriptRoot 'ProfileManager.psm1') -Scope Local -DisableNameChecking -ErrorAction Stop
        $plan=Assert-EccEditionIdentity $profile -EditorTarget
        if($plan){
            if($profile.ConfigRoot -and [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($profile.ConfigRoot)).TrimEnd('\') -ne [IO.Path]::GetDirectoryName($plan.configPath)){
                throw [IO.InvalidDataException]::new('The config folder differs from this edition''s active settings. Check the saved profile before editing.')
            }
            return $plan.configPath
        }
    }
    if($profile.KnownGame -notin 'ProjectZomboid','7DaysToDie'){return}
    $portableRoot=Split-Path -Parent $PSScriptRoot
    # Use the same command and selector checks as Verify and credential sync.
    function Fail([string]$message){throw [IO.InvalidDataException]::new($message)}
    . "$portableRoot\Desktop\LocalGuards.ps1"
    . "$portableRoot\Desktop\Credentials.ps1"
    if($profile.EccDesktop.launch -eq 'Managed copy'){
        Import-Module (Join-Path (Split-Path $PSScriptRoot) 'Modules\ProfileManager.psm1') -DisableNameChecking
    }
    Resolve-CredentialConfig $profile $profile.KnownGame -PortableRoot $portableRoot
}
function Test-EccActiveConfigFile($profile,[string]$name){
    if([IO.Path]::GetExtension($name) -notin '.ini','.txt','.cfg','.json','.xml','.yml','.yaml','.properties','.conf','.lua' -or
        $name -match '(?:^|[. _-])(?:bak|backups?|old|archives?|archived)(?:[ ._-]\d+)*\.[^.]+$'){return $false}
    if(!$profile.ActiveConfig){return $true}
    $leaf=[IO.Path]::GetFileName($profile.ActiveConfig)
    if($name -eq $leaf){return $true}
    if($profile.KnownGame -eq 'Ark' -and $leaf -eq 'GameUserSettings.ini'){return $name -eq 'Game.ini'}
    if($profile.KnownGame -ne 'ProjectZomboid'){return $false}
    $stem=[IO.Path]::GetFileNameWithoutExtension($leaf)
    return $name -in ($stem+'_SandboxVars.lua'),($stem+'_spawnregions.lua'),($stem+'_spawnpoints.lua')
}
function Resolve-EccEditorProfile {
    param([string]$Root,[string]$Prefix,[string]$ProfileRevision,[string]$WritingFolder,[string]$WritingFile,[switch]$BeginClassic)
    $ErrorActionPreference='Stop'
    if(!$Prefix -or (!$BeginClassic -and !$ProfileRevision) -or ($BeginClassic -and $WritingFolder)){throw [IO.InvalidDataException]::new('Select a saved profile and reopen the config editor.')}
    $profileDir=_LocalEditorFolder ([IO.Path]::Combine($Root,'Profiles'))
    if(!$profileDir){throw [IO.InvalidDataException]::new('Open a saved local profile first.')}
    $found=$null
    $others=[Collections.Generic.List[object]]::new()
    foreach($file in [IO.DirectoryInfo]::new($profileDir).EnumerateFiles('*.json')){
        # Match ProfileBridge eligibility. Keep identity and revision failures outside this catch.
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){throw 'Unreadable profile'}
            $source=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$source.Text.TrimStart().StartsWith('{')){throw 'Invalid profile'}
            $p=ConvertFrom-Json -InputObject $source.Text
            if($p.Prefix -isnot [string] -or !$p.Prefix.Trim()){throw 'Missing prefix'}
        }catch{
            if($WritingFolder){throw [IO.InvalidDataException]::new('Cannot verify all profile owners. Check the saved profiles before saving.')}
            continue
        }
        if(!$WritingFolder -and $p.Prefix -ne $Prefix){continue}
        $profile=@{}
        foreach($property in $p.PSObject.Properties){$profile[$property.Name]=$property.Value}
        if($p.Prefix -ne $Prefix){$others.Add($profile);continue}
        if($found -or (!$BeginClassic -and $source.Hash -cne $ProfileRevision)){throw [IO.InvalidDataException]::new('The profile changed. Reload ECC before editing its files.')}
        $found=$profile
        $found.EditorRevision=$source.Hash
    }
    if(!$found){throw [IO.InvalidDataException]::new('The selected profile no longer exists. Reload ECC.')}
    $found.ActiveConfig=_GetActiveEditorConfig $found
    if($WritingFolder){
        if($WritingFolder -notin @(Get-EccEditorRoots $found) -or
            !(Test-EccActiveConfigFile $found $WritingFile)){throw [IO.InvalidDataException]::new('The active config changed. Refresh the file list before saving.')}
        foreach($other in $others){
            $claims=@($other.FolderPath)+@($other.ConfigRoot)+@($other.ConfigRoots)
            # Absolute -configfile and -cachedir options (including BATs) can
            # select a different profile's config outside either install tree.
            $target=$null
            if(!$other.ConfigRoot -and $other.KnownGame -in 'ProjectZomboid','7DaysToDie' -and
               ($other.LaunchArgs -match '[-/](?:configfile|cachedir)\b' -or $other.Executable -match '\.(bat|cmd)$' -or $other.EccDesktop.config -or $other.WorkingDirectory)){
                $target=_GetActiveEditorConfig $other
                if($target){$claims+=[IO.Path]::GetDirectoryName($target)}
            }elseif(!$other.ConfigRoot -and $other.EccDesktop.config){
                $claims+=[IO.Path]::GetDirectoryName([IO.Path]::Combine([string]$other.FolderPath,[string]$other.EccDesktop.config))
            }
            if($other.KnownGame -match '^Project.?Zomboid$' -and !$other.ConfigRoot -and !$other.ConfigRoots){
                $claims+=Join-Path $env:USERPROFILE 'Zomboid\Server'
            }
            foreach($claim in $claims){
                if(!$claim){continue}
                $path=[Environment]::ExpandEnvironmentVariables([string]$claim)
                if($path -notmatch '^[a-z]:[\\/]'){throw [IO.InvalidDataException]::new('Check the config paths in other saved profiles.')}
                $path=[IO.Path]::GetFullPath($path).TrimEnd('\')
                if($path -ne $WritingFolder -and !$WritingFolder.StartsWith($path+'\',[StringComparison]::OrdinalIgnoreCase)){continue}
                # Two instances may share Steam files but select distinct configs.
                if($found.ActiveConfig -and $found.KnownGame -eq $other.KnownGame){
                    if(!$target){$target=_GetActiveEditorConfig $other}
                    if($target -and $target -ne $found.ActiveConfig){break}
                }
                throw [IO.InvalidDataException]::new('Another saved profile shares this configuration folder. Separate the profiles before editing.')
            }
        }
    }
    $found
}
function Get-EccEditorRoots([hashtable]$profile){
    $Root=Split-Path -Parent $PSScriptRoot
    foreach($path in @($profile.ConfigRoot)+@($profile.ConfigRoots)){
        if($path -and [Environment]::ExpandEnvironmentVariables([string]$path) -notmatch '^[a-z]:[\\/]'){
            throw [IO.InvalidDataException]::new('Use full local paths for profile config folders.')
        }
    }
    if($profile.ActiveConfig){
        $roots=[IO.Path]::GetDirectoryName($profile.ActiveConfig)
    }elseif($profile.EccDesktop.config){
        # ConfigRoots can retain previous choices. Never substitute their
        # files for an explicitly selected folder, even after removal.
        $selection=[Environment]::ExpandEnvironmentVariables([string]$profile.EccDesktop.config)
        $base=if($profile.ConfigRoot -and $selection -notmatch '[\\/]'){$profile.ConfigRoot}else{$profile.FolderPath}
        $selected=[IO.Path]::Combine([Environment]::ExpandEnvironmentVariables([string]$base),$selection)
        if($selected -notmatch '^[a-z]:[\\/]'){throw [IO.InvalidDataException]::new('Select an existing config in a local folder.')}
        $roots=[IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($selected))
        if($profile.ConfigRoot -and [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($profile.ConfigRoot)).TrimEnd('\') -ne $roots){
            throw [IO.InvalidDataException]::new('The selected config and config folder differ. Review the profile before editing.')
        }
    }else{
        if(!$profile.ConfigRoot -and !$profile.ConfigRoots -and $profile.KnownGame -notmatch '^Project.?Zomboid$'){
            $profile.ConfigRoot=$profile.FolderPath
        }
        $roots=@(Get-EccConfigRoots $profile)
        if($profile.KnownGame -eq 'Minecraft' -and $profile.FolderPath){
            $roots=@($roots)+[Environment]::ExpandEnvironmentVariables($profile.FolderPath)
        }
    }
    $seen=@{}
    foreach($candidate in $roots){
        $folder=_LocalEditorFolder $candidate
        if(!$folder -or $seen[$folder] -or $folder -eq $Root -or $folder -match $script:inactiveEditorFolder){continue}
        if($profile.KnownGame -eq 'Minecraft' -and !$profile.ActiveConfig -and [IO.File]::Exists("$folder\bedrock_server.exe")){
            throw [IO.InvalidDataException]::new('The selected folder contains Bedrock. Choose a separate Java configuration folder.')
        }
        if($folder.StartsWith($Root+'\',[StringComparison]::OrdinalIgnoreCase) -and
           $folder.Substring($Root.Length+1) -match '^(Config|Desktop|Modules|Profiles|Requirements|Tools|Logs|Packaging|Docs)(\\|$)'){continue}
        $seen[$folder]=$true
        $folder
    }
    if(!$seen.Count){throw [IO.InvalidDataException]::new('No active config folder. Check the saved profile and reopen the editor.')}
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
        if($Arguments.ContainsKey('EditorPrefix')){
            # Re-read the selected profile and all competing claims after draft
            # preparation, immediately before the exclusive native revision check.
            $null=Resolve-EccEditorProfile -Root (Split-Path $PSScriptRoot) -Prefix $Arguments.EditorPrefix -ProfileRevision $Arguments.EditorRevision -WritingFolder $Arguments.Root -WritingFile $Arguments.File
        }
        $saved=[Ecc.ConfigFiles]::SaveExistingConfig((Split-Path -Parent $PSScriptRoot),$Arguments.Root,$Arguments.File,$text,$Arguments.Hash,$Arguments.CodePage,$Arguments.Bom,$Operation,$receipt)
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
        $editorProfile=$null
        if($Arguments.ContainsKey('EditorPrefix') -and $Action -in 'Roots','List','Load'){
            $editorProfile=Resolve-EccEditorProfile -Root (Split-Path $PSScriptRoot) -Prefix $Arguments.EditorPrefix -ProfileRevision $Arguments.EditorRevision -BeginClassic:($Action -eq 'Roots')
            $folders=@(Get-EccEditorRoots $editorProfile)
            if($Action -ne 'Roots' -and $Arguments.Root -notin $folders){throw 'The config folder changed. Reopen the editor.'}
            if($Action -eq 'Load' -and !(Test-EccActiveConfigFile $editorProfile $Arguments.File)){throw 'Select an active config from the file list.'}
        }
        $data=switch($Action){
            Roots {
                if($editorProfile){@{Roots=$folders;EditorRevision=$editorProfile.EditorRevision}}
                else{@{Roots=@(Get-EccConfigRoots $Arguments.Profile $Operation)}}
            }
            List {
                [Ecc.ConfigFiles]::Report($Operation,"Discovering files in $($Arguments.Root)")
                if(-not [IO.Directory]::Exists($Arguments.Root)){throw "Config folder is missing or inaccessible: $($Arguments.Root)"}
                $files=@(Get-ChildItem -LiteralPath $Arguments.Root -File -ErrorAction Stop|Where-Object {
                    !($_.Attributes -band [IO.FileAttributes]::ReparsePoint) -and (Test-EccActiveConfigFile $editorProfile $_.Name)
                }|Sort-Object Name)
                [Ecc.ConfigFiles]::Decision($Operation,'config-files-ready',$files.Count)
                @{Files=@($files|ForEach-Object {$_.Name})}
            }
            Load {$path=[Ecc.ConfigFiles]::PathFor($Arguments.Root,$Arguments.File);$read=[Ecc.ConfigFiles]::ReadExistingConfig($path,$Operation);$read.Model=ConvertTo-EccConfigModel $read.Text ([IO.Path]::GetExtension($path)) $Operation;$read.Path=$path;$read}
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
    $payload=$Arguments.Clone()
    if($Action -in 'Roots','List','Load','Save'){$payload.EditorPrefix=$Prefix}
    Start-EccOperation -Name "Config $Action - $Prefix" -ResourceKey $key -Worker $worker -Arguments @{Action=$Action;Payload=$payload;ModulesDir=$ModulesDir} -CanCancel:($Action -ne 'Save') -Owner $Owner -OnCompleted $OnCompleted -AdmissionReceipt $AdmissionReceipt
}
Export-ModuleMember -Function ConvertTo-EccConfigModel,ConvertFrom-EccConfigModel,Invoke-EccConfigAction,Start-EccConfigWork,Resolve-EccEditorProfile,Get-EccEditorRoots,Test-EccActiveConfigFile

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.ConfigDocuments' $script:eccImportClock $false}
