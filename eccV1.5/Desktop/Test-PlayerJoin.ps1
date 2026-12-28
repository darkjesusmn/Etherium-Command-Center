$ErrorActionPreference='Stop'
$OutputEncoding=[Text.UTF8Encoding]::new($false)
$root=Join-Path "$PSScriptRoot\Host\obj" ('ecc-join-'+[guid]::NewGuid().ToString('N'))
$folder=New-Item -ItemType Directory -Path "$root\Profiles"
try{
    foreach($game in 'Minecraft','ProjectZomboid','Palworld','7DaysToDie','Hytale','Valheim','SPT','Satisfactory'){
        $fixture=@{GameName=$game;KnownGame=$game;Prefix='TEST';FolderPath=$root;ConfigRoot=$root;RconPassword='private-admin';AdminPassword='private-admin';RconPort=40000;LaunchArgs=''}
        $expected='friends'
        $port=12345
        switch($game){
            Minecraft { $expected='No native password';'server-port=12345','rcon.password=private-admin'|Set-Content "$root\server.properties" }
            ProjectZomboid { 'DefaultPort=12345','Password=friends','RCONPassword=private-admin'|Set-Content "$root\servertest.ini" }
            Palworld { $null=New-Item -ItemType Directory "$root\Pal\Saved\Config\WindowsServer" -Force;'OptionSettings=(ServerPassword="friends",AdminPassword="private-admin",PublicPort=23456)'|Set-Content "$root\Pal\Saved\Config\WindowsServer\PalWorldSettings.ini";$fixture.LaunchArgs='-port=12345' }
            '7DaysToDie' { '<ServerSettings><property name="ServerPassword" value="friends"/><property name="ServerPort" value="12345"/></ServerSettings>'|Set-Content "$root\serverconfig.xml" }
            Hytale { '{"Password":"friends"}'|Set-Content "$root\config.json";$fixture.LaunchArgs='--bind 0.0.0.0:12345' }
            Valheim { $fixture.LaunchArgs='-password "friends" -port 12345' }
            SPT { $expected='Unknown';'{"port":12345}'|Set-Content "$root\http.json" }
            Satisfactory { $expected='Unknown';$fixture.LaunchArgs='-Port=12345' }
        }
        $fixture|ConvertTo-Json|Set-Content "$($folder.FullName)\test.json"
        $worker="$PSScriptRoot\ProfileBridge.ps1"
        $list=(& powershell.exe -NoProfile -File $worker -Action List -Root $root)|ConvertFrom-Json
        if(!$list.profiles){throw "Fixture unavailable $($list.error) $($list.issues)"}
        $row=@($list.profiles)[0]
        $req=@{id=[string]$row.id;prefix=[string]$row.prefix;revision=[string]$row.revision}|ConvertTo-Json -Compress
        function Invoke-JoinFixture {
        $proc=[Diagnostics.Process]::new()
        $proc.StartInfo.FileName='powershell.exe'
        $proc.StartInfo.Arguments='-NoProfile -ExecutionPolicy Bypass -File "'+$worker+'" -Action Join -Root "'+$root+'"'
        $proc.StartInfo.UseShellExecute=$false
        $proc.StartInfo.CreateNoWindow=$true
        $proc.StartInfo.RedirectStandardInput=$true
        $proc.StartInfo.RedirectStandardOutput=$true
        [void]$proc.Start()
        $bytes=[Text.Encoding]::UTF8.GetBytes($req)
        $proc.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $proc.StandardInput.BaseStream.Close()
        $reply=$proc.StandardOutput.ReadToEnd()|ConvertFrom-Json
        $proc.WaitForExit()
        $proc.Dispose()
        if(($reply|ConvertTo-Json -Depth 8) -match 'private-admin'){throw 'Admin value leaked'}
        return $reply
        }
        $reply=Invoke-JoinFixture
        if(!$reply.ok -or $reply.detail.port -ne $port -or $reply.detail.joinPassword -cne $expected -or ($reply|ConvertTo-Json -Depth 8) -match 'private-admin'){throw "$game failed $($reply.error) $($reply.detail.source) $($reply.detail.port)"}
        if($game -eq 'SPT'){
            $runtime=New-Item -ItemType Directory "$root\SPT_Runtime\SPT_Data\configs"
            $http="$($runtime.FullName)\http.json"
            Move-Item -LiteralPath "$root\http.json" -Destination $http
            if((Invoke-JoinFixture).detail.port -ne 12345){throw 'Runtime layout'}
            $lock=[IO.File]::Open($http,'Open','ReadWrite','None')
            try{if((Invoke-JoinFixture).error -notmatch 'Cannot read'){throw 'Locked config'}}finally{$lock.Dispose()}
            foreach($bind in '127.0.0.1','[::1]','localhost'){
                @{port=12345;ip=$bind}|ConvertTo-Json|Set-Content $http
                $local=Invoke-JoinFixture
                if(!$local.ok -or !$local.detail.localOnly -or $local.detail.status -notmatch 'Local connections only' -or
                    $local.detail.addresses.Count -or $local.detail.publicHost -or $local.detail.port -ne 12345){throw 'Loopback'}
            }
            '{"adminPort":40000,"password":"private-admin"}'|Set-Content $http
            if((Invoke-JoinFixture).error -notmatch 'Invalid http'){throw 'Missing port'}
            Move-Item -LiteralPath $http -Destination "$root\backup.json"
            if((Invoke-JoinFixture).error -notmatch 'Missing http'){throw 'Missing config'}
            '{"port":22222}'|Set-Content $http
            if((Invoke-JoinFixture).detail.port -ne 22222){throw 'Retry'}
            $fixture.GameName='Changed'
            $fixture|ConvertTo-Json|Set-Content "$($folder.FullName)\test.json"
            if((Invoke-JoinFixture).error -notmatch 'Profile changed'){throw 'Stale profile'}
            'PASS runtime, locked, loopback, missing port, missing config, retry, stale profile'
        }
        "PASS $game"
    }
}finally{
    if((Resolve-Path $root).Path -eq $root -and (Split-Path $root -Leaf) -match '^ecc-join-[a-f0-9]{32}$'){Remove-Item -LiteralPath $root -Recurse -Force}
}
