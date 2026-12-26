function Invoke-GameFixtureWorker($packet,$fixture){
    # Mirror GameToolChannel's single UTF-8 request, explicit EOF and clean module path.
    $info=[Diagnostics.ProcessStartInfo]::new()
    $info.FileName=Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
    $info.Arguments='-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "'+$PSScriptRoot+'\GameToolsBridge.ps1" -Root "'+$fixture+'"'
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=[Text.Encoding]::UTF8
    $info.EnvironmentVariables.Remove('PSModulePath')
    $proc=[Diagnostics.Process]::Start($info)
    try{
        $text=ConvertTo-Json -InputObject $packet -Compress -Depth 12
        $bytes=[Text.Encoding]::UTF8.GetBytes($text)
        $proc.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $proc.StandardInput.BaseStream.Close()
        $lines=$proc.StandardOutput.ReadToEnd().TrimEnd()
        $proc.WaitForExit()
        if($proc.ExitCode -or !$lines){throw 'Game fixture worker exited without a usable reply.'}
        $lines -split '\r?\n'
    }finally{$proc.Dispose()}
}
