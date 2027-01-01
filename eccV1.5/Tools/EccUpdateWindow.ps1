#requires -Version 5.1
# Run in a separate STA process. Closing this observer never cancels an update.
param(
    [Parameter(Mandatory)][string]$Root,
    [Parameter(Mandatory)][ValidatePattern('\A[a-f0-9]{32}\z')][string]$Token
)
$ErrorActionPreference='Stop'
$viewerClock=[Diagnostics.Stopwatch]::StartNew()
$viewerId=[guid]::NewGuid().ToString('N')
$viewerParent=if($env:ECC_UPDATE_REQUEST -cmatch '\A[a-f0-9]{32}\z' -and $env:ECC_UPDATE_REQUEST -ne $Token){$env:ECC_UPDATE_REQUEST}else{'none'}
$viewer=@{skipped=0;result='closed';warned=$false}
function Write-ViewerEvent($level,$message){
    # The observer never opens the worker's ledger for writing.
    if(!$viewer.allowed){return}
    try{
        $journal="$Root\Requirements\Updates\$Token\Viewer.log"
        Assert-EccBackupPath $journal
        [IO.File]::AppendAllText($journal,([datetime]::UtcNow.ToString('o')+" [$level] EccUpdateWindow.ps1 request=$viewerId parent=$viewerParent $message"+[Environment]::NewLine))
    }catch{Write-Verbose 'Update viewer diagnostics unavailable.'}
}
try{
. "$PSScriptRoot\EccUpdateBackup.ps1"
if($Root -notmatch '^[a-z]:\\.' -or ![string]::Equals([IO.Path]::GetFullPath($Root),$Root,[StringComparison]::OrdinalIgnoreCase) -or
   [IO.DriveInfo]::new($Root.Substring(0,3)).DriveType -ne 'Fixed'){throw 'Expected a local installation.'}
if(![string]::Equals($PSScriptRoot,"$Root\Tools",[StringComparison]::OrdinalIgnoreCase) -and
   ![string]::Equals($PSScriptRoot,"$Root\Requirements\Updates\worker-$Token",[StringComparison]::OrdinalIgnoreCase)){throw 'Expected the packaged progress viewer.'}
Initialize-EccUpdateTemp $Root
$viewer.allowed=$true
Write-ViewerEvent DEBUG 'stage=observer attempt=1 target=Progress.json intervalMs=300'
Write-ViewerEvent CONTEXT 'Opening update progress. Closing the window leaves the worker running independently.'
Add-Type -AssemblyName PresentationFramework
$path="$Root\Requirements\Updates\$Token\Progress.json"
$window=[Windows.Markup.XamlReader]::Parse(@'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
 Title="Etherium Command Center Update" WindowStartupLocation="CenterScreen"
 SizeToContent="WidthAndHeight" ResizeMode="CanMinimize" Background="#060D23"
 Foreground="White" FontFamily="Segoe UI" FontSize="16">
 <Viewbox StretchDirection="DownOnly">
  <Grid Width="794" Height="426" Margin="0">
   <Grid.ColumnDefinitions><ColumnDefinition Width="350"/><ColumnDefinition/></Grid.ColumnDefinitions>
   <Grid.RowDefinitions><RowDefinition Height="320"/><RowDefinition/></Grid.RowDefinitions>
   <Image Name="Patch" Margin="12,6" RenderOptions.BitmapScalingMode="HighQuality"/>
   <StackPanel Grid.Column="1" Margin="10,28,32,0">
    <TextBlock FontWeight="SemiBold" FontSize="18" Foreground="#20EFFF">Etherium Command Center</TextBlock>
    <TextBlock Name="Heading" FontWeight="SemiBold" FontSize="36" Margin="0,4,0,18">Updating ECC</TextBlock>
    <DockPanel>
     <TextBlock Name="Percent" DockPanel.Dock="Right" Foreground="#C16FFF" FontWeight="Bold"/>
     <TextBlock Name="Stage" Foreground="#20EFFF" FontWeight="SemiBold" TextTrimming="CharacterEllipsis">Preparing update</TextBlock>
    </DockPanel>
    <ProgressBar Name="Bar" Height="10" Margin="0,12,0,16" BorderThickness="0"
      Background="#253555" Foreground="#20EFFF" IsIndeterminate="True"/>
    <ScrollViewer Height="112" VerticalScrollBarVisibility="Auto">
     <TextBlock Name="Message" TextWrapping="Wrap">Waiting for Patch...</TextBlock>
    </ScrollViewer>
   </StackPanel>
   <Border Grid.Row="1" Grid.ColumnSpan="2" Margin="32,0,32,16" BorderBrush="#3F5685" BorderThickness="0,1,0,0" Padding="0,10,0,0">
    <ScrollViewer VerticalScrollBarVisibility="Auto">
     <StackPanel>
      <TextBlock Name="File" TextWrapping="Wrap" FontFamily="Consolas" FontSize="14"/>
      <TextBlock Name="Detail" TextWrapping="Wrap" Foreground="#A0B6D6" Margin="0,4,0,0" FontSize="14"/>
     </StackPanel>
    </ScrollViewer>
   </Border>
  </Grid>
 </Viewbox>
</Window>
'@)
$window.Content.MaxWidth=[Windows.SystemParameters]::WorkArea.Width-20
$window.Content.MaxHeight=[Windows.SystemParameters]::WorkArea.Height-52
foreach($name in 'Patch','Heading','Stage','Percent','Bar','Message','File','Detail'){
    Set-Variable -Name $name -Value $window.FindName($name)
}
try {
    # Decode immediately so the updater can replace the artwork.
    $bitmap=[Windows.Media.Imaging.BitmapImage]::new()
    $bitmap.BeginInit()
    $bitmap.CacheOption='OnLoad'
    $bitmap.UriSource=[uri]"$Root\Config\Branding\patchy.png"
    $bitmap.EndInit()
    $Patch.Source=$bitmap
    if([Windows.SystemParameters]::ClientAreaAnimation){
        $Patch.RenderTransform=[Windows.Media.TranslateTransform]::new()
        $float=[Windows.Media.Animation.DoubleAnimation]::new()
        $float.From=0
        $float.To=-5
        $float.Duration=[TimeSpan]::FromSeconds(1.6)
        $float.AutoReverse=$true
        $float.EasingFunction=[Windows.Media.Animation.SineEase]::new()
        $float.RepeatBehavior=[Windows.Media.Animation.RepeatBehavior]::Forever
        $Patch.RenderTransform.BeginAnimation([Windows.Media.TranslateTransform]::YProperty,$float)
    }
} catch { $Patch.Visibility='Hidden'; Write-ViewerEvent CONTEXT 'Optional patchy.png unavailable. Text progress remains visible.' }

$timer=[Windows.Threading.DispatcherTimer]::new()
$timer.Interval=[TimeSpan]::FromMilliseconds(300)
$state=@{stamp=0; worker=0; silent=[Diagnostics.Stopwatch]::StartNew(); closing=$false}
function Read-EccUpdateProgress {
    if ($state.closing) { $window.Close(); return }
    try {
        $stamp=[IO.File]::GetLastWriteTimeUtc($path).Ticks
        if ($stamp -ne $state.stamp -and [IO.File]::Exists($path)){
            # The worker atomically replaces this file, including its final report.
            # Hold the old snapshot only for the read and never block replacement.
            $stream=[IO.File]::Open($path,'Open','Read',([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
            try {
                if ($stream.Length -gt 65536) { throw 'Unexpected progress size' }
                $reader=[IO.StreamReader]::new($stream)
                try { $json=$reader.ReadToEnd() } finally { $reader.Dispose() }
            } finally { $stream.Dispose() }
            $record=$json | ConvertFrom-Json
            # Ignore stale or unrelated snapshots before changing the PID, silence clock or display.
            if($viewerParent -ne 'none' -and ($record.request -isnot [string] -or $record.request -cne $viewerParent)){throw 'Unexpected progress request'}
            if ($record.done -isnot [bool] -or $record.error -isnot [bool]){throw 'Incomplete record'}
            $state.worker=[int]$record.workerPid
            $Bar.Value=[Math]::Max(0.0,[Math]::Min(100.0,[double]$record.percent))
            $Bar.IsIndeterminate=$false
            $Percent.Text='{0:0}%' -f $Bar.Value
            $Stage.Text=[string]$record.stage
            $Message.Text=[string]$record.message
            $File.Text=[string]$record.file
            $Detail.Text=[string]$record.detail
            $state.stamp=$stamp
            $state.silent.Restart()
            if($viewer.warned){Write-ViewerEvent CONTEXT 'Progress reporting resumed.';$viewer.warned=$false}
            if ($record.error){
                $viewer.result='worker-reported-failure'
                $Heading.Text='Update issue'
                $Heading.Foreground='#FF7F88'
                $timer.Stop()
            } elseif ($record.done){
                $viewer.result='worker-reported-complete'
                $Heading.Text='Update finished'
                $Heading.Foreground='#37F2A9'
                $state.closing=$true
                $timer.Interval=[TimeSpan]::FromSeconds(2)
            } else { $Heading.Text='Updating ECC' }
            return
        }
    } catch { # Retry a locked or partially written snapshot on the next tick.
        $viewer.skipped++
    }
    $age=$state.silent.Elapsed.TotalSeconds
    if ($age -gt 3 -and $state.worker -gt 0 -and !(Get-Process -Id $state.worker -ErrorAction SilentlyContinue)){
        $timer.Stop()
        $viewer.result='unknown-delivery'
        Write-ViewerEvent ERROR 'Worker exited without terminal Progress.json. Open ECC update history before retrying.'
        $Bar.IsIndeterminate=$false
        $Heading.Text='Update status unknown'
        $Heading.FontSize=30
        $Heading.Foreground='#FF7F88'
        $Message.Text='The updater exited without a final status. Check update history before retrying.'
    } elseif ($age -gt 90){
        if(!$viewer.warned){Write-ViewerEvent ERROR 'No fresh Progress.json after 90 seconds. Wait for the worker and verify update history before retrying.';$viewer.warned=$true}
        $Heading.Text='Waiting for status'
        $Message.Text='No recent progress report. The update may still be running. Closing this window only hides progress.'
    }
}
$timer.Add_Tick({ Read-EccUpdateProgress })
$timer.Start()
try { [void]$window.ShowDialog() } finally { $timer.Stop() }
}catch{
    $viewer.result='failed'
    Write-ViewerEvent ERROR 'Progress display failed. The worker runs separately. Check update history after it exits.'
    throw 'Update viewer unavailable. Check update history after the worker exits.'
}finally{
    Write-ViewerEvent CONTEXT "Observer result=$($viewer.result). No update command was issued."
    Write-ViewerEvent PERF "totalMs=$($viewerClock.ElapsedMilliseconds) skipped=$($viewer.skipped)"
}
