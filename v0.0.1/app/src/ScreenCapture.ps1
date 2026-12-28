function Initialize-YakuCaptureTypes {
    if('YakuV0.ScreenCapture' -as [type]){return}
    Add-Type -AssemblyName System.Drawing,WindowsBase,PresentationCore,PresentationFramework,System.Xaml
    $references=@('System.Drawing','System.Xaml',[Windows.Point].Assembly.Location,
        [Windows.Media.Brush].Assembly.Location,[Windows.Window].Assembly.Location)
    Add-Type -Path "$PSScriptRoot\ScreenCapture.cs" -ReferencedAssemblies $references
}

function Read-YakuPngHeader([byte[]]$Bytes){
    Initialize-YakuCaptureTypes
    [YakuV0.ScreenCapture]::ValidatePng($Bytes)
}

function Invoke-YakuScreenSelection {
    try{
        Initialize-YakuCaptureTypes
        # 範囲を選んでもらっている間に、文字の位置を読む準備を済ませておく。
        . "$PSScriptRoot\OcrLines.ps1"
        $warm=Start-YakuOcrRows
        $png=[YakuV0.ScreenCapture]::Select()
        $size=Read-YakuPngHeader $png
        $null=Receive-YakuOcrRows $warm
        $boxes=@(foreach($row in Receive-YakuOcrRows (Start-YakuOcrRows $png)){@{x=$row.X;y=$row.Y;w=$row.W;h=$row.H;text=$row.Text}})
        $result=@{width=$size.Width;height=$size.Height;image=[Convert]::ToBase64String($png);boxes=$boxes}
    }catch{
        $code=$_.Exception.GetBaseException().Message
        if($code -cnotin 'selection_too_small','cancelled','capture_timeout'){$code='capture_failed'}
        $result=@{code=$code}
    }
    # 標準出力の文字コードに左右されないよう、ASCII だけで書く。
    [Console]::WriteLine([regex]::Replace(($result|ConvertTo-Json -Depth 4 -Compress),'[^\x00-\x7F]',{param($m) '\u{0:x4}' -f [int]$m.Value[0]}))
}

function Start-YakuScreenCapture {
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName="$PSHOME\powershell.exe"
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardOutput=$true
    $start.RedirectStandardError=$true
    $command='$ProgressPreference="SilentlyContinue"; $ErrorActionPreference="Stop"; . '''+$PSCommandPath.Replace("'","''")+'''; Invoke-YakuScreenSelection'
    $start.Arguments='-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand '+[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
    $child=[Diagnostics.Process]::Start($start)
    @{process=$child;stdout=$child.StandardOutput.ReadToEndAsync();stderr=$child.StandardError.ReadToEndAsync();deadline=[datetime]::UtcNow.AddSeconds(120)}
}

function Stop-YakuScreenCapture($Capture){
    $child=$Capture.process
    try{
        if(!$child.HasExited){
            try{$child.Kill()}catch [InvalidOperationException]{if(!$child.HasExited){throw}}
            $child.WaitForExit()
        }
    }finally{$child.Dispose()}
}

function Complete-YakuScreenCapture($Capture){
    try{
        if(!$Capture.process.HasExited){return @{code='capture_timeout'}}
        if($Capture.process.ExitCode -ne 0 -or $Capture.stderr.Result){throw 'capture_failed'}
        $result=$Capture.stdout.Result|ConvertFrom-Json
        if($result.PSObject.Properties['code']){
            if($result.code -cnotin 'selection_too_small','cancelled','capture_timeout'){throw 'capture_failed'}
            return @{code=$result.code}
        }
        $size=Read-YakuPngHeader ([Convert]::FromBase64String($result.image))
        if($size.Width -ne $result.width -or $size.Height -ne $result.height){throw 'capture_failed'}
        @{width=$size.Width;height=$size.Height;image=$result.image;boxes=@(if($result.PSObject.Properties['boxes']){$result.boxes})}
    }catch{
        @{code='capture_failed'}
    }finally{Stop-YakuScreenCapture $Capture}
}
