Invoke-Case OcrCapture 'SyntheticPng' {
    $bytes=[Convert]::FromBase64String((New-OcrImage))
    Assert-Phase ([BitConverter]::ToString($bytes,0,8) -ceq '89-50-4E-47-0D-0A-1A-0A') 'signature'
    $stream=[IO.MemoryStream]::new($bytes)
    $bitmap=[Drawing.Bitmap]::new($stream)
    try{
        Assert-Phase ($bitmap.Width -eq 720 -and $bitmap.Height -eq 64) 'fixture dimensions'
        $ink=0
        for($x=0;$x -lt 720;$x+=4){
            for($y=0;$y -lt 64;$y+=2){if($bitmap.GetPixel($x,$y).R -lt 128){$ink++}}
        }
        Assert-Phase ($ink -gt 50) 'empty fixture'
    }finally{$bitmap.Dispose();$stream.Dispose()}
}
Invoke-Case OcrCapture 'CorruptPng' {
    . "$app\src\ScreenCapture.ps1"
    $bytes=[Convert]::FromBase64String((New-OcrImage))
    $null=Read-YakuPngHeader $bytes
    $bytes[32]=$bytes[32] -bxor 1
    $rejected=$false
    try{$null=Read-YakuPngHeader $bytes}catch{$rejected=$_.Exception.GetBaseException() -is [IO.InvalidDataException]}
    Assert-Phase $rejected 'damaged PNG header accepted'
}
Invoke-Case OcrCapture 'MixedDpi' {
    . "$app\src\ScreenCapture.ps1"
    Initialize-YakuCaptureTypes
    $left=[YakuV0.MonitorLayout]::new(-1920,0,1920,1080,96)
    $main=[YakuV0.MonitorLayout]::new(0,0,1920,1080,120)
    $right=[YakuV0.MonitorLayout]::new(1920,-300,1920,1080,144)
    foreach($row in @(@($left,-1820,80),@($main,125,100),@($right,2070,-180))){
        $point=$row[0].ToPhysical(100,80)
        Assert-Phase ($point.X -eq $row[1] -and $point.Y -eq $row[2]) 'origin or DPI'
        $dip=$row[0].ToDip($point.X,$point.Y)
        Assert-Phase ($dip.X -eq 100 -and $dip.Y -eq 80) 'DIP roundtrip'
    }
    $bounds=[Drawing.Rectangle]::new(-1920,-300,5760,1380)
    $rect=[YakuV0.ScreenCapture]::PhysicalRect($right.ToPhysical(100,80),$left.ToPhysical(100,80),$bounds)
    Assert-Phase ($rect.Equals([Drawing.Rectangle]::new(-1820,-180,3890,260))) 'reverse drag across monitors'
    $clamped=[YakuV0.ScreenCapture]::PhysicalRect([Drawing.Point]::new(-2000,-400),[Drawing.Point]::new(4000,1100),$bounds)
    Assert-Phase ($clamped.Equals($bounds)) 'virtual clamp'
}
Invoke-Case OcrCapture 'SmallSelections' {
    . "$app\src\ScreenCapture.ps1"
    Initialize-YakuCaptureTypes
    $bounds=[Drawing.Rectangle]::new(0,0,100,100)
    foreach($end in @([Drawing.Point]::new(7,20),[Drawing.Point]::new(20,7),[Drawing.Point]::Empty)){
        $code=$null
        try{$null=[YakuV0.ScreenCapture]::PhysicalRect([Drawing.Point]::Empty,$end,$bounds)}
        catch{$code=$_.Exception.GetBaseException().Message}
        Assert-Phase ($code -ceq 'selection_too_small') "tiny region $end"
    }
    $monitor=[YakuV0.MonitorLayout]::new(0,0,100,100,120)
    $rect=[YakuV0.ScreenCapture]::PhysicalRect([Drawing.Point]::Empty,$monitor.ToPhysical(6.4,6.4),$bounds)
    Assert-Phase ($rect.Width -eq 8 -and $rect.Height -eq 8) 'valid physical minimum'
}
Invoke-Case OcrCapture 'SelectedPixels' {
    . "$app\src\ScreenCapture.ps1"
    Initialize-YakuCaptureTypes
    $surface=[Drawing.Bitmap]::new(30,25)
    $draw=[Drawing.Graphics]::FromImage($surface)
    try{
        $draw.Clear([Drawing.Color]::Magenta)
        $draw.DrawRectangle([Drawing.Pens]::Red,3,4,17,13)
        for($x=0;$x -lt 16;$x++){
            for($y=0;$y -lt 12;$y++){$surface.SetPixel($x+4,$y+5,[Drawing.Color]::FromArgb(25,$x,$y))}
        }
        $origin=[Drawing.Point]::new(-20,-10)
        $rect=[Drawing.Rectangle]::new(-16,-5,16,12)
        $source=[YakuV0.BitmapScreenSource]::new($surface,$origin)
        $png=[YakuV0.ScreenCapture]::Crop($source,$rect)
        $header=Read-YakuPngHeader $png
        Assert-Phase ($header.width -eq 16 -and $header.height -eq 12) 'PNG dimensions'
        $stream=[IO.MemoryStream]::new($png)
        $image=[Drawing.Bitmap]::new($stream)
        try{
            Assert-Phase ($image.Width -eq 16 -and $image.Height -eq 12 -and $image.PixelFormat -eq 'Format32bppArgb') 'decoded PNG'
            for($x=0;$x -lt 16;$x++){
                for($y=0;$y -lt 12;$y++){
                    Assert-Phase ($image.GetPixel($x,$y).ToArgb() -eq [Drawing.Color]::FromArgb(25,$x,$y).ToArgb()) "pixel $x,$y"
                }
            }
        }finally{$image.Dispose();$stream.Dispose()}
    }finally{$draw.Dispose();$surface.Dispose()}
}
Invoke-Case OcrCapture 'SelectionBoxes' {
    . "$app\src\ScreenCapture.ps1"
    $image=New-OcrImage
    [IO.File]::WriteAllBytes("$sandbox\shot.png",[Convert]::FromBase64String($image))
    # 範囲の選択だけを差し替え、子プロセスが返す文字の位置を確かめる。
    $command={
        $ErrorActionPreference='Stop'
        $ProgressPreference='SilentlyContinue'
        Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @"
namespace YakuV0 {
    public static class ScreenCapture {
        public static byte[] Select() { return System.IO.File.ReadAllBytes(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "shot.png")); }
        public static System.Drawing.Size ValidatePng(byte[] png) { return new System.Drawing.Size(720, 64); }
    }
}
"@
        . $env:TEST_CAPTURE_SOURCE
        Invoke-YakuScreenSelection
    }
    $start=[Diagnostics.ProcessStartInfo]::new("$PSHOME\powershell.exe",'-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand '+[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command.ToString())))
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardOutput=$true
    $start.RedirectStandardError=$true
    $start.EnvironmentVariables['TEST_CAPTURE_SOURCE']="$app\src\ScreenCapture.ps1"
    $child=[Diagnostics.Process]::Start($start)
    Register-TestProcess $child.Id
    $capture=@{process=$child;stdout=$child.StandardOutput.ReadToEndAsync();stderr=$child.StandardError.ReadToEndAsync()}
    $finished=$child.WaitForExit(30000)
    $result=Complete-YakuScreenCapture $capture
    Assert-Phase ($finished -and !$result.ContainsKey('code') -and $result.image -ceq $image) 'selection child failed'
    Assert-Phase ($capture.stdout.Result -cnotmatch '[^\x00-\x7F]') 'output depends on the console encoding'
    $null=[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
    if(@([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages).Count){
        Assert-Phase ($result.boxes.Count -gt 0 -and (@($result.boxes | ForEach-Object {$_.text}) -join '') -match 'Sales') 'text positions missing'
    }
    foreach($box in $result.boxes){
        Assert-Phase ($box.x -ge 0 -and $box.y -ge 0 -and $box.w -gt 0 -and $box.h -gt 0 -and $box.x+$box.w -le 720 -and $box.y+$box.h -le 64) 'box outside the image'
    }
}
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Path "$dev\tests\OcrWindows.cs"
function Assert-DesktopPixels($Result){
    if($Result.ContainsKey('code')){throw "desktop selection $($Result.code)"}
    Assert-Phase ($Result.width -eq 16 -and $Result.height -eq 12) "desktop dimensions $($Result.width)x$($Result.height)"
    Assert-Phase ($Result.boxes -is [array] -and !$Result.boxes.Count) 'boxes for an image without text'
    $stream=[IO.MemoryStream]::new([Convert]::FromBase64String($Result.image))
    $decoded=[Drawing.Bitmap]::new($stream)
    try{
        for($x=0;$x -lt 16;$x++){
            for($y=0;$y -lt 12;$y++){
                Assert-Phase ($decoded.GetPixel($x,$y).ToArgb() -eq $pattern.GetPixel(32+$x,32+$y).ToArgb()) "desktop pixel $x,$y"
            }
        }
    }finally{$decoded.Dispose();$stream.Dispose()}
}
foreach($action in 'Escape','RightClick','Drag'){
    Invoke-Case OcrCapture "Overlay-$action" {
        . "$app\src\ScreenCapture.ps1"
        $previous=[OcrWindows]::SetThreadDpiAwarenessContext([intptr](-4))
        $form=$null
        $child=$null
        try{
            if($action -eq 'Drag'){
                $pattern=[Drawing.Bitmap]::new(160,120)
                $form=[Windows.Forms.Form]::new()
                $form.FormBorderStyle='None'
                $form.StartPosition='Manual'
                $form.Bounds=[Drawing.Rectangle]::new(48,48,160,120)
                $form.TopMost=$true
                $form.BackColor=[Drawing.Color]::Magenta
                for($x=0;$x -lt 16;$x++){
                    for($y=0;$y -lt 12;$y++){$pattern.SetPixel(32+$x,32+$y,[Drawing.Color]::FromArgb(100,10*$x,15*$y))}
                }
                $form.BackgroundImageLayout='None'
                $form.BackgroundImage=$pattern
                $form.Show()
                $form.Refresh()
                [Windows.Forms.Application]::DoEvents()
            }
            $capture=Start-YakuScreenCapture
            $child=$capture.process
            Register-TestProcess $child.Id
            $watch=[Diagnostics.Stopwatch]::StartNew()
            $count=[Windows.Forms.Screen]::AllScreens.Length
            $previousHandles=$null
            do{
                [Windows.Forms.Application]::DoEvents()
                $windows=[OcrWindows]::Visible($child.Id)
                # First Show() can pump messages while the other monitors are being positioned.
                # Require the same responsive set across two passes through the dispatcher.
                $handles=$windows -join ','
                if($windows.Length -eq $count -and $handles -ceq $previousHandles){break}
                $previousHandles=$handles
                if($child.HasExited -or $watch.Elapsed.TotalSeconds -gt 15){throw 'overlay count'}
                Start-Sleep -Milliseconds 40
            }while($true)
            if($form){[OcrWindows]::Drag($child.Id,$form.Handle)}
            else{[OcrWindows]::Cancel($windows[0],$child.Id,($action -eq 'Escape'))}
            # The overlay must close promptly. OCR on the selected pixels runs after the windows close.
            $exit=[Diagnostics.Stopwatch]::StartNew()
            while(!$child.HasExited -and @($windows | Where-Object {[OcrWindows]::IsWindow($_)}).Count -and $exit.ElapsedMilliseconds -lt 5000){
                [Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 40
            }
            Assert-Phase (!@($windows | Where-Object {[OcrWindows]::IsWindow($_)}).Count) 'overlay did not close'
            Assert-Phase ($child.WaitForExit(30000) -and $child.ExitCode -eq 0) 'overlay child did not stop'
            $result=Complete-YakuScreenCapture $capture
            $child=$null
            if($form){Assert-DesktopPixels $result}
            else{Assert-Phase ($result.code -ceq 'cancelled') 'cancel code'}
            foreach($window in $windows){Assert-Phase (![OcrWindows]::IsWindow($window)) 'window remains'}
        }finally{
            if($child){
                if(!$child.HasExited){$child.Kill();[void]$child.WaitForExit(5000)}
                $child.Dispose()
            }
            if($form){$form.Close();$form.Dispose();$pattern.Dispose()}
            [void][OcrWindows]::SetThreadDpiAwarenessContext($previous)
        }
    }
}
