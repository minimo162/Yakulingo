function Start-YakuScreenCapture {
    if(!$env:YAKU_OCR_CAPTURE){throw 'missing synthetic capture'}
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName="$PSHOME\powershell.exe"
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardOutput=$true
    $start.RedirectStandardError=$true
    $command={
        if($env:YAKU_OCR_CAPTURE -eq 'delay'){Start-Sleep -Seconds 60}
        [Console]::WriteLine($env:YAKU_OCR_CAPTURE)
    }
    $start.Arguments='-NoProfile -NonInteractive -STA -EncodedCommand '+[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command.ToString()))
    $child=[Diagnostics.Process]::Start($start)
    [IO.File]::WriteAllText("$env:TEMP\capture.pid",[string]$child.Id)
    $deadline=[datetime]::UtcNow.AddSeconds(15)
    if($env:YAKU_OCR_CAPTURE -eq 'delay'){$deadline=[datetime]::UtcNow.AddSeconds(3)}
    @{process=$child;stdout=$child.StandardOutput.ReadToEndAsync();stderr=$child.StandardError.ReadToEndAsync();deadline=$deadline}
}
