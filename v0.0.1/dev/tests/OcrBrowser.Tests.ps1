function Invoke-OcrEdge($Width,$Scenario){
    . "$app\src\Launcher.ps1"
    $browser=Get-YakuEdge
    $copy="$sandbox\app"
    Copy-Item $app $copy -Recurse
    $image=New-OcrImage
    $env:YAKU_OCR_CAPTURE=@{width=720;height=64;image=$image}|ConvertTo-Json -Compress
    $env:COPILOT_BRIDGE_MOCK_REPLY="[[SOURCE]]`n$ocrSource`n[[TRANSLATION]]`nSales 13% met the target OCROUTPUT"
    if($Scenario -eq 'cancel'){$env:YAKU_OCR_SCENARIO='delay'}
    $probe=[IO.File]::ReadAllText("$dev\tests\UiActions.js")+[IO.File]::ReadAllText("$dev\tests\OcrProbe.js")
    [IO.File]::AppendAllText("$copy\www\app.js","`r`nconst ocrScenario='$Scenario';`r`n"+$probe,[Text.Encoding]::UTF8)
    Invoke-TestHost $ocrHost -TestApp $copy -Check {
        $start=[Diagnostics.ProcessStartInfo]::new()
        $start.FileName=$browser
        $start.UseShellExecute=$false
        $start.CreateNoWindow=$true
        $start.RedirectStandardOutput=$true
        $start.RedirectStandardError=$true
        $start.Arguments='--headless --no-first-run --disable-background-networking --disable-sync --disable-extensions --disable-gpu --inprivate --user-data-dir="{0}\profile" --window-size={1},800 --virtual-time-budget=45000 --dump-dom {2}/?token={3}' -f $sandbox,$Width,$base,$info.token
        $child=[Diagnostics.Process]::Start($start)
        try{
            $out=$child.StandardOutput.ReadToEndAsync()
            $err=$child.StandardError.ReadToEndAsync()
            Register-TestProcess $child.Id
            Assert-Phase ($child.WaitForExit(75000) -and $out.Wait(5000) -and $err.Wait(5000) -and $child.ExitCode -eq 0) 'Edge timeout'
            $obs=[regex]::Match($out.Result,'data-ocr-observed="([^"]+)"').Groups[1].Value
            Assert-Phase ($obs -ceq "PASS $Scenario") "Edge $Width $Scenario $obs"
        }finally{
            if(!$child.HasExited){$child.Kill();[void]$child.WaitForExit(5000)}
            $child.Dispose()
        }
    }
    Assert-NoOcrTemp
    foreach($file in Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -File -Recurse -Force){
        $raw=[IO.File]::ReadAllBytes($file.FullName)
        foreach($encoding in [Text.Encoding]::UTF8,[Text.Encoding]::Unicode){
            $content=$encoding.GetString($raw)
            Assert-Phase ($content -notmatch 'OCRINPUT|OCROUTPUT' -and !$content.Contains($image.Substring(64,64))) 'browser content persisted'
        }
    }
}
foreach($width in 390,1100){
    Invoke-Case OcrBrowser "PreviewAndResult-$width" {Invoke-OcrEdge $width result}
}
Invoke-Case OcrBrowser 'ImmediateCancel' {Invoke-OcrEdge 1100 cancel}
Invoke-Case OcrBrowser 'Errors' {Invoke-OcrEdge 1100 errors}
