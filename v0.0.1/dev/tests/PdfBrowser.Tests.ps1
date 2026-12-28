function Invoke-PdfEdge($Width,$Scenario,$Data,[string]$PrintFile){
    $params=@{scenario=$Scenario;files=$Data}|ConvertTo-Json -Depth 4 -Compress
    $source=[IO.File]::ReadAllText("$app\www\app.js")+"`r`nconst pdfTest=$params;`r`n"+[IO.File]::ReadAllText("$dev\tests\UiActions.js")+[IO.File]::ReadAllText("$dev\tests\PdfProbe.js")
    [IO.File]::WriteAllText("$copy\www\app.js",$source,[Text.Encoding]::UTF8)
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName=$browser
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardOutput=$true
    $start.RedirectStandardError=$true
    $mode=if($PrintFile){'--no-pdf-header-footer --print-to-pdf="'+$PrintFile+'"'}else{'--dump-dom'}
    $start.Arguments='--headless --no-first-run --disable-background-networking --disable-sync --disable-extensions --disable-gpu --user-data-dir="{0}\profile-{1}" --window-size={2},800 --virtual-time-budget=30000 {3} {4}/?token={5}' -f $sandbox,$Scenario,$Width,$mode,$base,$info.token
    $child=[Diagnostics.Process]::Start($start)
    try{
        $out=$child.StandardOutput.ReadToEndAsync()
        $err=$child.StandardError.ReadToEndAsync()
        Register-TestProcess $child.Id
        Assert-Phase ($child.WaitForExit(60000) -and $out.Wait(5000) -and $err.Wait(5000) -and $child.ExitCode -eq 0) "Edge $Scenario"
        if(!$PrintFile){
            $obs=[regex]::Match($out.Result,'data-observed="([^"]+)"').Groups[1].Value
            Write-Host "Edge $Scenario $Width $obs"
            Assert-Phase ($obs.StartsWith('PASS ')) "browser $Scenario $obs"
        }
    }finally{
        if(!$child.HasExited){$child.Kill();$child.WaitForExit()}
        $child.Dispose()
        Wait-TestEdgeProfile "$sandbox\profile-$Scenario"
    }
}
function Invoke-PdfBrowserCase([scriptblock]$Body){
    . "$app\src\Launcher.ps1"
    $browser=Get-YakuEdge
    $copy="$sandbox\app"
    Copy-Item $app $copy -Recurse
    $data=@{}
    foreach($name in 'mixed','layout','zero','broken','encrypted','six'){
        $data[$name]=[Convert]::ToBase64String((New-PdfFixture $name))
    }
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check $Body
    Assert-NoPdfTemp
    foreach($file in Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -File -Recurse -Force){
        $bytes=[IO.File]::ReadAllBytes($file.FullName)
        foreach($encoding in [Text.Encoding]::UTF8,[Text.Encoding]::Unicode){
            Assert-Phase ($encoding.GetString($bytes) -notmatch 'SOURCECANARY|TARGETCANARY|EDITCANARY|%PDF-1\.4') 'persistent PDF content'
        }
    }
}
Invoke-Case PdfBrowser 'LoadRecovery' {
    Invoke-PdfBrowserCase {Invoke-PdfEdge 390 errors $data}
}
Invoke-Case PdfBrowser 'ColumnsAndTable' {
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 layout $data}
}
Invoke-Case PdfBrowser 'LiteralSource' {
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 preview $data}
}
Invoke-Case PdfBrowser 'LiteralTranslation' {
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 markup $data}
}
foreach($width in 1100,900,390){
    Invoke-Case PdfBrowser "EditAndExport-$width" {
        Invoke-PdfBrowserCase {Invoke-PdfEdge $width edit $data}
    }
}
Invoke-Case PdfBrowser 'ProtectDocument' {
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 protect $data}
}
Invoke-Case PdfBrowser 'AuditWarning' {
    $env:YAKU_PDF_SCENARIO='warnings'
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 warnings $data}
}
Invoke-Case PdfBrowser 'CancelAndRetry' {
    $env:YAKU_PDF_SCENARIO='delay'
    Invoke-PdfBrowserCase {Invoke-PdfEdge 1100 cancel $data}
}
foreach($mode in 'compare','result'){
    Invoke-Case PdfBrowser "Print-$mode" {
        Invoke-PdfBrowserCase {
            $pdf="$sandbox\$mode.pdf"
            Invoke-PdfEdge 1100 $mode $data $pdf
            Invoke-PdfEdge 1100 "extract-$mode" @{printed=[Convert]::ToBase64String([IO.File]::ReadAllBytes($pdf))}
        }
    }
}
