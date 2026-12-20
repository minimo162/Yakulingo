Invoke-Case UI 'EdgeSmoke' {
    . "$app\src\Launcher.ps1"
    $env:YAKU_TEXT_SCENARIO='delay'
    $browser=Get-YakuEdge
    $copy="$sandbox\app"
    Copy-Item -LiteralPath $app -Destination $copy -Recurse
    $domSource=[IO.File]::ReadAllText("$app\copilot-bridge\BridgeDom.js")
    $probe='function readBridge(){'+[Environment]::NewLine+$domSource+[Environment]::NewLine+'return {latest,markStaleBanners};}'+[Environment]::NewLine+[IO.File]::ReadAllText("$dev\tests\UiActions.js")+[IO.File]::ReadAllText("$dev\tests\Probe.js")
    [IO.File]::AppendAllText("$copy\www\app.js",[Environment]::NewLine+$probe,[Text.Encoding]::UTF8)
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check {
        foreach($width in 1100,390){
            $start=[Diagnostics.ProcessStartInfo]::new()
            $start.UseShellExecute=$false
            $start.CreateNoWindow=$true
            $start.RedirectStandardOutput=$true
            $start.RedirectStandardError=$true
            $start.FileName=$browser
            $arguments='--headless --no-first-run --disable-background-networking --disable-sync --disable-extensions --disable-gpu --user-data-dir="{0}\profile{1}" --window-size={1},500 --virtual-time-budget=30000 --dump-dom {2}/?token={3}' -f $sandbox,$width,$base,$info.token
            $start.Arguments=$arguments
            $child=[Diagnostics.Process]::Start($start)
            $read=$child.StandardOutput.ReadToEndAsync()
            $errors=$child.StandardError.ReadToEndAsync()
            try{
                $null=$child.Handle
                Register-TestProcess $child.Id
                Assert-Phase ($child.WaitForExit(30000)) 'Edge timeout'
                Assert-Phase ($read.Wait(5000) -and $errors.Wait(5000)) 'browser stream timeout'
                $dom=$read.Result
                $obs=[regex]::Match($dom,'data-observed="([^"]+)"').Groups[1].Value
                Write-Host "Edge $width $obs"
                Assert-Phase ($obs.StartsWith('PASS ')) "browser $obs"
                $actualWidth=[int]$obs.Split(' ')[1]
                Assert-Phase (($actualWidth -lt 768) -eq ($width -lt 768)) "unexpected viewport $actualWidth"
            }finally{
                if(!$child.HasExited){$child.Kill();$child.WaitForExit()}
                $child.Dispose()
            }
        }
    }
}
