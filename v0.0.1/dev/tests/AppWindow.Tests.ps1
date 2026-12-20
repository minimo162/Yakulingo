Invoke-Case Server 'AppWindow' {
    # Keep the production --app URL and lifecycle while exercising it in headless Edge.
    $copy="$sandbox\app"
    Copy-Item -LiteralPath $app -Destination $copy -Recurse
    $launcher="$copy\src\Launcher.ps1"
    $source=[IO.File]::ReadAllText($launcher,[Text.Encoding]::UTF8)
    Assert-Phase ([regex]::Matches($source,'--app=http://').Count -eq 1) 'expected one Edge app launch'
    [IO.File]::WriteAllText($launcher,$source.Replace('--app=http://','--headless --disable-background-networking --app=http://'),[Text.Encoding]::UTF8)
    $arguments='-NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -File "{0}\tests\Start-TestHost.ps1" -AppRoot "{1}"' -f $dev,$copy
    $hostProcess=Start-Process "$PSHOME\powershell.exe" -ArgumentList $arguments -PassThru -WindowStyle Hidden
    try{
        $null=$hostProcess.Handle
        $clock=[Diagnostics.Stopwatch]::StartNew()
        do{
            if($hostProcess.HasExited -or $clock.Elapsed.TotalSeconds -gt 25){throw 'app startup timeout'}
            $edgeProcess=Get-CimInstance Win32_Process -Filter "ParentProcessId=$($hostProcess.Id) AND Name='msedge.exe'" | Where-Object {$_.CommandLine -match '--app='} | Select-Object -First 1
            if(!$edgeProcess){Start-Sleep -Milliseconds 100}
        }while(!$edgeProcess)
        Register-TestProcess $hostProcess.Id
        $edgeHandle=Get-Process -Id $edgeProcess.ProcessId
        $null=$edgeHandle.Handle
        try{
            $launch=[regex]::Match($edgeProcess.CommandLine,'--app=http://127\.0\.0\.1:(\d+)/\?token=([a-f0-9]{64})')
            Assert-Phase $launch.Success 'Edge app URL'
            $port=[int]$launch.Groups[1].Value
            $base="http://127.0.0.1:$port"
            $headers=@{'X-Yaku-Session'=$launch.Groups[2].Value;Origin=$base;Referer="$base/"}
            $ready=Send-TestHttp /api/ready GET $null $headers
            Assert-Phase ($ready.status -eq 200) 'app ready'
            $discovery="$env:YAKULINGO_V0_DATA_ROOT\runtime\server.json"
            $windowInfo=if(Test-Path $discovery){[IO.File]::ReadAllText($discovery)|ConvertFrom-Json}
            $reply=Send-TestHttp /api/shutdown POST @{} $headers
            Assert-Phase ($reply.status -eq 200 -and $hostProcess.WaitForExit(10000) -and $edgeHandle.WaitForExit(10000)) 'Edge did not exit'
            Assert-Phase ($windowInfo -and $windowInfo.pid -eq $hostProcess.Id -and $windowInfo.edgePid -eq $edgeProcess.ProcessId -and $windowInfo.port -eq $port -and $windowInfo.token -ceq $headers['X-Yaku-Session']) 'browser discovery'
            Assert-Phase (!(Test-Path $discovery)) 'stale discovery after browser exit'
            Write-Host 'Edge --app ready=200 remaining=0'
        }finally{$edgeHandle.Dispose()}
    }finally{
        if(!$hostProcess.HasExited){$hostProcess.Kill();$hostProcess.WaitForExit()}
        $hostProcess.Dispose()
    }
}
Invoke-Case Server 'ReopenExistingWindow' {
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        . "$app\src\Launcher.ps1"
        $context=@{Version=$info.version;AppRoot=$app;Root=$versionRoot;Transport='mock';UpdateModules=@("$app\src\InAppUpdate.ps1");CaptureModules=@();WorkerModules=@()}
        $opened=[Collections.Generic.List[string]]::new()
        function Start-Process($FilePath,[string[]]$ArgumentList,[switch]$PassThru,$WindowStyle){
            $opened.Add($ArgumentList -join ' ')
            if($PassThru){Get-Process -Id $PID}
        }
        $before=(Get-FileHash $infoFile).Hash
        $null=Start-YakuApp $context -NoBrowser
        Assert-Phase (!$opened.Count) 'NoBrowser launched Edge'
        $null=Start-YakuApp $context
        Assert-Phase ($opened.Count -eq 1 -and $opened[0].Contains("--app=$base/?token=$($info.token)") -and (Get-FileHash $infoFile).Hash -eq $before) 'existing server not reopened'
        Assert-Phase ($opened[0].Contains("$env:YAKULINGO_V0_DATA_ROOT\tmp\ui")) 'unexpected Edge profile'
        $opened.Clear()
        $invalid=$info.PSObject.Copy()
        $invalid.port=70000
        [IO.File]::WriteAllText($infoFile,($invalid|ConvertTo-Json))
        $notice=Invoke-YakuExistingInstance $infoFile $env:YAKULINGO_V0_DATA_ROOT 3>&1 6>&1 | Out-String
        Assert-Phase (!$opened.Count -and $notice.Trim().Length -and !$notice.Contains($info.token)) 'invalid port or disclosure'
        $info.pid=2147483647
        [IO.File]::WriteAllText($infoFile,($info|ConvertTo-Json))
        $notice=Start-YakuApp $context 3>&1 6>&1 | Out-String
        Assert-Phase (!$opened.Count -and !$notice.Contains($info.token)) 'stale launch or token disclosure'
        Assert-Phase ((Send-TestHttp /api/ready GET $null $headers).status -eq 200) 'original server lost'
    }
}
Invoke-Case Server 'WindowAction' {
    . "$app\src\Launcher.ps1"
    Assert-Phase ((Get-YakuInstanceAction $false ([IntPtr]1)) -eq 'focus') 'active handle'
    Assert-Phase ((Get-YakuInstanceAction $false ([IntPtr]::Zero)) -eq 'open') 'missing handle'
    Assert-Phase ((Get-YakuInstanceAction $true ([IntPtr]1)) -eq 'none') 'browser suppressed'
}
