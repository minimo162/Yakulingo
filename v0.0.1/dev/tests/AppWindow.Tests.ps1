Invoke-Case Server 'AppWindow' {
    $arguments='-NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -File "{0}\tests\Start-TestHost.ps1" -AppRoot "{1}"' -f $dev,$app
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
            $reply=Send-TestHttp /api/shutdown POST @{} $headers
            Assert-Phase ($reply.status -eq 200 -and $hostProcess.WaitForExit(10000) -and $edgeHandle.WaitForExit(10000)) 'Edge did not exit'
            Write-Host 'Edge --app ready=200 remaining=0'
        }finally{$edgeHandle.Dispose()}
    }finally{
        if(!$hostProcess.HasExited){$hostProcess.Kill();$hostProcess.WaitForExit()}
        $hostProcess.Dispose()
    }
}
