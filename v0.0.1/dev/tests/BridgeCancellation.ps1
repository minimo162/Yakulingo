function Test-BridgeCancellation($attachment){
    . "$app\src\CopilotClient.ps1"
    $dir="$sandbox\state"
    $client=New-YakuCopilotClient -Transport mock -StateDir $dir -EdgeProfileDir "$sandbox\profile"
    $bridgePid=$client.Connection.pid
    Register-TestProcess $bridgePid
    $worker=[powershell]::Create()
    $marker=[guid]::NewGuid().ToString('N')
    try{
        $envScenario=@{prompt="mock:delay=15000 $marker";attachments=@($attachment);modelCandidates=@('Auto');fallbackOnLimit=$true;completion=@{endMarker='END'}}
        $null=$worker.AddScript({
            param($source,$client,$request)
            $ErrorActionPreference='Stop'
            . $source
            Invoke-YakuCopilotTurn $client $request
        }).AddArgument("$app\src\CopilotClient.ps1").AddArgument($client).AddArgument($envScenario)
        $handle=$worker.BeginInvoke()
        $watch=[Diagnostics.Stopwatch]::StartNew()
        while(!$handle.IsCompleted -and $watch.Elapsed.TotalSeconds -lt 12){
            $progress=$client.Progress
            if($progress -and $progress.status -eq 'running' -and $progress.stage -eq 'processing' -and $progress.elapsedMs -gt 0){break}
            Start-Sleep -Milliseconds 40
        }
        $client.Cancel=$true
        Assert-Phase ($handle.AsyncWaitHandle.WaitOne(8000)) 'cancel timeout'
        $outcome=$worker.EndInvoke($handle)
        Assert-Phase ($progress -and $progress.stage -eq 'processing' -and $progress.elapsedMs -gt 0) 'progress'
        Assert-Phase ($outcome[0].status -eq 'cancelled') 'cancel outcome'
        $child=@(Get-Content "$dir\mock-events.jsonl" -Encoding UTF8 | ForEach-Object {$_|ConvertFrom-Json} | Where-Object op -eq child)[0]
    }finally{
        $worker.Dispose()
        Close-YakuCopilotClient $client
    }
    Assert-Phase (!(Get-Process -Id $bridgePid,$child.childPid -ErrorAction SilentlyContinue)) 'bridge processes'
    foreach($file in Get-ChildItem $sandbox -File -Recurse -Force){
        Assert-Phase (![IO.File]::ReadAllText($file.FullName).Contains($marker)) 'job data persists'
    }
    # A missing TEMP path must not match the separate LOCALAPPDATA usage directory.
    $jobs=Join-Path $sandbox 'copilot-bridge'
    if(Test-Path -LiteralPath $jobs){
        Assert-Phase (@(Get-ChildItem -LiteralPath $jobs -Force -Recurse -ErrorAction Stop).Count -eq 0) 'job residue'
    }
    Write-Host 'bridge child=0 host=0 jobs=0 canary=0'
}
