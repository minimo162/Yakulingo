. "$PSScriptRoot\BridgeCancellation.ps1"
Invoke-Case Bridge 'AttachmentProgressCancelRelease' {
    $attachment="$sandbox\sample.txt"
    [IO.File]::WriteAllText($attachment,'synthetic')
    Test-BridgeCancellation $attachment
}

function Invoke-AnchorCase($Check,[int]$PoolSize=2){
    . "$app\src\UiHost.ps1"
    . "$app\src\CopilotClient.ps1"
    $dir="$sandbox\bridge"
    $anchor=New-YakuBridgeAnchor mock $dir $PoolSize
    $client=New-YakuCopilotClient -Transport mock -Anchor $anchor
    $env:COPILOT_BRIDGE_MOCK_REPLY="OK`nEND"
    $request=@{prompt="synthetic`nEND";modelCandidates=@('Auto');fallbackOnLimit=$true;completion=@{endMarker='END'}}
    try{& $Check}
    finally{
        Close-YakuCopilotClient $client
        Close-YakuBridgeAnchor $anchor
    }
}
function Assert-AnchorTurn {
    $result=Invoke-YakuCopilotTurn $client $request
    Assert-Phase ($result.status -eq 'succeeded') "anchor turn $($result.status)"
    Register-TestProcess $anchor.Connection.pid
}
Invoke-Case Bridge 'AnchorReuse' {
    $ids=@{}
    Invoke-AnchorCase {
        Start-YakuBridgeWarmup $anchor
        Assert-Phase ($anchor.Phase -eq 'ready') "warmup $($anchor.Code)"
        $ids.hostId=$anchor.Connection.pid
        Assert-AnchorTurn
        Close-YakuCopilotClient $client
        Assert-Phase ((Get-Process -Id $ids.hostId) -and (Test-Path "$dir\bridge.json")) 'lease lost'
        $client=New-YakuCopilotClient -Transport mock -Anchor $anchor
        Assert-AnchorTurn
        Assert-Phase ($client.Connection.pid -eq $ids.hostId) 'pid changed'
        $events=Get-Content "$dir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json
        $children=@($events | Where-Object op -eq child)
        Assert-Phase ($children.Count -eq 1 -and @($events | Where-Object op -eq submit).Count -eq 2) 'event counts'
        $ids.child=$children[0].childPid
        Register-TestProcess $ids.child
    }
    Assert-Phase (!(Get-Process -Id $ids.hostId,$ids.child -ErrorAction SilentlyContinue)) 'anchor processes'
    Assert-Phase (!(Test-Path "$sandbox\bridge\bridge.json") -and !(Test-Path "$sandbox\bridge\bridge.token")) 'anchor files'
}
Invoke-Case Bridge 'AnchorSignin' {
    $env:COPILOT_BRIDGE_MOCK_ORIGIN='https://login.microsoftonline.com/'
    $env:COPILOT_BRIDGE_MOCK_SCENARIO='signin-recover'
    Invoke-AnchorCase {
        $timer=[Diagnostics.Stopwatch]::StartNew()
        Start-YakuBridgeWarmup $anchor 20
        Assert-Phase ($anchor.Phase -eq 'signin_required' -and $timer.Elapsed.TotalSeconds -lt 20) "signin phase $($anchor.Phase)"
        $timer.Restart()
        $errorCode=''
        try{Invoke-YakuCopilotTurn $client $request}catch{$errorCode=$_.Exception.Message}
        Assert-Phase ($errorCode -eq 'signin_required' -and $timer.Elapsed.TotalSeconds -lt 2) 'signin fast failure'
        Invoke-YakuSignin $client
        Assert-Phase ($anchor.Phase -eq 'ready') 'signin recovery'
        Assert-AnchorTurn
    }
}
Invoke-Case Bridge 'AnchorJoin' {
    $env:COPILOT_BRIDGE_MOCK_NEWCHAT_MS='1500'
    # Isolate joining from the second slot's intentional next-turn prefetch.
    Invoke-AnchorCase -PoolSize 1 -Check {
        $warm=Start-YakuBridgeTask @{WorkerModules=@()} $anchor
        try{
            $timer=[Diagnostics.Stopwatch]::StartNew()
            while($anchor.Phase -eq 'idle' -and $timer.Elapsed.TotalSeconds -lt 5){Start-Sleep -Milliseconds 10}
            Assert-Phase ($anchor.Phase -eq 'connecting') 'warmup not started'
            Assert-AnchorTurn
        }finally{Complete-YakuBridgeTask $warm}
        $events=Get-Content "$dir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json
        $opens=0
        foreach($event in $events){
            if($event.op -eq 'submit'){break}
            if($event.op -eq 'newChat'){$opens++}
        }
        Assert-Phase ($opens -eq 1 -and $event.op -eq 'submit' -and @($events | Where-Object op -eq child).Count -eq 1) 'warmup duplicated'
    }
}
Invoke-Case Bridge 'AnchorCancel' {
    Invoke-AnchorCase {
        Start-YakuBridgeWarmup $anchor
        $bridgeId=$anchor.Connection.pid
        $worker=[powershell]::Create()
        try{
            $slow=$request.Clone()
            $slow.prompt="mock:delay=15000`nEND"
            $null=$worker.AddScript({
                param($source,$client,$request)
                $ErrorActionPreference='Stop'
                . $source
                Invoke-YakuCopilotTurn $client $request
            }).AddArgument("$app\src\CopilotClient.ps1").AddArgument($client).AddArgument($slow)
            $task=$worker.BeginInvoke()
            $timer=[Diagnostics.Stopwatch]::StartNew()
            while((!$client.Progress -or $client.Progress.stage -ne 'processing') -and $timer.Elapsed.TotalSeconds -lt 10){Start-Sleep -Milliseconds 40}
            $client.Cancel=$true
            Assert-Phase ($task.AsyncWaitHandle.WaitOne(5000) -and $worker.EndInvoke($task)[0].status -eq 'cancelled') 'anchor cancel'
        }finally{$worker.Dispose()}
        $client.Cancel=$false
        Assert-AnchorTurn
        Assert-Phase ($anchor.Connection.pid -eq $bridgeId) 'cancel killed host'
    }
}
Invoke-Case Bridge 'AnchorRecover' {
    Invoke-AnchorCase {
        Assert-AnchorTurn
        $oldId=$anchor.Connection.pid
        $old=Get-Process -Id $oldId
        try{$old.Kill();$old.WaitForExit()}finally{$old.Dispose()}
        Assert-AnchorTurn
        Assert-Phase ($anchor.Connection.pid -ne $oldId) 'host not replaced'
    }
}
Invoke-Case Bridge 'StableMs' {
    . "$app\src\CopilotClient.ps1"
    $capture=@{}
    function Start-CopilotBridgeJob($Connection,$Request){
        $capture.request=$Request
        throw 'captured'
    }
    $client=@{Connection=$null;Anchor=$null;Cancel=$false}
    try{Invoke-YakuTranslatorTurn $client synthetic TEST}
    catch{if($_.Exception.Message -ne 'captured'){throw}}
    Assert-Phase ($capture.request.completion.timeouts.stableMs -eq 700 -and $capture.request.completion.endMarker -ceq 'YAKULINGO_END:TEST') 'completion settings'
}
