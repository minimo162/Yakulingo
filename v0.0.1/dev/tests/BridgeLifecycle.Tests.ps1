. "$PSScriptRoot\BridgeCancellation.ps1"
Invoke-Case Bridge 'AttachmentProgressCancelRelease' {
    $attachment="$sandbox\sample.txt"
    [IO.File]::WriteAllText($attachment,'synthetic')
    Test-BridgeCancellation $attachment
}

function Invoke-AnchorCase($Check,[int]$PoolSize=2){
    . "$app\src\UiHost.ps1"
    . "$app\src\CopilotClient.ps1"
    $stateDir="$sandbox\bridge\state"
    $profileDir="$sandbox\bridge\profile"
    $anchor=New-YakuBridgeAnchor -Transport mock -StateDir $stateDir -EdgeProfileDir $profileDir -PoolSize $PoolSize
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
    Assert-Phase ($result.status -eq 'succeeded' -and $result.modelUsed -ceq 'Auto') "anchor turn $($result.status) $($result.modelUsed)"
    Register-TestProcess $anchor.Connection.pid
}
Invoke-Case Bridge 'AnchorPolicy' {
    . "$app\src\CopilotClient.ps1"
    function New-CopilotBridgeAnchor { $env:COPILOT_BRIDGE_MODEL_POLICY }
    foreach($policy in 'auto','requested','all','app'){
        $env:COPILOT_BRIDGE_MODEL_POLICY=$policy
        Assert-Phase ((New-YakuBridgeAnchor -Transport mock) -ceq $policy) "preserve $policy"
    }
}
Invoke-Case Bridge 'AnchorReuse' {
    $env:COPILOT_BRIDGE_MOCK_SCENARIO='model-family'
    $ids=@{}
    Invoke-AnchorCase {
        Start-YakuBridgeWarmup $anchor
        Assert-Phase ($anchor.Phase -eq 'ready') "warmup $($anchor.Code)"
        Assert-Phase ($env:COPILOT_BRIDGE_MODEL_POLICY -ceq 'requested') 'host model policy'
        $request=@{prompt=$request.prompt;completion=$request.completion}
        $ids.hostId=$anchor.Connection.pid
        Assert-AnchorTurn
        Close-YakuCopilotClient $client
        Assert-Phase ((Get-Process -Id $ids.hostId) -and (Test-Path "$stateDir\bridge.json")) 'lease lost'
        $client=New-YakuCopilotClient -Transport mock -Anchor $anchor
        Assert-AnchorTurn
        Assert-Phase ($client.Connection.pid -eq $ids.hostId) 'pid changed'
        $events=Get-Content "$stateDir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json
        Assert-Phase (@($events | Where-Object op -eq selectModel).Count -eq 0) 'unexpected model preselection'
        $children=@($events | Where-Object op -eq child)
        Assert-Phase ($children.Count -eq 1 -and @($events | Where-Object op -eq submit).Count -eq 2) 'event counts'
        $ids.child=$children[0].childPid
        Register-TestProcess $ids.child
    }
    Assert-Phase (!(Get-Process -Id $ids.hostId,$ids.child -ErrorAction SilentlyContinue)) 'anchor processes'
    Assert-Phase (!(Test-Path "$sandbox\bridge\state\bridge.json") -and !(Test-Path "$sandbox\bridge\state\bridge.token")) 'anchor files'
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
        Start-YakuBridgeWarmup $anchor -Async
        Assert-Phase ((Get-CopilotBridgeAnchorState $anchor).state -in 'connecting','warming') 'warmup not started'
        Assert-AnchorTurn
        $events=Get-Content "$stateDir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json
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

        # Keep the non-resident host alive while its original lease is released.
        $hostId=$anchor.Connection.pid
        $lease=$anchor.Connection.leaseId
        $keeper=Connect-CopilotBridge -ClientName YakuLingo -Transport mock -StateDir $stateDir -EdgeProfileDir $profileDir -PoolSize 2
        try{
            $null=Release-BridgeConnection $anchor.Connection
            $code=$null
            try{$null=Invoke-BridgeHttp $keeper POST release @{leaseId=$lease}}catch{$code=Get-BridgeFailureCode $_}
            Assert-Phase ($code -ceq 'unknown_lease') 'released lease accepted'
            Assert-AnchorTurn
            Assert-Phase ($anchor.Connection.pid -eq $hostId -and $anchor.Connection.leaseId -and $anchor.Connection.leaseId -cne $lease) 'lease not renewed'
        }finally{Disconnect-CopilotBridge $keeper}
    }
}
Invoke-Case Bridge 'StableMs' {
    . "$app\src\CopilotClient.ps1"
    . "$app\copilot-bridge\BridgeRequest.ps1"
    Assert-Phase ($null -eq (Get-Variable YakuTurnStableMs -Scope Script -ErrorAction SilentlyContinue)) 'stable override'
    $capture=@{}
    function Invoke-YakuCopilotTurn($Client,$Request){
        $capture.request=$Request
        @{status='succeeded';replyText='OK'}
    }
    $null=Invoke-YakuTranslatorTurn @{Cancel=$false} '営業利益は15億円を超えない' TEST
    $raw=$capture.request
    Assert-Phase ($raw.completion.endMarker -ceq 'YAKULINGO_END:TEST' -and !$raw.completion.ContainsKey('timeouts') -and ($raw.model -ceq 'Auto') -and !$raw.ContainsKey('modelCandidates')) 'request overrides'
    # 既定の requested では、アプリが指定した Auto だけを使う。
    Assert-Phase ($BridgeModelPolicy -ceq 'requested') 'bridge default policy'
    $job=ConvertTo-BridgeJobRequest ($raw | ConvertTo-Json -Depth 8 | ConvertFrom-Json)
    Assert-Phase ($job.completion.timeouts.stableMs -eq 600 -and $job.implicitModel -and ($job.modelCandidates -join ',') -ceq 'Auto') 'marker defaults'
    $plain=ConvertTo-BridgeJobRequest ([pscustomobject]@{prompt='synthetic'})
    Assert-Phase ($plain.completion.timeouts.stableMs -eq 1800) 'plain defaults'
}
Invoke-Case Bridge 'PathResolutionAndStatus' {
    . "$app\src\CopilotClient.ps1"
    $root=$env:YAKULINGO_V0_DATA_ROOT
    try{
        $env:YAKULINGO_V0_DATA_ROOT=$null
        $default=New-YakuBridgeAnchor -Transport mock
        $base="$env:LOCALAPPDATA\copilot-bridge\clients\yakulingo"
        Assert-Phase ($default.StateDir -eq "$base\state" -and $default.EdgeProfileDir -eq "$base\profile") 'standard paths'
    }finally{$env:YAKULINGO_V0_DATA_ROOT=$root}
    $anchor=New-YakuBridgeAnchor -Transport mock
    Assert-Phase ($anchor.StateDir -eq "$root\bridge\state" -and $anchor.EdgeProfileDir -eq "$root\bridge\profile") 'sandbox paths'
    foreach($paths in @(@{StateDir=$root},@{EdgeProfileDir=$root},@{StateDir=$root;EdgeProfileDir=$root})){
        $code=$null
        try{$null=New-YakuBridgeAnchor -Transport mock @paths}catch{$code=$_.Exception.Message}
        Assert-Phase ($code -ceq 'invalid_client_paths') 'invalid paths accepted'
    }
    $expected=@{idle='preparing';connecting='preparing';warming='preparing';ready='ready';signin_required='signin_required';error='unavailable';closed='unavailable'}
    foreach($phase in $expected.Keys){
        $anchor.Phase=$phase
        $anchor.Code=if($phase -eq 'error'){'untrusted_origin'}elseif($phase -eq 'signin_required'){'signin_required'}
        $view=Get-YakuBridgeStatus $anchor
        Assert-Phase ($view.state -ceq $expected[$phase] -and $null -eq $view.code) "status $phase"
    }
}
