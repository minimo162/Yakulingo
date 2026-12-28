function Invoke-MockTurn([string]$Scenario,[string[]]$Models,[string]$Prompt) {
    . "$app\src\CopilotClient.ps1"
    $env:COPILOT_BRIDGE_MOCK_SCENARIO = $Scenario
    $marker = 'YAKULINGO_END:TEST'
    $env:COPILOT_BRIDGE_MOCK_REPLY = "OK$([Environment]::NewLine)$marker"
    $client = New-YakuCopilotClient -Transport mock -StateDir "$sandbox\bridge\state" -EdgeProfileDir "$sandbox\bridge\profile"
    try {
        Register-TestProcess $client.Connection.pid
        $request = @{
            prompt="$Prompt$([Environment]::NewLine)$marker"
            modelCandidates=$Models
            fallbackOnLimit=$true
            completion=@{endMarker=$marker}
        }
        Invoke-YakuCopilotTurn -Client $client -Request $request
    } finally {
        Close-YakuCopilotClient -Client $client
    }
}
Invoke-Case Bridge 'AllModelsLimited' {
    # 本番の順番は最後が必ず自動なので、全滅はテスト専用の順番で作る。
    $env:COPILOT_BRIDGE_MODEL_POLICY = 'app'
    $result = Invoke-MockTurn model-limit @('Limited') 'テスト'
    Assert-Phase ($result.status -ceq 'model_limit') 'limit classification'
}
Invoke-Case Bridge 'SonnetThenAuto' {
    $env:COPILOT_BRIDGE_MODEL_POLICY = 'app'
    $first = Invoke-MockTurn model-family @('Sonnet 5.5','Auto') 'テスト'
    Assert-Phase ($first.status -eq 'succeeded' -and $first.modelUsed -ceq 'Sonnet 5.5') 'explicit model order'
    $env:COPILOT_BRIDGE_MOCK_LIMITED = 'Sonnet 5.5'
    $result = Invoke-MockTurn model-family @('Sonnet 5.5','Auto') 'テスト'
    Assert-Phase ($result.status -eq 'succeeded' -and $result.modelUsed -ceq 'Auto') 'fallback model'
}
Invoke-Case Bridge 'LimitInReply' {
    $message = '月間の上限に達しました'
    $result = Invoke-MockTurn echo-input @('Auto') $message
    Assert-Phase ($result.status -eq 'succeeded' -and $result.replyText -ceq $message) 'reply misclassified'
}
foreach ($flag in 'endMarkerMatched','truncated','refused','missing') {
    Invoke-Case Bridge "Incomplete-$flag" {
        . "$app\src\CopilotClient.ps1"
        $info = @{endMarkerMatched=$true; truncated=$false; refused=$false; finishReason='stop'}
        if($flag -eq 'missing'){$info.Remove('truncated')}else{$info[$flag] = !$info[$flag]}
        $record = [pscustomobject]@{status='succeeded';replyText='partial';completionInfo=[pscustomobject]$info;modelUsed='Auto'}
        $outcome = ConvertTo-YakuCopilotOutcome -Record $record
        Assert-Phase ($outcome.status -eq 'failed') 'incomplete success accepted'
    }
}
Invoke-Case Bridge 'InputFailedDetail' {
    $result=Invoke-MockTurn input-detail @('Auto') 'synthetic'
    Assert-Phase ($result.status -ceq 'failed' -and $result.code -ceq 'input_failed') 'input failure classification'
    Assert-Phase ($result.detail.subreason -ceq 'focus_not_editor' -and $result.detail.stage -ceq 'focus') 'missing input diagnostics'
    Assert-Phase (!$result.detail.PSObject.Properties['text'] -and !$result.detail.PSObject.Properties['note']) 'private input leaked'
}
