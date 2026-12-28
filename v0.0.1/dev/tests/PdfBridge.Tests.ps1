. "$PSScriptRoot\BridgeCancellation.ps1"
function New-TestPng {
    $path="$sandbox\synthetic.png"
    [IO.File]::WriteAllBytes($path,[Convert]::FromBase64String((New-PdfImagePage 1).image))
    $path
}
Invoke-Case PdfBridge 'PngDelayCancel' {
    Test-BridgeCancellation (New-TestPng)
}
Invoke-Case PdfBridge 'AttachmentTurn' {
    . "$app\src\CopilotClient.ps1"
    $env:COPILOT_BRIDGE_MOCK_REPLY="[[PAGE:1]]`n[[P:1]] Sales 12`nYAKULINGO_END:TEST"
    $client=New-YakuCopilotClient -Transport mock -StateDir "$sandbox\state" -EdgeProfileDir "$sandbox\profile"
    try{
        Register-TestProcess $client.Connection.pid
        $prompt="[[PAGE:1]]`nYAKULINGO_END:TEST"
        $reply=Invoke-YakuTranslatorTurn $client $prompt TEST -Attachments @((New-TestPng))
        Assert-Phase ($reply.Trim() -ceq "[[PAGE:1]]`n[[P:1]] Sales 12") 'attachment response'
        $rejected=$false
        try{$null=Invoke-YakuTranslatorTurn $client $prompt TEST -Attachments @("$sandbox\missing.png")}
        catch{$rejected=$_.Exception.Data['BridgeErrorCode'] -eq 'invalid_files'}
        Assert-Phase $rejected 'attachment not passed to bridge'
    }finally{Close-YakuCopilotClient $client}
}
Invoke-Case PdfBridge 'MissingEndMarker' {
    . "$app\src\CopilotClient.ps1"
    $env:COPILOT_BRIDGE_MOCK_REPLY='[[PAGE:1]]'
    $client=New-YakuCopilotClient -Transport mock -StateDir "$sandbox\state" -EdgeProfileDir "$sandbox\profile"
    try{
        Register-TestProcess $client.Connection.pid
        $request=@{prompt='OCR YAKULINGO_END:TEST';attachments=@((New-TestPng));modelCandidates=@('Auto');fallbackOnLimit=$true
            completion=@{endMarker='YAKULINGO_END:TEST';timeouts=@{incompleteStopSec=2}}}
        $result=Invoke-YakuCopilotTurn $client $request
        Assert-Phase ($result.status -eq 'failed' -and $result.code -eq 'truncated') "missing marker $($result.status) $($result.code)"
    }finally{Close-YakuCopilotClient $client}
}
Invoke-Case PdfBridge 'StartupCleanup' {
    $dir=[IO.Directory]::CreateDirectory("$env:YAKULINGO_V0_DATA_ROOT\tmp\pdf\x")
    Copy-Item (New-TestPng) "$($dir.FullName)\page-001.png"
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {Assert-NoPdfTemp}
}
Invoke-Case PdfBridge 'LimitCleanup' {
    $env:COPILOT_BRIDGE_MOCK_SCENARIO='model-family'
    $env:COPILOT_BRIDGE_MOCK_LIMITED='Sonnet 5.5,Auto'
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $route=Start-PdfTestJob (New-PdfRequest @((New-PdfImagePage 1)))
        Assert-Phase ((Wait-PdfJob $route).status -eq 'model_limit') 'wrong limit classification'
        Assert-NoPdfTemp
    }
}
Invoke-Case PdfBridge 'CancelDuringNewChat' {
    $env:COPILOT_BRIDGE_MOCK_NEWCHAT_MS='20000'
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $route=Start-PdfTestJob (New-PdfRequest @(1..6|ForEach-Object {New-PdfImagePage $_}))
        $events="$env:YAKULINGO_V0_DATA_ROOT\bridge\state\mock-events.jsonl"
        $watch=[Diagnostics.Stopwatch]::StartNew()
        # A warm-up event can precede the job. Wait for the job's own complete record.
        while($true){
            $started=$false
            if(Test-Path $events){
                foreach($line in Get-Content $events -Encoding UTF8){
                    try{$event=$line|ConvertFrom-Json -ErrorAction Stop}catch{continue}
                    if($event.op -eq 'newChat' -and $event.PSObject.Properties['jobId'] -and $event.jobId){$started=$true;break}
                }
            }
            if($started){break}
            if($watch.Elapsed.TotalSeconds -gt 15){throw 'no bridge newChat'}
            Start-Sleep -Milliseconds 80
        }
        Register-TestProcess $proc.Id
        Assert-Phase (@(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp\pdf" -File -Recurse -Filter *.png).Count -eq 1) 'no active PNG'
        $watch.Restart()
        Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel rejected'
        $result=Wait-PdfJob $route
        Assert-Phase ($result.status -eq 'cancelled' -and $watch.Elapsed.TotalSeconds -lt 12) 'bridge not cancelled'
        $records=@(Get-Content $events -Encoding UTF8 | ForEach-Object {$_|ConvertFrom-Json})
        $chats=@($records|Where-Object {$_.op -eq 'newChat' -and $_.jobId})
        $submits=@($records|Where-Object op -eq submit)
        Write-Host "events=$($records.op -join ',') jobChats=$($chats.Count) submits=$($submits.Count)"
        Assert-Phase ($chats.Count -eq 1 -and !$submits.Count) 'continued after stop'
        Assert-NoPdfTemp
    }
}
