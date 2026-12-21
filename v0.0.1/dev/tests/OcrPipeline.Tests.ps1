function Invoke-OcrPipelineCase($Name,[scriptblock]$Check){
    Invoke-Case OcrPipeline $Name {
        foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','CopilotClient','ScreenCapture','OcrPipeline'){
            . "$app\src\$module.ps1"
        }
        & $Check
    }
}
Invoke-OcrPipelineCase 'InlineHeading' {
    $source='売上は▲12.5%で目標に達しなかった [[TRANSLATION]] 表記'
    $target='Sales were (12.5)% and did not meet the target'
    $pair=Read-YakuOcrResult "[[SOURCE]]`n$source`n[[TRANSLATION]]`n$target"
    Assert-Phase ($pair.source -ceq $source -and $pair.translation -ceq $target) 'inline heading split'
}
Invoke-OcrPipelineCase 'InvalidHeadings' {
    foreach($bad in $ocrInvalidReplies){
        $code=$null
        try{$null=Read-YakuOcrResult $bad}catch{$code=$_.Exception.GetBaseException().Message}
        Assert-Phase ($code -ceq 'invalid_ocr_output') 'missing, blank, duplicated or decorated heading accepted'
    }
}
Invoke-OcrPipelineCase 'FencedOutput' {
    $code=$null
    try{$null=Read-YakuOcrResult (('```','[[SOURCE]]','A','[[TRANSLATION]]','B','```') -join "`n")}
    catch{$code=$_.Exception.GetBaseException().Message}
    Assert-Phase ($code -ceq 'invalid_ocr_output') 'code fence accepted'
}
Invoke-OcrPipelineCase 'PromptOptions' {
    foreach($direction in 'ja_to_en','en_to_ja'){
        foreach($style in 'brief','full'){
            foreach($unit in 'bn','oku'){
                $id=[guid]::NewGuid().ToString('N')
                $prompt=New-YakuOcrPrompt -Direction $direction -Style $style -UnitMode $unit -RequestId $id
                $effective=if($direction -eq 'en_to_ja'){'full'}else{$style}
                foreach($value in $direction,$effective,$unit,'[[SOURCE]]','[[TRANSLATION]]',"YAKULINGO_END:$id"){
                    Assert-Phase ($prompt.Contains($value)) "prompt missing $value"
                }
                Assert-Phase ($prompt -notmatch '\{\{|⟦#ABC⟧' -and $prompt -match '(?is)(画像.*指示.*(無視|従わ)|(?:ignore|never follow|do not follow).*instructions?.*image)') 'unresolved or unsafe image instruction'
            }
        }
    }
}
Invoke-OcrPipelineCase 'Warnings' {
    foreach($sample in @(
        @('売上は150億円','Sales 15bn','ja_to_en','bn',''),
        @('売上 -12.5%','Sales 12.5%','ja_to_en','oku','numbers'),
        @('売上 12 12','Sales 12','ja_to_en','oku','numbers'),
        @('Sales 12','売上 13','en_to_ja','oku','numbers'),
        @('目標に達しなかった','Met target','ja_to_en','oku','negation'),
        @('Not approved','承認済み','en_to_ja','oku','negation')
    )){
        $warnings=Get-YakuOcrWarnings -Source $sample[0] -Translation $sample[1] -Direction $sample[2] -UnitMode $sample[3]
        Assert-Phase (($warnings -join ',') -ceq $sample[4]) "warnings for $($sample[0])"
    }
}
foreach($existing in $false,$true){
    $scenario=if($existing){'SCN-U1-N1'}else{'SCN-U1-P1'}
    Invoke-Case OcrPipeline $scenario {
        $id=[guid]::NewGuid().ToString('N')
        $folder="$env:YAKULINGO_V0_DATA_ROOT\tmp\ocr\$id"
        $turns="$sandbox\ocr-turns.txt"
        if($existing){
            [void][IO.Directory]::CreateDirectory($folder)
            [IO.File]::WriteAllText("$folder\keep",'untouched')
        }
        $command={
            $ErrorActionPreference='Stop'
            $ProgressPreference='SilentlyContinue'
            $state=@{id=$env:TEST_JOB_ID;cancel=$false;client=$null}
            $request=$env:TEST_OCR_BODY | ConvertFrom-Json
            $request.image=[Convert]::FromBase64String($request.image)
            if('YakuV0.ScreenCapture' -as [type]){throw 'capture already loaded'}
            try{
                $result=& $env:TEST_WORKER $state $request mock ocr @($env:TEST_TRANSLATOR)
                $status=$result.status
            }catch{$status=$_.Exception.GetBaseException().Message}
            @{status=$status;captureLoaded=[bool]('YakuV0.ScreenCapture' -as [type])} | ConvertTo-Json -Compress
        }
        $encoded=[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command.ToString()))
        $info=[Diagnostics.ProcessStartInfo]::new("$PSHOME\powershell.exe","-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand $encoded")
        $info.UseShellExecute=$false
        $info.CreateNoWindow=$true
        $info.RedirectStandardOutput=$true
        $info.EnvironmentVariables['TEST_JOB_ID']=$id
        $info.EnvironmentVariables['TEST_OCR_BODY']=New-OcrRequest | ConvertTo-Json -Compress
        $info.EnvironmentVariables['TEST_WORKER']="$app\src\TranslationWorker.ps1"
        $info.EnvironmentVariables['TEST_TRANSLATOR']="$dev\tests\TestTranslator.ps1"
        $info.EnvironmentVariables['COPILOT_BRIDGE_MOCK_REPLY']=("[[SOURCE]]",$ocrSource,"[[TRANSLATION]]",$ocrTarget) -join [Environment]::NewLine
        $child=[Diagnostics.Process]::Start($info)
        try{
            Register-TestProcess $child.Id
            $output=$child.StandardOutput.ReadToEndAsync()
            Assert-Phase ($child.WaitForExit(15000) -and $child.ExitCode -eq 0) 'isolated worker failed'
            $reply=$output.Result | ConvertFrom-Json
        }finally{
            if(!$child.HasExited){$child.Kill();$child.WaitForExit()}
            $child.Dispose()
        }
        Assert-Phase (!$reply.captureLoaded) 'worker loaded capture'
        if($existing){
            Assert-Phase ($reply.status -ceq 'invalid_path') "collision: $($reply.status)"
            Assert-Phase ([IO.File]::ReadAllText("$folder\keep") -ceq 'untouched' -and
                @(Get-ChildItem -LiteralPath $folder -Force).Count -eq 1 -and ![IO.File]::Exists($turns)) 'collision changed files or sent image'
        }else{
            Assert-Phase ($reply.status -ceq 'succeeded') "worker: $($reply.status)"
            $ids=[IO.File]::ReadAllLines($turns)
            Assert-Phase ($ids.Count -eq 1 -and $ids[0] -cmatch '^[a-f0-9]{32}$') 'expected one OCR turn'
            Assert-NoOcrTemp
        }
    }
}
Invoke-OcrPipelineCase 'ExistingDirectory' {
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient -Transport mock
    $state=@{id=[guid]::NewGuid().ToString('N');cancel=$false;client=$client}
    $body=[pscustomobject](New-OcrRequest)
    Assert-YakuOcrJob $body
    $dir=[IO.Directory]::CreateDirectory("$env:YAKULINGO_V0_DATA_ROOT\tmp\ocr\$($state.id)").FullName
    [IO.File]::WriteAllText("$dir\keep",'untouched')
    $code=$null
    try{$null=Invoke-YakuOcrTranslation $state $client $body}catch{$code=$_.Exception.GetBaseException().Message}
    Assert-Phase ($code -ceq 'invalid_path' -and [IO.File]::ReadAllText("$dir\keep") -ceq 'untouched' -and
        @(Get-ChildItem $dir -Force).Count -eq 1 -and !(Test-Path "$sandbox\ocr-turns.txt")) 'existing directory reused or removed'
}
foreach($mode in 'Complete','MissingEnd'){
    Invoke-OcrPipelineCase "Bridge-$mode" {
        $id=[guid]::NewGuid().ToString('N')
        $prompt=New-YakuOcrPrompt -Direction ja_to_en -UnitMode oku -Style full -RequestId $id
        $path="$sandbox\synthetic.png"
        [IO.File]::WriteAllBytes($path,[Convert]::FromBase64String((New-OcrImage)))
        $env:COPILOT_BRIDGE_MOCK_REPLY="[[SOURCE]]`n$ocrSource`n[[TRANSLATION]]`n$ocrTarget"
        if($mode -eq 'Complete'){$env:COPILOT_BRIDGE_MOCK_REPLY+="`nYAKULINGO_END:$id"}
        $client=New-YakuCopilotClient -Transport mock -StateDir "$sandbox\state" -EdgeProfileDir "$sandbox\profile"
        try{
            Register-TestProcess $client.Connection.pid
            if($mode -eq 'Complete'){
                $reply=Invoke-YakuTranslatorTurn $client $prompt $id -Attachments @($path)
                Assert-OcrPair (Read-YakuOcrResult $reply)
                $rejected=$false
                try{$null=Invoke-YakuTranslatorTurn $client $prompt $id -Attachments @("$sandbox\missing.png")}
                catch{$rejected=$_.Exception.Data['BridgeErrorCode'] -eq 'invalid_files'}
                Assert-Phase $rejected 'missing attachment accepted'
            }else{
                $r=Invoke-YakuCopilotTurn $client @{prompt=$prompt;attachments=@($path);modelCandidates=@('Auto');fallbackOnLimit=$true
                    completion=@{endMarker="YAKULINGO_END:$id";timeouts=@{incompleteStopSec=2}}}
                Assert-Phase ($r.status -eq 'failed' -and $r.code -eq 'truncated') 'missing marker'
            }
        }finally{Close-YakuCopilotClient $client}
    }
}
