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
Invoke-OcrPipelineCase 'RowBoxes' {
    $null=[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
    $available=@([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages).Count -gt 0
    $bitmap=[Drawing.Bitmap]::new(640,200)
    $graphics=[Drawing.Graphics]::FromImage($bitmap)
    $font=[Drawing.Font]::new('Meiryo',18)
    $stream=[IO.MemoryStream]::new()
    try{
        $graphics.Clear([Drawing.Color]::White)
        $texts='Net sales 1200','Operating profit 350','Total assets 4800'
        foreach($i in 0..2){$graphics.DrawString($texts[$i],$font,[Drawing.Brushes]::Black,20,10+60*$i)}
        $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
        $rows=@(Receive-YakuOcrRows (Start-YakuOcrRows $stream.ToArray()))
    }finally{$stream.Dispose();$font.Dispose();$graphics.Dispose();$bitmap.Dispose()}
    # 文字認識の無い PC では位置だけを空にし、読み取りと翻訳は続ける。
    Assert-Phase ($rows.Count -eq $(if($available){3}else{0})) "rows $($rows.Count)"
    for($i=0;$i -lt $rows.Count;$i++){
        $row=$rows[$i]
        Assert-Phase ($row.X -ge 0 -and $row.Y -ge 0 -and $row.X+$row.W -le 640 -and $row.Y+$row.H -le 200) 'row outside the image'
        Assert-Phase ($row.Y -ge 10+60*$i -and $row.Y+$row.H -le 60+60*$i -and $row.X -lt 40 -and $row.W -gt 120) "row $i misplaced"
        Assert-Phase ($row.Text.Replace(' ','').Contains(($texts[$i] -split ' ')[-1])) "row $i text"
    }
    foreach($damaged in [byte[]](1,2,3),[byte[]]@()){
        Assert-Phase (!@(Receive-YakuOcrRows (Start-YakuOcrRows $damaged)).Count) 'unreadable image returned rows'
    }
}
Invoke-OcrPipelineCase 'OverlayPlacement' {
    function New-Row([int]$X,[int]$Y,[int]$W,[int]$H,[string]$Text){
        $row=New-Object YakuV0.OcrRow
        $row.X=$X;$row.Y=$Y;$row.W=$W;$row.H=$H;$row.Text=$Text
        $row
    }
    function Assert-Placement($Name,$Rows,$Source,$Translation,$Expected){
        # Expected は枠ごとの「x,y,w,h,原文の行数,訳文の行数」
        $overlays=@(Get-YakuOcrOverlays $Rows $Source $Translation)
        $actual=@($overlays | ForEach-Object {'{0},{1},{2},{3},{4},{5}' -f $_.x,$_.y,$_.w,$_.h,@($_.source -split "`n").Count,@($_.translation -split "`n").Count})
        Assert-Phase (($actual -join ' ') -ceq ($Expected -join ' ')) "$Name`: $($actual -join ' ')"
        foreach($pair in @('source',$Source),@('translation',$Translation)){
            $shown=@($overlays | ForEach-Object {$_[$pair[0]]}) -join "`n"
            Assert-Phase ($shown -ceq (@($pair[1] -split "`n" | Where-Object {$_.Trim()}) -join "`n")) "$Name lost $($pair[0]) text"
        }
    }
    $null=Get-YakuOcrReader
    # 折り返した 2 行は 1 つの枠に、ほかは行ごとに置く。
    $page=@(
        (New-Row 20 14 340 30 '2026年度第3四半期決算概要')
        (New-Row 20 70 380 18 '・売上高は1,200億円で、前年同期比12%増加しました。')
        (New-Row 20 100 360 18 '・営業利益は▲35億円で、目標に達しませんでした。')
        (New-Row 20 150 500 18 '当社は、2026年度の設備投資を見直し、国内の生産拠点を集約すると発表し')
        (New-Row 24 174 330 18 'ました。詳細は、来月の説明会でお知らせします。')
    )
    $source="2026年度 第3四半期 決算概要`n・売上高は1,200億円で、前年同期比12%増加しました。`n・営業利益は▲35億円で、目標に達しませんでした。`n`n当社は、2026年度の設備投資を見直し、国内の生産拠点を集約すると発表し`nました。詳細は、来月の説明会でお知らせします。"
    $target="FY2026 Q3 Financial Summary`n・Net sales were 1,200 oku, up 12% year on year.`n・Operating profit was (35) oku and did not reach the target.`n`nThe Company announced that it will review its FY2026 capital expenditure and consolidate its domestic production sites. Details will be provided at next month's briefing."
    Assert-Placement 'wrapped' $page $source $target '20,14,340,30,1,1','20,70,380,18,1,1','20,100,360,18,1,1','20,150,500,42,2,1'
    # 表の 1 行は、離れたセルをまとめて 1 つの枠にする。
    $table=@(
        (New-Row 20 10 50 20 '項目');(New-Row 220 10 50 20 '当期');(New-Row 360 10 50 20 '前期')
        (New-Row 20 50 60 20 '売上高');(New-Row 220 50 50 20 '1,200');(New-Row 360 50 50 20 '1,100')
        (New-Row 20 90 70 20 '営業利益');(New-Row 220 90 40 20 '▲35');(New-Row 360 90 30 20 '40')
    )
    Assert-Placement 'table' $table "項目 当期 前期`n売上高 1,200 1,100`n営業利益 ▲35 40" "Item Current Prior`nNet sales 1,200 1,100`nOperating profit (35) 40" '20,10,390,20,1,1','20,50,390,20,1,1','20,90,370,20,1,1'
    # 位置の分からない行の訳は、直前の枠に続けて残す。
    Assert-Placement 'missing row' $page[0..2] "$source`n社外秘" "$target`nConfidential" '20,14,340,30,1,1','20,70,380,18,1,1','20,100,360,18,4,3'
    # 読み取った文字と合わないときは、文字のある範囲全体を 1 つの枠にする。
    Assert-Placement 'unrelated' $page "ABCDEFG`nHIJKLMN" "OPQRSTU`nVWXYZ`n" '20,14,500,178,2,2'
    Assert-Phase (!@(Get-YakuOcrOverlays @() $source $target).Count) 'overlay without rows'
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
