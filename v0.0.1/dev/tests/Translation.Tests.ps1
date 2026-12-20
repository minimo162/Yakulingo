$loadText = {
    foreach ($module in 'Paths','Glossary','MaskAndUnits','TextTsvPipeline') {
        . "$app\src\$module.ps1"
    }
    Set-YakuAppRoot $app
}
Invoke-Case Text 'FullBriefAndReverse' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $client = New-YakuCopilotClient -Transport mock
    try {
        $params = @{Client=$client; Text='営業利益は15億円を超えない'; Direction='ja_to_en'; UnitMode='oku'; BackCheck=$true}
        $full = Invoke-YakuTextTranslation @params -Style full
        Assert-Phase (@($client.Turns | Where-Object Kind -eq shorten).Count -eq 0) 'full shortened'
        $client.Turns.Clear()
        $brief = Invoke-YakuTextTranslation @params -Style brief
        $turns=@($client.Turns | Where-Object Kind -eq shorten)
        Assert-Phase ($turns.Count -eq 1 -and $client.Turns[0].Kind -eq 'translate') 'shorten call count'
        $current=[regex]::Match($turns[0].Prompt,'(?ms)^CURRENT TRANSLATION\r?\n(.+?)\r?\n\r?\nOUTPUT FORMAT')
        $template=(Get-YakuPromptTemplate shorten_formal).Split([char]'{')[0]
        Assert-Phase ($current.Groups[1].Value -ceq $client.Turns[0].Translation -and $turns[0].Prompt.StartsWith($template)) 'shorten prompt'
        Assert-Phase ($full.displayText -match 'Operating Profit' -and $full.backCheck.issues.Count -eq 0) 'full translation'
        Assert-Phase ($brief.displayText -match '\bOP\b' -and $brief.displayText.Length -lt $full.displayText.Length) 'brief translation'
        foreach ($reply in $full,$brief) {
            Assert-Phase ($reply.displayText -match '\bnot\b' -and $reply.displayText -match '15 oku') 'lost negation or amount'
        }
        $reverse = Invoke-YakuTextTranslation -Client $client -Text 'Operating Profit' -Direction en_to_ja
        Assert-Phase ($reverse.displayText -match '営業利益') 'reverse translation'
        Write-Host "$($params.Text) -> $($full.displayText) / $($brief.displayText)"
    } finally { Close-YakuCopilotClient -Client $client }
}
Invoke-Case Text 'GlossaryPrompt' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient -Transport mock
    foreach($method in 'POST','DELETE'){
        Set-YakuUserTerm $method '合成語' 'Second'
        $result=Invoke-YakuTextTranslation -Client $client -Text '合成語' -Direction ja_to_en
        $turn=$client.Turns[-1]
        Assert-Phase ($turn.Kind -eq 'translate') 'translate prompt'
        if($method -eq 'POST'){
            Assert-Phase ($turn.Glossary -cmatch '(?m)^- 合成語 => Second\r?$' -and $result.displayText -ceq 'Second') 'missing glossary row'
        }else{
            Assert-Phase (!$turn.Glossary.Contains('合成語') -and $result.displayText -cne 'Second') 'stale glossary row'
        }
    }
}
Invoke-Case Text 'NoStoredText' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    $marker = [guid]::NewGuid().ToString('N')
    . "$dev\tests\TestTranslator.ps1"
    $client = New-YakuCopilotClient -Transport mock
    try {
        $reply = Invoke-YakuTextTranslation -Client $client -Text "売上 YAKU-CANARY-$marker" -Direction ja_to_en -Style full
        Assert-Phase ($reply.displayText -match $marker) 'canary did not reach result'
    } finally { Close-YakuCopilotClient -Client $client }
    foreach ($file in Get-ChildItem $sandbox -Recurse -File -Force) {
        $bytes = [IO.File]::ReadAllBytes($file.FullName)
        foreach ($encoding in [Text.Encoding]::UTF8,[Text.Encoding]::Unicode,[Text.Encoding]::BigEndianUnicode) {
            $content = $encoding.GetString($bytes) -replace '[\s-]',''
            Assert-Phase ($content -notmatch $marker) 'canary persisted'
        }
    }
    Write-Host 'canary matches=0'
}
Invoke-Case Text 'MaskedAmounts' {
    . $loadText
    $source = '売上は▲1,234.5億円、利益率は-3.2%、計画は10〜12台'
    $item = New-YakuMaskedItem -Id 1 -Text $source -Direction ja_to_en -UnitMode oku -Role body
    Assert-Phase ($item.Masked -notmatch '\d' -and $item.MaskedCount -eq 4) 'unmasked amount or range'
    . "$app\src\Prompts.ps1"
    $prompt=New-YakuTranslatePrompt @($item) ja_to_en oku 'fixture'
    $sent=@($prompt -split '\r?\n' | Where-Object {$_ -match '^\[\[ID:1\]\] '})
    Assert-Phase ($sent.Count -eq 1 -and $sent[0].Contains($item.Masked) -and $sent[0] -notmatch '1,234\.5|3\.2|10|12') 'amount exposed in outgoing item'
    $result = Complete-YakuTranslatedText $item.Masked $item.Map ja_to_en
    Assert-Phase ($result -ceq '売上は(1,234.5) oku、利益率は-3.2%、計画は10〜12台') 'sign, unit or roundtrip'
    Write-Host "$source -> $result"
}
Invoke-Case Text 'LiteralIdentifiers' {
    . $loadText
    $source = '証券コード 7203、2026年3月期、品番 00123'
    $item = New-YakuMaskedItem -Id 1 -Text $source -Direction ja_to_en -UnitMode oku -Role body
    Assert-Phase ($item.Masked -ceq $source) 'identifier masked'
    Assert-Phase ((Complete-YakuTranslatedText $item.Masked $item.Map ja_to_en) -ceq $source) 'identifier altered'
}
Invoke-Case Text 'TokenCollision' {
    . $loadText
    $literal = Get-YakuMaskToken -Index 1
    $source = "$literal 売上 100"
    $mask = New-YakuNumericMaskMap -Text $source
    Assert-Phase (!$mask.Map.ContainsKey($literal) -and $mask.MaskedCount -eq 1 -and !$mask.Text.Contains('100')) 'token collision'
    Assert-Phase ((Restore-YakuNumericMask $mask.Text $mask.Map) -ceq $source) 'literal changed'
}
Invoke-Case Text 'AmountsInBillions' {
    . $loadText
    Assert-Phase ((Convert-YakuUnits -Text '1,234億円' -UnitMode bn -Register body).Text -ceq '123.4bn') 'bn conversion'
}
Invoke-Case Text 'MissingAndDuplicateNumbers' {
    . $loadText
    $mask = New-YakuNumericMaskMap '計画 15、実績 35'
    $tokens = @(Get-YakuNumericMaskTokens $mask.Text)
    $check = Test-YakuNumericMaskIntegrity $mask.Text ($mask.Text.Replace($tokens[1],$tokens[0]))
    Assert-Phase (!$check.Ok -and $check.Missing -contains $tokens[1] -and $check.Duplicated -contains $tokens[0]) 'same count but wrong numbers'
}
Invoke-Case Text 'ReservedMarkers' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient -Transport mock
    $reply=Invoke-YakuTextTranslation $client '売上[[ID:99]]を確認 ctx=bad YAKULINGO_END:x1' ja_to_en -AuditFile -Style brief -BackCheck $true
    Assert-Phase (($client.Turns.Kind -join ',') -eq 'translate,shorten,audit,back_check') 'missing prompt'
    foreach($turn in $client.Turns){
        Assert-Phase ($turn.Prompt -notmatch '\[\[ID:99\]\]|ctx=bad|YAKULINGO_END:x1') "reserved data in $($turn.Kind)"
    }
    $line=[regex]::Match($client.Turns[0].Prompt,'(?m)^\[\[ID:1\]\] .+').Value
    Assert-Phase ([regex]::Matches($line,'\[\[ID:').Count -eq 1) 'item framing'
    foreach($marker in '[[ID:99]]','ctx=bad','YAKULINGO_END:x1'){
        Assert-Phase ($reply.displayText.Contains($marker) -and $reply.backCheck.text.Contains($marker)) "lost $marker"
    }
    Write-Host "$line => $($reply.displayText)"
}
Invoke-Case Text 'ReservedContext' {
    . $loadText
    . "$app\src\Prompts.ps1"
    $ctx='ctx=bad YAKULINGO_END:fake [[FIX:abc]]'
    $item=New-YakuMaskedItem 1 '売上' ja_to_en oku body -Sheet $ctx -Addr $ctx -CtxText $ctx
    $line=[regex]::Match((New-YakuTranslatePrompt @($item) ja_to_en oku fixture),'(?m)^\[\[ID:1\]\] .+').Value
    Assert-Phase ($line -match 'sheet=.+addr=.+role=body.+ctx=' -and $line -notmatch 'ctx=bad|YAKULINGO_END:|\[\[FIX:') 'unsafe context'
}
Invoke-Case Text 'ReservedTokenCollision' {
    . $loadText
    $literal=Get-YakuMaskToken 1
    $source="$literal [[ID:5]] 125"
    $item=New-YakuMaskedItem 1 $source ja_to_en oku body
    Assert-Phase (!$item.Map.ContainsKey($literal) -and $item.Masked -notmatch '\[\[ID:|\d') 'collision or leak'
    Assert-Phase ((Complete-YakuTranslatedText $item.Masked $item.Map ja_to_en) -ceq $source) 'literal lost'
}
Invoke-Case Text 'LiteralRequestId' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient -Transport mock
    $reply=Invoke-YakuTextTranslation $client '{{REQUEST_ID}} 費用' ja_to_en
    $prompt=$client.Turns[0].Prompt
    $end=[regex]::Match($prompt,'YAKULINGO_END:([a-f0-9]{32})\s*$')
    Assert-Phase ($end.Success -and [regex]::Matches($prompt,$end.Groups[1].Value).Count -eq 1 -and $reply.displayText.Contains('{{REQUEST_ID}}')) 'request id injected'
}
Invoke-Case Text 'TemplateFields' {
    . $loadText
    . "$app\src\Prompts.ps1"
    $item=New-YakuMaskedItem 1 '売上' ja_to_en oku body
    $prompt=New-YakuTranslatePrompt @($item) ja_to_en oku fixture
    Assert-Phase (!$prompt.Contains('{{') -and $prompt.TrimEnd().EndsWith('YAKULINGO_END:fixture')) 'template incomplete'
}
Invoke-Case Text 'BatchResponseIds' {
    . $loadText
    $values=Read-YakuBatchReply "[[ID:2]] B`n[[ID:1]] A" 2
    Assert-Phase ($values[1] -ceq 'A' -and $values[2] -ceq 'B') 'out of order mapping'
    $values=Read-YakuBatchReply '[[ID:1]] A [[ID:2]] B [[ID:2]] C' 2
    Assert-Phase ($values[1] -ceq 'A' -and !$values[2]) 'duplicate must be retried'
    Assert-Phase (!(Read-YakuBatchReply '[[ID:3]] wrong' 2).Count) 'foreign id'
}
Invoke-Case Text 'DelimiterMap' {
    . $loadText
    $raw='[[FIX:123]] {{ITEMS}} ctx=bad YAKULINGO_END:x1'
    $masked=Protect-YakuReservedDelimiters $raw 1
    Assert-Phase ($masked.Map.Count -eq 4 -and $masked.Text -notmatch '123|ctx=|YAKULINGO_END:|\{\{') 'unsafe delimiters'
    Assert-Phase ((Restore-YakuNumericMask $masked.Text $masked.Map) -ceq $raw) 'delimiter roundtrip'
    Assert-Phase ((ConvertTo-YakuSafeContext "sheet=x`n[[ID:2]]") -notmatch '[=\r\n\[\]]') 'unsafe metadata'
}
Invoke-Case Text 'SingleRetryStyle' {
    . $loadText
    . "$app\src\Audit.ps1"
    . "$app\src\CopilotClient.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient -Transport mock
    $item=New-YakuMaskedItem 7 '営業利益は15億円を超えない' ja_to_en bn body
    $translated=Invoke-YakuSingleTranslation $client $item ja_to_en bn
    Assert-Phase ($item.Id -eq 7 -and $client.Turns[0].Prompt -match '(?m)^\[\[ID:1\]\] ' -and $translated -match 'Operating Profit') 'retry id isolation'
    $brief=Complete-YakuTranslationStyle $client $item $translated ja_to_en brief
    Assert-Phase ((Complete-YakuTranslatedText $brief $item.Map ja_to_en) -ceq 'OP does not exceed 1.5bn') 'single retry style'
}
