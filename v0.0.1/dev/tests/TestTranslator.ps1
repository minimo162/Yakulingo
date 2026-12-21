function New-YakuCopilotClient {
    param([Parameter(Mandatory)][ValidateSet('mock')]$Transport,$Anchor)
    [hashtable]::Synchronized(@{Transport=$Transport;Connection=$null;Cancel=$false;Progress=$null;Anchor=$Anchor;Step=$null;Preview=$null;Turns=[Collections.Generic.List[object]]::new()})
}
function Start-YakuBridgeWarmup($Anchor,[int]$TimeoutSec=60,[switch]$Async){
    $Anchor.Phase=if($env:YAKU_BRIDGE_SCENARIO){$env:YAKU_BRIDGE_SCENARIO}else{'ready'}
    $Anchor.Code=$null
}
function Close-YakuBridgeAnchor($Anchor,[int]$TimeoutMs=7000){
    $Anchor.Closing=$true
    $Anchor.Phase='closed'
    $Anchor.Code=$null
}
function Invoke-YakuSignin($Client){
    if($Client.Anchor){$Client.Anchor.Phase='ready'}
}
function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
    if($Client.Cancel){throw 'cancelled'}
    if($Client.Anchor -and $Client.Anchor.Phase -eq 'signin_required'){throw 'signin_required'}
    if(!$Prompt.Contains("YAKULINGO_END:$RequestId")){throw 'missing end marker'}
    if($Attachments.Count -and $Prompt.Contains('[[SOURCE]]') -and $Prompt.Contains('[[TRANSLATION]]')){
        $root=[IO.Path]::GetFullPath("$env:YAKULINGO_V0_DATA_ROOT\tmp\ocr\")
        if($Attachments.Count -ne 1){throw 'OCR attachment count'}
        $path=[IO.Path]::GetFullPath($Attachments[0])
        if(!$path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase) -or
            $path.Substring($root.Length) -cnotmatch '^[a-f0-9]{32}\\capture\.png$'){throw 'OCR attachment path'}
        if([BitConverter]::ToString([IO.File]::ReadAllBytes($path),0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw 'invalid PNG'}
        [void][guid]::Parse($RequestId)
        [IO.File]::AppendAllText("$env:TEMP\ocr-turns.txt","$RequestId`n")
        switch($env:YAKU_OCR_SCENARIO){
            delay {
                $timer=[Diagnostics.Stopwatch]::StartNew()
                while(!$Client.Cancel -and ![IO.File]::Exists("$env:TEMP\release")){
                    if($timer.Elapsed.TotalSeconds -gt 20){throw 'timeout'}
                    Start-Sleep -Milliseconds 25
                }
                if($Client.Cancel){throw 'cancelled'}
            }
            {$_ -in 'truncated','timeout','stall_timeout','signin_required'} {throw $_}
        }
        return $env:COPILOT_BRIDGE_MOCK_REPLY
    }
    if($Attachments.Count){
        $root=[IO.Path]::GetFullPath("$env:YAKULINGO_V0_DATA_ROOT\tmp\pdf\")
        $path=[IO.Path]::GetFullPath($Attachments[0])
        if($Attachments.Count -ne 1 -or !$path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase) -or
            $path -notmatch '\\page-(\d+)\.png$'){throw 'invalid PDF attachment'}
        $page=[int]$Matches[1]
        if([BitConverter]::ToString([IO.File]::ReadAllBytes($path),0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw 'invalid PNG'}
        if(!$Prompt.Contains("[[PAGE:$page]]")){throw 'wrong OCR page'}
        [IO.File]::AppendAllText("$env:TEMP\pdf-turns.txt","$page`n")
        switch($env:YAKU_PDF_SCENARIO){
            incomplete {throw 'truncated'}
            {$_ -in 'wrong','warnings'} {return "[[PAGE:4]]`n[[P:1]] x"}
            none {return '[[P:1]] x'}
            partial {return '[[PAGE:3'}
            delay {
                if($page -eq 3){
                    $watch=[Diagnostics.Stopwatch]::StartNew()
                    while(!$Client.Cancel -and $watch.Elapsed.TotalSeconds -lt 12){Start-Sleep -Milliseconds 30}
                    if($Client.Cancel){throw 'cancelled'}
                }
            }
            order {
                $responses=[ordered]@{five="[[PAGE:5]]`n[[P:1]] Sales 55";two="[[PAGE:2]]`n[[P:1]] Sales 22";four="[[PAGE:4]]`n[[P:1]] Sales 44"}
                return ($responses.Values | Where-Object { $_.StartsWith("[[PAGE:$page]]") })
            }
        }
        return "[[PAGE:$page]]`n[[P:1]] 売上は15億円`n[[P:2]] 注記 [[P:9]] を参照"
    }
    if($env:YAKU_TEXT_SCENARIO -eq 'delay' -and $Prompt.Contains('CANCELCANARY')){
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while(!$Client.Cancel){
            if($timer.Elapsed.TotalSeconds -gt 15){throw 'timeout'}
            Start-Sleep -Milliseconds 25
        }
        throw 'cancelled'
    }
    if($env:YAKU_TEXT_SCENARIO -eq 'csv-batch'){
        $rows=[regex]::Matches($Prompt,'(?m)^(\[\[ID:\d+\]\]) \[.+?\] (甲試験|乙試験)\r?$')
        if($rows.Count -ne 2){throw 'invalid_item_ids'}
        $terms=@{'甲試験'='First';'乙試験'='Second'}
        return (@(foreach($row in $rows){$row.Groups[1].Value+' '+$terms[$row.Groups[2].Value]}) -join "`n")
    }
    $glossary=''
    if($Prompt -cmatch '(?ms)^CURRENT TRANSLATION\r?\n(.+?)\r?\n\r?\nOUTPUT FORMAT'){
        $kind='shorten'
        $text=$Matches[1]
        $translated=$text.Replace('Operating Profit','OP')
    }elseif($Prompt -cmatch '(?m)^PAIRS\r?\n\[\[ID:1\]\] SOURCE: .+\r?\nTRANSLATION: .+'){
        $kind='audit'
        $translated='AUDIT_ALL_OK'
    }else{
        if($Prompt -cmatch '(?ms)^(GLOSSARY[^\r\n]*|用語集)\r?\n(.+?)\r?\n\r?\n(?:ITEMS|項目)\r?\n[^\r\n]+\r?\n\[\[ID:1\]\] \[[^\]]+\] (.+?)\r?\n\r?\n(?:OUTPUT FORMAT|出力形式)'){
            $kind='translate'
            $japanese=$Matches[1] -ceq '用語集'
            $glossary=$Matches[2]
            $text=$Matches[3]
        }elseif($Prompt -cmatch '(?ms)^Translate the item back into (Japanese|English)\..*?^\[\[ID:1\]\] (.+?)\r?\nYAKULINGO_END:'){
            $kind='back_check'
            if($env:YAKU_TEXT_SCENARIO -eq 'back-delay'){
                $timer=[Diagnostics.Stopwatch]::StartNew()
                while(!$Client.Cancel -and ![IO.File]::Exists("$env:TEMP\release")){
                    if($timer.Elapsed.TotalSeconds -gt 20){throw 'timeout'}
                    Start-Sleep -Milliseconds 25
                }
                if($Client.Cancel){throw 'cancelled'}
            }
            $japanese=$Matches[1] -ceq 'Japanese'
            $text=$Matches[2]
        }else{throw 'invalid prompt'}
        $translated=$text
        foreach($line in $glossary -split '\r?\n'){
            if($line -cmatch '^- (.+?) => (.+)$'){$translated=$translated.Replace($Matches[1],$Matches[2])}
        }
        if($japanese){
            $translated=$translated.Replace('Operating Profit','営業利益').Replace('OP','営業利益').Replace('does not exceed','を超えない').Replace('Sales','売上').Replace('SOURCECANARY','TARGETCANARY')
            if($translated -ceq $text){$translated='訳文 '+$text}
        }else{
            if($Prompt.Contains('Operating Profit for OP')){
                $translated=$translated -creplace '(?<![A-Za-z])OP(?![A-Za-z])','Operating Profit'
            }
            $translated=$translated.Replace('営業利益','Operating Profit').Replace('売上','Sales')
            $translated=$translated -replace 'は(.+)を超えない',' does not exceed $1'
            $translated=[regex]::Replace($translated,'[ぁ-ヿ一-龯]+','Result')
        }
    }
    if(($env:YAKU_PDF_SCENARIO -eq 'drop-number' -and $Prompt.Contains('DropCanary')) -or
       ($env:YAKU_PDF_SCENARIO -eq 'warnings' -and $Prompt.Contains('SOURCECANARY'))){$translated='数値なし'}
    $Client.Turns.Add(@{Kind=$kind;Prompt=$Prompt;Glossary=$glossary;Translation=$translated})
    if($kind -eq 'audit'){return $translated}
    "[[ID:1]] $translated"
}
