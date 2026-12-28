$modesHost="$dev\tests\Start-TestHost.ps1"
$modeModules={
    # ホストを通さずに、応答の扱いだけを確かめるとき。
    foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','TextTsvPipeline','CopilotClient','CustomStyles','JobRequests','ModesPipeline','CsvPipeline'){. "$app\src\$module.ps1"}
    . "$dev\tests\TestTranslator.ps1"
}
function Invoke-ModeCase([string]$Name,[scriptblock]$Check){
    # 依頼文は $sandbox\mode-turns.txt に残る。シナリオの指定は、次のテストへ持ち越さない。
    try{Invoke-Case Modes $Name $Check}finally{$env:YAKU_MODE_SCENARIO=$null}
}
function Get-ModePrompts([string]$Task){
    if(![IO.File]::Exists("$sandbox\mode-turns.txt")){return}
    foreach($line in [IO.File]::ReadAllLines("$sandbox\mode-turns.txt")){
        $turn=$line|ConvertFrom-Json
        if(!$Task -or $turn.task -ceq $Task){$turn.prompt}
    }
}
function Assert-ModePrompts([string]$Forbidden){
    # 外部へ送った依頼文：実際の数値が無く、入力欄で消える記号が無く、終わりの印がある。
    $prompts=@(Get-ModePrompts)
    Assert-Phase ($prompts.Count -gt 0) 'no prompt recorded'
    foreach($prompt in $prompts){
        $body=$prompt -creplace 'YAKULINGO_END:[0-9a-fA-F-]+',''
        $raw=[regex]::Match($body,$Forbidden).Value
        Assert-Phase (!$raw) "raw number sent: $raw"
        Assert-Phase ($prompt -notmatch '`|\*\*|(?m)^(?:[-*]|#{1,6}) |\]\(http' -and $prompt -cmatch 'YAKULINGO_END:[a-f0-9-]{32,36}\s*\z') 'prompt markup or end marker'
    }
}
function Send-ModeRequest($Route,$Payload,[string]$Method='POST'){
    $reply=Send-TestHttp $Route $Method $Payload $headers
    @{status=$reply.status;data=($reply.body|ConvertFrom-Json);body=$reply.body}
}
function Start-ModeJob($Route,$Payload){
    $reply=Send-ModeRequest $Route $Payload
    Assert-Phase ($reply.status -eq 200 -and $reply.data.id -cmatch '^[a-f0-9]{32}$') "$Route HTTP $($reply.status) $($reply.body)"
    "/api/jobs/$($reply.data.id)"
}
function Wait-ModeJob($Route,[string]$Expected='completed',[int]$Seconds=60){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    while($true){
        $state=(Send-TestHttp $Route GET $null $headers).body|ConvertFrom-Json
        if($state.status -ne 'running'){break}
        if($timer.Elapsed.TotalSeconds -gt $Seconds){throw "mode job timeout $Route"}
        Start-Sleep -Milliseconds 60
    }
    Assert-Phase ($state.status -ceq $Expected) "mode job $($state.status), expected $Expected"
    $state
}
function Invoke-ModeJob($Route,$Payload,[string]$Expected='completed'){Wait-ModeJob (Start-ModeJob $Route $Payload) $Expected}
function Assert-ModeFailure($Route,$Payload,[string]$Code,[int]$Status=400,[string]$Method='POST'){
    $reply=Send-ModeRequest $Route $Payload $Method
    Assert-Phase ($reply.status -eq $Status -and $reply.data.code -ceq $Code) "$Method $Route expected $Status $Code, got $($reply.status) $($reply.body)"
}
function Assert-ModeKeys($Value,[string]$Expected){
    $keys=@($Value.PSObject.Properties.Name | Sort-Object) -join ','
    Assert-Phase ($keys -ceq (@($Expected -split ',' | Sort-Object) -join ',')) "fields $keys"
}
$modeText="売上は1,200億円、営業利益は▲35億円でした。`n`n・為替は145円を前提とします。`n・数量は3万台を超えないこと。"

Invoke-ModeCase 'StaticAssets' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        foreach($name in 'icons.js','modes-ui.js','xlsx-workbench.js'){
            $there=[IO.File]::Exists("$app\www\$name")
            $request=[Net.HttpWebRequest]::Create("http://127.0.0.1:$port/$name")
            $request.Proxy=$null
            try{$response=$request.GetResponse()}catch [Net.WebException]{$response=$_.Exception.Response}
            try{
                Assert-Phase ([int]$response.StatusCode -eq $(if($there){200}else{404})) "$name HTTP $([int]$response.StatusCode)"
                if($there){Assert-Phase ($response.ContentType -ceq 'application/javascript; charset=utf-8') "$name $($response.ContentType)"}
            }finally{$response.Dispose()}
        }
        Assert-Phase ((Send-TestHttp /unknown.js GET $null $headers).status -eq 404) 'unlisted asset'
    }
}
Invoke-ModeCase 'Settings' {
    $file="$env:YAKULINGO_V0_DATA_ROOT\settings.json"
    $added=[ordered]@{sendKey='enter';autoCopy='off';writingStyle='business';manner='natural';notesLevel='off';autoBackCheck='off';useGlossary='on';ttsRate='normal';globalHotkey='on';xlsxLayoutMode='grid_pdf_fit';xlsxVisionCheck='on'}
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $first=(Send-ModeRequest /api/settings $null GET).data
        foreach($key in $added.Keys){Assert-Phase ($first.$key -ceq $added[$key]) "default $key"}
        $change=@{sendKey='ctrl_enter';autoCopy='on';writingStyle='technical';manner='literal';notesLevel='detailed';autoBackCheck='on';useGlossary='off';ttsRate='fast';globalHotkey='off';xlsxLayoutMode='preserve';xlsxVisionCheck='off'}
        $saved=(Send-ModeRequest /api/settings $change).data
        foreach($key in $change.Keys){Assert-Phase ($saved.$key -ceq $change[$key]) "saved $key"}
        $before=(Get-FileHash $file).Hash
        foreach($bad in @{sendKey='shift'},@{writingStyle='pirate'},@{writingStyle='custom:xyz'},@{notesLevel='all'},@{ttsRate=1},@{globalHotkey=$true},@{xlsxLayoutMode='shrink'}){
            Assert-Phase ((Send-ModeRequest /api/settings $bad).status -eq 400 -and (Get-FileHash $file).Hash -eq $before) 'invalid setting stored'
        }
    }
    Assert-Phase ((@(([IO.File]::ReadAllText($file)|ConvertFrom-Json).PSObject.Properties.Name | Sort-Object) -join ',') -ceq (@($added.Keys | Sort-Object) -join ',')) 'stored keys'
}
Invoke-ModeCase 'Styles' {
    $file="$env:YAKULINGO_V0_DATA_ROOT\custom_styles.json"
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $list=(Send-ModeRequest /api/styles $null GET).data
        Assert-Phase ((@($list.presets | ForEach-Object id) -join ',') -ceq 'auto,formal,business,customer,casual,social,academic,technical,plain') 'nine presets'
        Assert-Phase ($list.brief.id -ceq 'brief' -and !@($list.custom).Count -and !$list.notice -and !@($list.presets | Where-Object {!$_.name -or !$_.description}).Count) 'catalog'
        $style=@{name='技術部あて';description='短く';instruction="一文を短く。`n- 50字以内で書く STYLECANARY"}
        $made=(Send-ModeRequest /api/styles $style).data
        Assert-Phase ($made.id -cmatch '^custom:[a-f0-9]{12}$' -and @($made.custom).Count -eq 1 -and $made.custom[0].name -ceq '技術部あて') 'create'
        Assert-ModeFailure /api/styles $style style_conflict
        Assert-ModeFailure /api/styles @{name='ビジネス';instruction='x'} style_conflict
        Assert-ModeFailure /api/styles @{name='';instruction='x'} invalid_style
        Assert-ModeFailure /api/styles @{name='長い';instruction=('あ'*1001)} invalid_style
        Assert-ModeFailure /api/styles @{id='custom:000000000000';name='x';instruction='x'} style_not_found 400 PUT
        $style.id=$made.id
        $style.description='直した説明'
        Assert-Phase ((Send-ModeRequest /api/styles $style PUT).data.custom[0].description -ceq '直した説明') 'update'
        $result=Invoke-ModeJob /api/jobs/text @{text='売上は1,200億円です。';direction='auto';style=$made.id}
        Assert-Phase ($result.styleUsed -ceq $made.id -and $result.displayText.StartsWith('Custom: ') -and $result.displayText.Contains('1,200 oku')) 'custom style not used'
        Assert-ModePrompts '1,200|50字'
        # 表計算でも同じ文体を使える。
        $csv=Invoke-ModeJob /api/jobs/file @{name='a.csv';data=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('売上の推移,12'));direction='auto';unitMode='oku';style=$made.id} succeeded
        Assert-Phase ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($csv.data)) -cmatch '^Revenue[ A-Za-z]+,12$' -and $csv.direction -ceq 'ja_to_en') 'custom style for a sheet'
        $null=Send-ModeRequest /api/settings @{writingStyle=$made.id}
        $after=(Send-ModeRequest /api/styles @{id=$made.id} DELETE).data
        Assert-Phase (!@($after.custom).Count -and (Send-ModeRequest /api/settings $null GET).data.writingStyle -ceq 'business') 'deleted style still selected'
        Assert-ModeFailure /api/jobs/text @{text='売上';direction='auto';style=$made.id} style_not_found
        # 読めないファイルは上書きしない。
        [IO.File]::WriteAllText($file,'broken')
        Assert-Phase ((Send-ModeRequest /api/styles $null GET).data.notice -ceq 'custom_styles_unreadable') 'unreadable notice'
        Assert-ModeFailure /api/styles @{name='新しい';instruction='x'} style_locked 409
    }
    Assert-Phase ([IO.File]::ReadAllText($file) -ceq 'broken') 'unreadable file overwritten'
}
Invoke-ModeCase 'SheetStyle' {
    # 表計算では、経理向けの指示に文体の指定を足して送る。
    . $modeModules
    $id=Set-YakuCustomStyle POST ([pscustomobject]@{name='技術部あて';instruction="- 一文を 50字以内にする`n- **敬語**を使わない"})
    $rule=Get-YakuFileStyleRule $id ja_to_en
    Assert-Phase ($rule.EndsWith(': 一文を 五十字以内にする 敬語を使わない')) "rule $rule"
    [IO.File]::WriteAllText("$sandbox\a.csv",'売上の推移,12')
    $client=New-YakuCopilotClient -Transport mock
    Invoke-YakuCsvTranslation "$sandbox\a.csv" "$sandbox\b.csv" -Client $client -Rule $rule
    Assert-Phase ($client.Turns[0].Prompt.Contains($rule)) 'style rule not sent'
    Assert-Phase (!(Get-YakuFileStyleRule business ja_to_en) -and (Get-YakuFileStyleRule casual en_to_ja) -match '肩の力') 'preset rules'
}
Invoke-ModeCase 'Translate' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Invoke-ModeJob /api/jobs/text @{text=$modeText;direction='auto';notesLevel='standard';back_check=$true}
        Assert-ModeKeys $r 'status,action,displayText,resolvedDirection,styleUsed,notes,alternatives,sections,logicCheck,backCheck,reviewId'
        Assert-ModeKeys $r.backCheck 'text,verdict,verdictLabel,issues,codes,failed'
        Assert-Phase ($r.resolvedDirection -ceq 'ja_to_en' -and $r.styleUsed -ceq 'business') 'direction or default style'
        Assert-Phase ($r.displayText -match '1,200 oku' -and $r.displayText -match '\(35\) oku' -and $r.displayText -match '145' -and $r.displayText -match '30 k units') "amounts $($r.displayText)"
        Assert-Phase (@($r.notes).Count -eq 2 -and $r.notes[0].term -ceq 'Sales' -and $r.notes[0].text) 'notes'
        Assert-Phase ($r.backCheck.text -match '1,200億円' -and $r.backCheck.text -notmatch '⟦|bn' -and $r.backCheck.verdict -ceq 'caution' -and $r.backCheck.verdictLabel -ceq '伝わりますが、直せる点があります') "back check $($r.backCheck.verdict)"
        Assert-Phase ($r.logicCheck.issues -contains 'negation' -and $r.reviewId -cmatch '^[a-f0-9]{32}$') 'dropped negation not flagged'
        $back=@(Get-ModePrompts back_translate)[0]
        Assert-Phase ($back -notmatch '売上|前提') 'back translation saw the source'
        foreach($case in @(@('casual','bn','Hey, ','120bn'),@('formal','oku','Dear all, ','1,200 oku'))){
            $r=Invoke-ModeJob /api/jobs/text @{text='売上は1,200億円です。';direction='ja_to_en';style=$case[0];unitMode=$case[1];manner='literal';useGlossary=$false}
            Assert-Phase ($r.displayText.StartsWith($case[2]) -and $r.displayText.Contains($case[3]) -and $r.styleUsed -ceq $case[0] -and !@($r.notes).Count -and !$r.backCheck.text) "style $($case[0]): $($r.displayText)"
        }
        Assert-Phase (@(Get-ModePrompts translate)[-1].Contains('文の組み立てにできるだけ沿って')) 'literal manner'
        $r=Invoke-ModeJob /api/jobs/text @{text='Sales were 1.2 billion yen.';direction='auto';back_check=$true}
        Assert-Phase ($r.resolvedDirection -ceq 'en_to_ja' -and $r.displayText -match '12億円') "reverse $($r.displayText)"
        Assert-ModePrompts '1,200|1\.2|(?<!\d)145(?!\d)'
    }
    foreach($item in Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -File -Recurse){
        Assert-Phase ([IO.File]::ReadAllText($item.FullName) -notmatch '売上|1,200') "text stored in $($item.Name)"
    }
}
Invoke-ModeCase 'LongText' {
    $env:YAKU_MODE_SCENARIO='delay'
    $long=(1..45 | ForEach-Object {"第$($_)段落。当期の売上は1,234億円となり、前年同期に比べて5.6%増加しました。海外の需要が堅調に推移したことが主な要因です。当期の売上は1,234億円となり、増加しました。"}) -join "`n`n"
    Assert-Phase ($long.Length -gt 4000) 'short fixture'
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $route=Start-ModeJob /api/jobs/text @{text=$long;direction='auto'}
        Assert-ModeFailure /api/jobs/chat @{message='x'} busy 409
        $timer=[Diagnostics.Stopwatch]::StartNew()
        do{
            Start-Sleep -Milliseconds 80
            $state=(Send-TestHttp $route GET $null $headers).body|ConvertFrom-Json
            if($timer.Elapsed.TotalSeconds -gt 20){throw 'no progress'}
        }until($state.PSObject.Properties['batch'] -and $state.PSObject.Properties['step'])
        Assert-Phase ($state.batch.done -eq 0 -and $state.batch.total -eq 2 -and $state.step -ceq 'translate') "progress $($state.batch.done)/$($state.batch.total) $($state.step)"
        [IO.File]::WriteAllText("$sandbox\release",'ok')
        $r=Wait-ModeJob $route
        Assert-Phase ([regex]::Matches($r.displayText,'\n\n').Count -eq 44 -and [regex]::Matches($r.displayText,'1,234 oku').Count -eq 90) 'paragraphs or numbers lost'
        [IO.File]::Delete("$sandbox\release")
        $route=Start-ModeJob /api/jobs/text @{text='売上';direction='auto'}
        Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel route'
        $null=Wait-ModeJob $route cancelled
    }
    Assert-ModePrompts '1,234|5\.6'
}
Invoke-ModeCase 'ReplyRecovery' {
    # 応答の印が無い・空行と行頭の印が消えた・数字が増えた・戻し訳だけ失敗した、の 5 通り。
    . $modeModules
    $request=Read-YakuTextRequest ([pscustomobject]@{text="売上は1,200億円でした。`n`n- 一つ目`n  1. 補足`n以上です。";back_check=$true})
    foreach($case in @(@('garbled',2,'ok'),@('broken',2,''),@('flatten',1,'ok'),@('number',2,'caution'),@('back-timeout',1,''))){
        $env:YAKU_MODE_SCENARIO=$case[0]
        $client=New-YakuCopilotClient -Transport mock
        $code=''
        $r=$null
        try{$r=Invoke-YakuModeText @{id='x'} $client $request}catch{$code=$_.Exception.GetBaseException().Message}
        if($case[0] -eq 'broken'){Assert-Phase ($code -ceq 'invalid_mode_output') "broken $code";continue}
        Assert-Phase (@($client.Turns | Where-Object {$_.Kind -eq 'translate'}).Count -eq $case[1]) "$($case[0]) retries"
        Assert-Phase ($r -and $r.backCheck.verdict -ceq $case[2]) "$($case[0]) $code"
        $lines=$r.displayText -split "`n"
        Assert-Phase ($lines.Count -eq 5 -and $lines[1] -ceq '' -and $lines[2].StartsWith('- ') -and $lines[3].StartsWith('  1. ')) "$($case[0]) layout $($r.displayText)"
        if($case[0] -eq 'number'){Assert-Phase ($r.logicCheck.issues -contains 'numbers' -and $r.backCheck.codes -contains 'numbers') 'extra number not flagged'}
        if($case[0] -eq 'back-timeout'){Assert-Phase ($r.backCheck.failed -ceq 'timeout' -and $r.reviewId) 'translation lost with the back check'}
    }
}
Invoke-ModeCase 'FollowUps' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $base=@{text='売上は1,200億円でした。';quotedTranslation='Sales were 1,200 oku.';direction='ja_to_en'}
        $r=Invoke-ModeJob /api/jobs/text ($base+@{action='refine';instruction='50字以内で、1,200億円を先頭に'})
        Assert-Phase ($r.action -ceq 'refine' -and $r.displayText -ceq 'Revised Sales were 1,200 oku.' -and @($r.notes).Count -eq 1 -and $r.reviewId) "refine $($r.displayText)"
        $r=Invoke-ModeJob /api/jobs/text ($base+@{action='ask';instruction='1,200億円は 120 billion yen でもよいですか'})
        Assert-Phase (@($r.sections).Count -eq 2 -and $r.sections[0].text.Contains('Sales were 1,200 oku.') -and $r.sections[1].kind -ceq 'callout' -and $r.sections[1].label -ceq 'ヒント' -and !$r.reviewId) 'ask'
        $r=Invoke-ModeJob /api/jobs/text ($base+@{action='alternatives'})
        Assert-Phase (@($r.alternatives).Count -eq 3 -and $r.alternatives[0].text.Contains('1,200 oku') -and $r.alternatives[0].note -and $r.displayText -ceq $base.quotedTranslation) 'alternatives'
        Assert-ModeFailure /api/jobs/text ($base+@{action='refine'}) invalid_input
        Assert-ModeFailure /api/jobs/text @{action='ask';text='売上';instruction='x'} invalid_input
        Assert-ModeFailure /api/jobs/text @{action='alternatives';text=('あ'*3001);style='business'} text_too_long
        Assert-ModePrompts '1,200|50字|120 billion'
    }
}
# ---- Excel の一部を短く訳す（snippet_fit）
$snippetModules={
    . $modeModules
    . "$app\src\XlsxLayoutEngine.ps1"
}
function Invoke-Snippet($Client,[hashtable]$Payload){
    # ホストと同じ検査と JSON を通した応答。
    $Payload.action='snippet_fit'
    $request=Read-YakuTextRequest ($Payload|ConvertTo-Json -Depth 8 -Compress|ConvertFrom-Json)
    $script:snippetState=@{id='0123456789abcdef0123456789abcdef'}
    ConvertTo-Json -InputObject (Invoke-YakuModeText $script:snippetState $Client $request) -Depth 8 -Compress|ConvertFrom-Json
}
function Assert-SnippetPrompts($Client,[string]$Forbidden){
    # 短縮の依頼も含め、実際の数値と、入力欄で消える記号が無い。
    Assert-Phase ($Client.Turns.Count -gt 0) 'no prompt'
    foreach($turn in $Client.Turns){
        Assert-Phase ($turn.Prompt -notmatch $Forbidden) "raw number in $($turn.Kind)"
        Assert-Phase ($turn.Prompt -notmatch '`|\*\*|(?m)^(?:[-*]|#{1,6}) |\]\(http|\{\{' -and $turn.Prompt -cmatch 'YAKULINGO_END:[a-f0-9]{32}') "markup in $($turn.Kind)"
    }
}
Invoke-ModeCase 'SnippetSingle' {
    . $snippetModules
    $client=New-YakuCopilotClient -Transport mock
    $source='生産技術部 設備計画グループ'
    $long='Production Engineering Department, Equipment Planning Group'
    $seen=@{}
    # 原文の幅は 27。目標は compact 33・tight 25・standard 45 で、standard は超えても短縮しない。
    foreach($case in @(@('compact',0,33,'Prod. Eng., Equip. Planning',$true),@('tight',0,25,'Prod. Eng., Equip.',$true),@('standard',0,45,$long,$false),@('standard',40,40,'Production Eng., Equipment Planning',$true))){
        $r=Invoke-Snippet $client @{text=$source;fitLevel=$case[0];maxChars=$case[1]}
        Assert-Phase ($r.displayText -ceq $case[3] -and $r.metrics.sourceWidth -eq 27 -and $r.metrics.targetWidth -eq $case[2] -and $r.metrics.resultWidth -eq $case[3].Length) "$($case[0]) $($r.displayText) $($r.metrics|ConvertTo-Json -Compress)"
        Assert-Phase ($r.metrics.origRatioPercent -eq [Math]::Round($case[3].Length*100/27,[MidpointRounding]::AwayFromZero) -and $r.grid[0][0].shortened -eq $case[4] -and $r.grid[0][0].overBudget -eq ($case[3].Length -gt $case[2])) "$($case[0]) ratio or flags"
        Assert-Phase (!$r.isGrid -and !$r.hasBoxWidths -and $r.rows -eq 1 -and $r.cols -eq 1 -and $r.fitLevel -ceq $case[0] -and $r.reviewId -and $r.clipboardHtml -ceq '') "$($case[0]) shape"
        $seen["$($case[0])$($case[1])"]=@($client.Turns | Where-Object {$_.Kind -ceq 'snippet_fit'})[-1].Prompt
    }
    Assert-Phase ($seen.compact0.Contains('自然で簡潔') -and $seen.tight0.Contains('excl. tax') -and $seen.standard0.Contains('無理に縮めず') -and $seen.standard40.Contains('max=36') -and $seen.compact0.Contains('max=30') -and $seen.tight0.Contains('max=23')) 'length rule'
    $shortTurns=@($client.Turns | Where-Object Kind -eq shorten)
    Assert-Phase ($shortTurns.Count -eq 5 -and $shortTurns[1].Prompt.Contains('at most 29 characters') -and $shortTurns[3].Prompt.Contains('at most 22 characters')) 'two audited rounds'
    # standard の翻訳目標 68 に収まっても、実枠 50 を超えたら超過に数える。
    $hints=@{hasBoxWidths=$true;cells=@(,@(@{boxChars=50}))}
    $r=Invoke-Snippet $client @{text=$source;fitLevel='standard';cellHints=$hints}
    $cell=$r.grid[0][0]
    $prompt=@($client.Turns | Where-Object {$_.Kind -ceq 'snippet_fit'})[-1].Prompt
    Assert-Phase ($r.hasBoxWidths -and $prompt.Contains('max=68') -and !$cell.shortened -and $cell.resultWidth -gt 50 -and $cell.resultWidth -le 67.5 -and $cell.targetWidth -eq 50 -and $cell.overBudget) "standard box $($cell|ConvertTo-Json -Compress)"
    Assert-Phase ($r.metrics.targetWidth -eq 50 -and $r.metrics.overBudgetCells -eq 1 -and $r.metrics.fittedCells -eq 0) "standard metrics $($r.metrics|ConvertTo-Json -Compress)"
    # 数値は伏せて送り、短縮した後も元の値に戻る。
    foreach($units in @('oku','1,200 oku'),@('bn','120bn')){
        $r=Invoke-Snippet $client @{text='設備投資額は1,200億円、前年比3.5%増を見込む。';fitLevel='tight';unitMode=$units[0]}
        Assert-Phase ($r.displayText.Contains($units[1]) -and $r.displayText.Contains('3.5%') -and $r.displayText -notmatch '⟦') "numbers $($r.displayText)"
    }
    Assert-SnippetPrompts $client '1,200|3\.5'
    # 戻し訳の控え。
    $back=Invoke-YakuModeBackCheck $client $script:snippetState.modeReview
    Assert-Phase ($back.text -match '1,200億円|120bn' -and $back.verdict -cin 'ok','caution') "back check $($back.verdict)"
    # 英→日の枠幅不明時は compact が原文の 0.9 倍、tight が 0.72 倍。
    $english='Sales were 1.2 billion yen in the period'
    $r=Invoke-Snippet $client @{text=$english;fitLevel='compact'}
    Assert-Phase ($r.resolvedDirection -ceq 'en_to_ja' -and $r.metrics.targetWidth -eq [Math]::Ceiling([decimal]0.9*$r.metrics.sourceWidth) -and $r.displayText.Contains('12億円')) "reverse $($r.displayText)"
    $tight=Invoke-Snippet $client @{text=$english;fitLevel='tight'}
    Assert-Phase (!$tight.hasBoxWidths -and $tight.resolvedDirection -ceq 'en_to_ja' -and $tight.grid[0][0].targetWidth -eq [Math]::Ceiling([decimal]0.72*$english.Length) -and $tight.metrics.targetWidth -lt $r.metrics.targetWidth) "reverse tight $($tight.metrics.targetWidth)"
    # 空白・改行・引用符つきの 1 セルは、そのままの形で返す。数値だけなら送らない。
    $r=Invoke-Snippet $client @{text="`"合計`n承認番号`"`r`n"}
    Assert-Phase (!$r.isGrid -and $r.displayText -cmatch '\A"[^"\n]+\n[^"\n]+"\r\n\z') "quoted cell $($r.displayText)"
    $turns=$client.Turns.Count
    $r=Invoke-Snippet $client @{text='  1,234 '}
    Assert-Phase ($r.displayText -ceq '  1,234 ' -and !$r.reviewId -and $client.Turns.Count -eq $turns -and $r.metrics.origRatioPercent -eq 100) 'number only'
    # 行ごとに訳さない指定では、段落のまま 1 つの文として訳す。
    $r=Invoke-Snippet $client @{text="売上の推移。`n`n合計です。";lineByLine=$false}
    Assert-Phase (!$r.isGrid -and $r.reviewId -and ($r.displayText -split "`n").Count -eq 3) "paragraphs $($r.displayText)"
}
Invoke-ModeCase 'SnippetWarning' {
    . $snippetModules
    $client=New-YakuCopilotClient -Transport mock
    $left=@(@{colspan=4;rowspan=1;boxChars=11},@{skip=$true},@{skip=$true},@{skip=$true})
    $cells=@()
    foreach($width in 9,21){$cells+=,($left+@(@{colspan=1;rowspan=1;boxChars=$width}))}
    $r=Invoke-Snippet $client @{text="投資目的`t`t`t`t申請金額`r`n投資目的`t`t`t`t老朽化した検査装置の更新による不良率低減";cellHints=@{hasBoxWidths=$true;cells=$cells}}
    Assert-Phase ($r.grid[0][0].text -ceq 'Invest. Aim' -and $r.grid[0][4].text -ceq 'Req. Amt.' -and $r.grid[1][4].text -ceq 'Old Equipment Renewal') 'abbreviations'
    Assert-Phase (($r.warnings -join ',') -ceq '大幅な短縮（意味の省略がないか確認）: 2行2列') "warnings $($r.warnings)"
}
Invoke-ModeCase 'SnippetGrid' {
    . $snippetModules
    $client=New-YakuCopilotClient -Transport mock
    # 列幅 2 の列を結合した枠：先頭の空のセル、末尾に続く空のセル、改行のあるセル、数値のセル。
    $widths=@(@(1,5,13),@(1,5,13),@(6,13))
    $texts=@(@('','生産技術部 設備計画グループ','投資区分'),@('',"`"申請日`n承認番号`"",'1,234'),@('合計',''))
    $boxes=@(@(4,35,24),@(4,20,24),@(12,24))
    $lines=@()
    $cells=@()
    for($r=0;$r -lt 3;$r++){
        $line=@()
        $row=@()
        for($i=0;$i -lt $widths[$r].Count;$i++){
            $line+=@($texts[$r][$i])+@('')*($widths[$r][$i]-1)
            $row+=@(@{colspan=$widths[$r][$i];rowspan=1;boxChars=$boxes[$r][$i]})+@(for($n=1;$n -lt $widths[$r][$i];$n++){@{skip=$true}})
        }
        $lines+=$line -join "`t"
        $cells+=,$row
    }
    $text=($lines -join "`r`n")+"`r`n"
    $hints=@{hasBoxWidths=$true;cells=$cells}
    $r=Invoke-Snippet $client @{text=$text;cellHints=$hints}
    $out=[object[]]@(Read-YakuTsvRows $r.displayText)
    Assert-Phase ($r.isGrid -and $r.hasBoxWidths -and $r.rows -eq 3 -and $r.cols -eq 19 -and !$r.reviewId -and $out.Count -eq 3 -and !@($out | Where-Object {$_.Count -ne 19}).Count -and $r.displayText.EndsWith("`t`r`n")) 'shape'
    Assert-Phase ([regex]::Matches($r.displayText,"`t").Count -eq [regex]::Matches($text,"`t").Count -and $out[0][0].Raw -ceq '' -and $out[1][6].Raw -ceq '1,234') 'tabs, empty cells or number'
    $cell=$r.grid[0][1]
    Assert-Phase (!@($r.warnings | Where-Object {$_ -like '大幅な短縮*'}).Count) 'shorter than initial but wider than source'
    Assert-Phase ($cell.targetWidth -eq 35 -and $cell.resultWidth -eq 35 -and $cell.shortened -and !$cell.overBudget -and $cell.text -ceq 'Production Eng., Equipment Planning' -and $cell.colspan -eq 5 -and $r.grid[0][2].skip) "box target $($cell|ConvertTo-Json -Compress)"
    Assert-Phase ($r.grid[1][6].passthrough -and $r.grid[1][1].targetWidth -eq 40 -and $out[1][1].Quoted -and ($out[1][1].Value -split "`n").Count -eq 2) 'line break in a cell'
    Assert-Phase ($r.metrics.totalCells -eq 4 -and $r.metrics.fittedCells+$r.metrics.overBudgetCells -eq 4 -and $r.metrics.targetWidth -eq 35+24+40+12) "metrics $($r.metrics|ConvertTo-Json -Compress)"
    $table=[xml]$r.clipboardHtml.Replace('&nbsp;',' ').Replace('same-cell">','same-cell"/>')
    Assert-Phase (@($table.table.tr).Count -eq 3 -and (@($table.table.tr[0].td | ForEach-Object {if($_ -is [string]){1}else{$_.colspan}}) -join ',') -ceq '1,5,13' -and $r.clipboardHtml -notmatch 'class=|color|font') "table $($r.clipboardHtml)"
    # 枠の情報が無いときは、空のタブの数で目標を増やさない。
    $r=Invoke-Snippet $client @{text=$text}
    Assert-Phase (!$r.hasBoxWidths -and $r.grid[0][1].targetWidth -eq 33 -and $r.clipboardHtml -ceq '') "inflated target $($r.grid[0][1].targetWidth)"
    Assert-SnippetPrompts $client '1,234'
    # 閉じない引用符はただの文字。数式と読まれる訳には空白を置く。訳せないセルは原文のまま残し、印を付ける。
    $r=Invoke-Snippet $client @{text="`"合計`t5`" 合計`t数式風`tBROKENCELL合計`t"}
    $out=[object[]]@(Read-YakuTsvRows $r.displayText)
    Assert-Phase ($r.cols -eq 5 -and $out[0].Count -eq 5 -and $out[0][2].Raw -ceq (' '+$r.grid[0][2].text) -and $r.grid[0][2].text.StartsWith('- Formula') -and $out[0][3].Raw -ceq 'BROKENCELL合計' -and $r.logicCheck.issues -contains 'untranslated') "loose quotes $($r.displayText)"
    # 縦 1 列。空の行も位置もそのまま。改行が LF だけでも同じ。
    foreach($break in "`r`n","`n"){
        $column='申請部署','','投資区分','  合計','1,234' -join $break
        $r=Invoke-Snippet $client @{text=$column}
        $rows=$r.displayText -split $break
        Assert-Phase ($r.isGrid -and $r.rows -eq 5 -and $r.cols -eq 1 -and $rows.Count -eq 5 -and $rows[1] -ceq '' -and $rows[4] -ceq '1,234' -and $rows[3].StartsWith('  ') -and !@($rows[0,2,3] | Where-Object {$_ -match '[ぁ-ん一-龠]' -or !$_.Trim()}).Count) "column $($r.displayText)"
    }
    $r=Invoke-Snippet $client @{text="`r`n合計`r`n`r`n"}
    Assert-Phase ($r.rows -eq 3 -and $r.displayText -cmatch '\A\r\n[A-Z][^\r\n]*\r\n\r\n\z') 'blank rows at both ends'
}
Invoke-ModeCase 'SnippetRequest' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $base=@{action='snippet_fit';direction='auto'}
        $r=Invoke-ModeJob /api/jobs/text ($base+@{text="投資区分`t`t生産技術部 設備計画グループ`r`n承認番号`t`t";unitMode='oku';style='business';useGlossary=$true;fitLevel='compact';lineByLine=$true;maxChars=0
            cellHints=@{hasBoxWidths=$true;cells=@(@(@{colspan=2;rowspan=1;boxChars=12},@{skip=$true},@{colspan=1;rowspan=1;boxChars=36}),@(@{colspan=3;rowspan=1;boxChars=18},@{skip=$true},@{skip=$true}))}})
        Assert-ModeKeys $r 'status,action,displayText,resolvedDirection,styleUsed,notes,alternatives,sections,logicCheck,backCheck,reviewId,fitLevel,isGrid,hasBoxWidths,rows,cols,metrics,grid,clipboardHtml,warnings'
        Assert-ModeKeys $r.metrics 'sourceWidth,targetWidth,resultWidth,origRatioPercent,totalCells,fittedCells,overBudgetCells'
        Assert-ModeKeys $r.grid[0][0] 'source,text,empty,passthrough,colspan,rowspan,skip,sourceWidth,targetWidth,resultWidth,origRatioPercent,shortened,overBudget'
        Assert-Phase ($r.rows -eq 2 -and $r.cols -eq 3 -and @($r.grid).Count -eq 2 -and @($r.grid[1]).Count -eq 3 -and $null -eq $r.reviewId) 'grid over HTTP'
        # 省略と null はどちらも既定値。戻し訳は reviewId から。
        $r=Invoke-ModeJob /api/jobs/text ($base+@{text='売上は1,200億円です。';cellHints=$null;back_check=$true})
        Assert-Phase ($r.fitLevel -ceq 'compact' -and !$r.isGrid -and $r.backCheck.verdict -and $r.reviewId -cmatch '^[a-f0-9]{32}$') 'defaults'
        Assert-Phase ((Invoke-ModeJob /api/jobs/backcheck @{id=$r.reviewId}).backCheck.text -match '1,200億円') 'back check by id'
        foreach($bad in @{fitLevel='short'},@{maxChars=3},@{maxChars=501},@{maxChars=-1}){Assert-ModeFailure /api/jobs/text ($base+$bad+@{text='売上'}) invalid_options}
        foreach($bad in @{maxChars='40'},@{cellHints=@{cells=@(,@(@{colspan=0}))}}){Assert-ModeFailure /api/jobs/text ($base+$bad+@{text='売上'}) invalid_options}
        foreach($bad in @{lineByLine='yes'},@{cellHints='x'},@{cellHints=@{cells=@(1,2)}}){Assert-ModeFailure /api/jobs/text ($base+$bad+@{text='売上'}) invalid_input}
        Assert-ModeFailure /api/jobs/text ($base+@{text=" `t`r`n"}) invalid_input
        Assert-ModePrompts '1,200'
    }
}
Invoke-ModeCase 'SnippetExcelPaste' {
    # 別のウィンドウ ステーションで動く専用の Excel で、コピーから貼り戻しまでを測る。クリップボードも別なので、利用者の Excel とコピー中の内容には触れない。
    Add-Type -TypeDefinition @'
using System;using System.ComponentModel;using System.Runtime.InteropServices;using System.Text;
namespace YakuTest{public static class HiddenStation{
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)] struct Startup{public int size;public string a,desktop,title;public int x,y,w,h,cx,cy,fill,flags;public short show,b;public IntPtr c,input,output,error;}
    [StructLayout(LayoutKind.Sequential)] struct Created{public IntPtr process,thread;public int processId,threadId;}
    [DllImport("user32",CharSet=CharSet.Unicode,SetLastError=true)] static extern IntPtr CreateWindowStationW(string name,int flags,uint access,IntPtr security);
    [DllImport("user32",SetLastError=true)] static extern IntPtr GetProcessWindowStation();
    [DllImport("user32",SetLastError=true)] static extern bool SetProcessWindowStation(IntPtr station);
    [DllImport("user32",CharSet=CharSet.Unicode,SetLastError=true)] static extern IntPtr CreateDesktopExW(string name,IntPtr device,IntPtr mode,int flags,uint access,IntPtr security,uint heap,IntPtr reserved);
    [DllImport("user32",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool GetUserObjectInformationW(IntPtr handle,int index,StringBuilder text,int bytes,out int needed);
    [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool CreateProcessW(string file,StringBuilder command,IntPtr p,IntPtr t,bool inherit,int flags,IntPtr environment,string folder,ref Startup startup,out Created created);
    [DllImport("kernel32")] static extern bool CloseHandle(IntPtr handle);
    public static int Start(string command){
        IntPtr old=GetProcessWindowStation(),station=CreateWindowStationW(null,0,0x37F,IntPtr.Zero),desktop;
        if(station==IntPtr.Zero)throw new Win32Exception();
        var name=new StringBuilder(256);int needed,error;
        if(!GetUserObjectInformationW(station,2,name,512,out needed)||!SetProcessWindowStation(station))throw new Win32Exception();
        try{desktop=CreateDesktopExW("Default",IntPtr.Zero,IntPtr.Zero,0,0x1FF,IntPtr.Zero,20480,IntPtr.Zero);error=Marshal.GetLastWin32Error();}finally{SetProcessWindowStation(old);}
        if(desktop==IntPtr.Zero)throw new Win32Exception(error);
        var startup=new Startup();startup.size=Marshal.SizeOf(typeof(Startup));startup.desktop=name+"\\Default";Created created;
        if(!CreateProcessW(null,new StringBuilder(command),IntPtr.Zero,IntPtr.Zero,false,0x08000000,IntPtr.Zero,null,ref startup,out created))throw new Win32Exception();
        CloseHandle(created.process);CloseHandle(created.thread);return created.processId;
    }
}}
'@
    $child=@'
param($App,$Folder)
$ErrorActionPreference='Stop'
function Save-Step($Name,$Value){[IO.File]::WriteAllText("$Folder\$Name.part",(ConvertTo-Json -InputObject $Value -Depth 6));[IO.File]::Move("$Folder\$Name.part","$Folder\$Name.json")}
$excel=$null
try{
    Add-Type -AssemblyName System.Windows.Forms
    foreach($module in 'Paths','XlsxPipeline','XlsxLayoutEngine'){. "$App\src\$module.ps1"}
    Initialize-YakuOpenXml
    Add-Type -TypeDefinition 'using System;using System.Text;using System.Runtime.InteropServices;public static class Clip{[DllImport("user32")]static extern bool OpenClipboard(IntPtr h);[DllImport("user32")]static extern bool CloseClipboard();[DllImport("user32")]static extern IntPtr GetClipboardData(uint f);[DllImport("user32",CharSet=CharSet.Unicode)]static extern uint RegisterClipboardFormatW(string n);[DllImport("kernel32")]static extern IntPtr GlobalLock(IntPtr h);[DllImport("kernel32")]static extern bool GlobalUnlock(IntPtr h);[DllImport("kernel32")]static extern UIntPtr GlobalSize(IntPtr h);public static string Html(){if(!OpenClipboard(IntPtr.Zero))throw new Exception("clipboard");try{IntPtr h=GetClipboardData(RegisterClipboardFormatW("HTML Format"));byte[] b=new byte[(int)GlobalSize(h)];Marshal.Copy(GlobalLock(h),b,0,b.Length);GlobalUnlock(h);return Encoding.UTF8.GetString(b).TrimEnd((char)0);}finally{CloseClipboard();}}}'
    $excel=Open-YakuExcel
    if(!$excel){throw 'isolated Excel did not start'}
    $excel.guard.Arm(150)
    Save-Step excel @{id=$excel.guard.Id;ticks=[string](Get-Process -Id $excel.guard.Id).StartTime.Ticks}
    $book=$excel.app.Workbooks.Open("$Folder\blank.xlsx")
    $sheet=$book.Worksheets.Item(1)
    $sheet.Range('A:T').ColumnWidth=2
    function Get-Spot([string]$Address,[int]$Top){,$sheet.Range([regex]::Replace($Address,'\d+',{param($m) [string]([int]$m.Value+$Top-1)}))}
    function New-Form([int]$Top){
        foreach($area in 'A1','B1:G1','H1:T1','A2','B2:G3','H2:T2','A3','H3:T3','A4:G4','H4:T4'){
            $cells=Get-Spot $area $Top
            if($area.Contains(':')){$cells.Merge()}
            $cells.Interior.Color=0x99FFCC
            $cells.Font.Name='Meiryo UI'
            $cells.Font.Size=9
            $cells.Borders.LineStyle=1
            $cells.WrapText=$true
        }
    }
    function Read-Form([int]$Top){
        @(foreach($area in 'B1:G1','H1:T1','B2:G3','H2:T2','H3:T3','A4:G4'){
            $cell=(Get-Spot $area $Top).Cells.Item(1,1)
            @{area=$area;merged=($cell.MergeArea.Address($false,$false) -ceq (Get-Spot $area $Top).Address($false,$false));value=[string]$cell.Value2;formula=[bool]$cell.HasFormula;number=($cell.Value2 -is [double]);look=('{0:x} {1} {2}' -f [int]$cell.Interior.Color,$cell.Font.Name,$cell.Font.Size)}
        })
    }
    function Set-Clip([string]$Text,[string]$Html){
        # 画面が書く形と同じ：テキストと、CF_HTML の枠に入れた HTML。
        $data=[Windows.Forms.DataObject]::new()
        if($Text){$data.SetText($Text,'UnicodeText')}
        if($Html){
            $utf8=[Text.Encoding]::UTF8
            $head="Version:0.9`r`nStartHTML:{0:d8}`r`nEndHTML:{1:d8}`r`nStartFragment:{2:d8}`r`nEndFragment:{3:d8}`r`n"
            $open="<html>`r`n<body>`r`n<!--StartFragment-->"
            $close="<!--EndFragment-->`r`n</body>`r`n</html>"
            $start=($head -f 0,0,0,0).Length
            $from=$start+$open.Length
            $to=$from+$utf8.GetByteCount($Html)
            $data.SetData('HTML Format',[IO.MemoryStream]::new($utf8.GetBytes(($head -f $start,($to+$close.Length),$from,$to)+$open+$Html+$close)))
        }
        [Windows.Forms.Clipboard]::SetDataObject($data,$true)
    }
    function Invoke-Paste([string]$Address){
        try{[void]$sheet.Range($Address).Select();[void]$sheet.Paste();''}catch{$_.Exception.GetBaseException().Message}
    }
    New-Form 1
    foreach($pair in @('B1','申請部署'),@('H1','生産技術部 設備計画グループ'),@('B2',"申請日`n承認番号"),@('H3','数式風'),@('A4','合計')){$sheet.Range($pair[0]).Value2=$pair[1]}
    $sheet.Range('H2').Value2=1234
    [void]$sheet.Range('A1:T4').Copy()
    $grid=@{text=[Windows.Forms.Clipboard]::GetText('UnicodeText');html=[Clip]::Html()}
    foreach($pair in @('W1','申請部署'),@('W3','投資区分'),@('W4','数式風'),@('W5','合計')){$sheet.Range($pair[0]).Value2=$pair[1]}
    [void]$sheet.Range('W1:W5').Copy()
    $column=@{text=[Windows.Forms.Clipboard]::GetText('UnicodeText')}
    [void][__ComObject].InvokeMember('CutCopyMode','SetProperty',$null,$excel.app,@($false))
    Save-Step copied @{grid=$grid;column=$column}
    for($i=0;$i -lt 600 -and ![IO.File]::Exists("$Folder\answer.json");$i++){Start-Sleep -Milliseconds 100}
    $answer=[IO.File]::ReadAllText("$Folder\answer.json")|ConvertFrom-Json
    $result=@{}
    $top=10
    foreach($case in @('text',$answer.text,''),@('table',$answer.text,$answer.table),@('styled',$answer.text,$answer.styled)){
        Set-Clip $case[1] $case[2]
        New-Form $top
        $whole=Invoke-Paste "A${top}:T$($top+3)"
        New-Form ($top+6)
        $corner=Invoke-Paste "A$($top+6)"
        New-Form ($top+12)
        $merged=Invoke-Paste "B$($top+12)"
        $result[$case[0]]=@{whole=$whole;corner=$corner;merged=$merged;cells=(Read-Form $top);cornerCells=(Read-Form ($top+6))}
        $top+=18
    }
    $sheet.Range('Y1:Y5').Interior.Color=0x99FFCC
    Set-Clip $answer.column ''
    $failure=Invoke-Paste 'Y1'
    $result.column=@{failure=$failure;values=@(1..5 | ForEach-Object {[string]$sheet.Range("Y$_").Value2});fill=[int]$sheet.Range('Y1').Interior.Color}
    Save-Step pasted $result
    $book.Close($false)
    $book=$null;$sheet=$null
}catch{[IO.File]::WriteAllText("$Folder\failed.txt",[string]$_)}
finally{if($excel){Close-YakuExcel $excel}}
'@
    $utf8=[Text.UTF8Encoding]::new($true)
    [IO.File]::WriteAllText("$sandbox\paste.ps1",$child,$utf8)
    # 隠れたステーションの Excel は新しいブックを作れないので、空のブックを開かせる。
    $zip=[IO.Compression.ZipFile]::Open("$sandbox\blank.xlsx",'Create')
    try{
        $main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        $office='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        $type='application/vnd.openxmlformats-officedocument.spreadsheetml'
        $parts=[ordered]@{
            '[Content_Types].xml'="<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"$type.sheet.main+xml`"/><Override PartName=`"/xl/worksheets/sheet1.xml`" ContentType=`"$type.worksheet+xml`"/></Types>"
            '_rels/.rels'="<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
            'xl/workbook.xml'="<workbook xmlns=`"$main`" xmlns:r=`"$office`"><sheets><sheet name=`"S`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
            'xl/_rels/workbook.xml.rels'="<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$office/worksheet`" Target=`"worksheets/sheet1.xml`"/></Relationships>"
            'xl/worksheets/sheet1.xml'="<worksheet xmlns=`"$main`"><sheetData/></worksheet>"
        }
        foreach($part in $parts.Keys){
            $writer=[IO.StreamWriter]::new($zip.CreateEntry($part).Open())
            try{$writer.Write($parts[$part])}finally{$writer.Dispose()}
        }
    }finally{$zip.Dispose()}
    $before=[int[]]@(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object {$_.Id})
    $process=Get-Process -Id ([YakuTest.HiddenStation]::Start("`"$PSHOME\powershell.exe`" -NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -File `"$sandbox\paste.ps1`" `"$app`" `"$sandbox`""))
    $null=$process.Handle
    Register-TestProcess $process.Id
    $wait={
        param($name)
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while(![IO.File]::Exists("$sandbox\$name.json")){
            if([IO.File]::Exists("$sandbox\failed.txt")){throw "Excel step $name : $([IO.File]::ReadAllText("$sandbox\failed.txt"))"}
            if($process.HasExited -or $timer.Elapsed.TotalSeconds -gt 90){throw "Excel step $name did not finish"}
            Start-Sleep -Milliseconds 100
        }
        [IO.File]::ReadAllText("$sandbox\$name.json")|ConvertFrom-Json
    }
    $owner=$null
    try{
        $owner=& $wait excel
        Assert-Phase ($owner.id -notin $before) 'attached to a running Excel'
        $copied=& $wait copied
        . $snippetModules
        $client=New-YakuCopilotClient -Transport mock
        # 画面と同じ計算で、コピーされた HTML から枠の幅と結合を取り出す。
        $html=$copied.grid.html.Substring($copied.grid.html.IndexOf('<html'))
        $cells=@(foreach($n in 1..4){,@(foreach($m in 1..20){@{skip=$true}})})
        $taken=@{}
        $y=0
        foreach($row in [regex]::Matches($html,'(?s)<tr.*?</tr>')){
            $x=0
            foreach($td in [regex]::Matches($row.Value,'(?s)<td([^>]*)>')){
                while($taken["$y,$x"]){$x++}
                $read={param($name,$default) $m=[regex]::Match($td.Groups[1].Value,"(?<![\w-])$name=(\d+)");if($m.Success){[int]$m.Groups[1].Value}else{$default}}
                $wide=& $read colspan 1
                $high=& $read rowspan 1
                $cells[$y][$x]=@{colspan=$wide;rowspan=$high;boxChars=[Math]::Max(4,[int][Math]::Floor(((& $read width 21)-8)/7.5))}
                foreach($a in $y..($y+$high-1)){foreach($b in $x..($x+$wide-1)){$taken["$a,$b"]=$true}}
                $x+=$wide
            }
            $y++
        }
        $r=Invoke-Snippet $client @{text=$copied.grid.text;cellHints=@{hasBoxWidths=$true;cells=$cells}}
        $line=Invoke-Snippet $client @{text=$copied.column.text}
        Assert-Phase ($r.rows -eq 4 -and $r.cols -eq 20 -and $r.hasBoxWidths -and $r.clipboardHtml -and $r.grid[0][7].targetWidth -eq 35 -and $line.rows -eq 5 -and $line.cols -eq 1) "copied range $($r.rows)x$($r.cols), column $($line.rows)"
        # コピー元の HTML の文字だけを訳文に替えた形。書式が残る貼り戻しの参照実装。
        $values=[Collections.Queue]::new(@(foreach($row in $r.grid){foreach($cell in $row){if(!$cell.skip){$cell.text}}}))
        $styled=[regex]::Match($html,'(?s)<style.*?</style>').Value+[regex]::Replace([regex]::Match($html,'(?s)<table.*</table>').Value,'(?s)(<td[^>]*>).*?(</td>)',{param($m) $m.Groups[1].Value+([Net.WebUtility]::HtmlEncode($values.Dequeue()) -replace '\n','<br>' -replace '\A(?=[=+\-])','&nbsp;')+$m.Groups[2].Value})
        [IO.File]::WriteAllText("$sandbox\answer.part",(@{text=$r.displayText;table=$r.clipboardHtml;styled=$styled;column=$line.displayText}|ConvertTo-Json))
        [IO.File]::Move("$sandbox\answer.part","$sandbox\answer.json")
        $pasted=& $wait pasted
        Assert-Phase ($process.WaitForExit(60000)) 'Excel child did not stop'
        $want=@($r.grid[0][1],$r.grid[0][7],$r.grid[1][1],$r.grid[1][7],$r.grid[2][7],$r.grid[3][0] | ForEach-Object {$_.text})
        foreach($name in 'text','table','styled'){
            $case=$pasted.$name
            Write-Host "paste $name corner=[$($case.corner)] $(@($case.cornerCells | Where-Object {$_.merged}).Count)/6 merged cell=[$($case.merged)] whole=[$($case.whole)] merged=$(@($case.cells | Where-Object {$_.merged}).Count)/6 look=$(@($case.cells | Where-Object {$_.look -ceq 'ccff99 Meiryo UI 9' -or $_.look -ceq '99ffcc Meiryo UI 9'}).Count)/6"
            Assert-Phase (!$case.whole) "$name paste failed $($case.whole)"
            for($i=0;$i -lt 6;$i++){
                $got=$case.cells[$i]
                Assert-Phase ($got.value.Replace([string][char]160,' ').Trim() -ceq $want[$i] -and !$got.formula -and $got.number -eq ($i -eq 3)) "$name $($got.area) $($got.value)"
            }
        }
        # Excel の決まり：結合したセル 1 つだけを選んだ貼り付けは断られ、テキストだけの貼り付けは結合を解く。HTML の表なら結合が残る。
        Assert-Phase ($pasted.text.merged -and $pasted.table.merged) 'single merged cell accepted'
        Assert-Phase (!@($pasted.text.cells | Where-Object {$_.merged}).Count) 'text paste kept the merges'
        Assert-Phase (!@($pasted.table.cells | Where-Object {!$_.merged}).Count) 'table paste lost a merge'
        Assert-Phase (!@($pasted.styled.cells | Where-Object {!$_.merged -or $_.look -cne '99ffcc Meiryo UI 9'}).Count) 'source HTML lost a merge or the look'
        Assert-Phase (!$pasted.column.failure -and ($pasted.column.values -join '|') -ceq (@($line.grid | ForEach-Object {$_[0].text} | ForEach-Object {if($_ -match '\A[=+\-]'){' '+$_}else{$_}}) -join '|') -and $pasted.column.values[1] -ceq '' -and $pasted.column.fill -eq 0x99FFCC) "column $($pasted.column.values -join '|')"
    }finally{
        if(!$process.HasExited){$process.Kill();[void]$process.WaitForExit(30000)}
        $process.Dispose()
        if(!$owner -and [IO.File]::Exists("$sandbox\excel.json")){$owner=[IO.File]::ReadAllText("$sandbox\excel.json")|ConvertFrom-Json}
        if($owner){
            # 起動した 1 個だけを、PID と開始時刻で見分ける。
            $mine={Get-Process -Id $owner.id -ErrorAction SilentlyContinue | Where-Object {$_.ProcessName -eq 'EXCEL' -and [string]$_.StartTime.Ticks -ceq $owner.ticks}}
            for($i=0;$i -lt 100 -and (& $mine);$i++){Start-Sleep -Milliseconds 100}
            $left=& $mine
            if($left){$left.Kill();throw 'Excel remained'}
        }
    }
}
Invoke-ModeCase 'BackCheckVerdicts' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        foreach($case in @(@('売上は1,200億円です。','ok','問題なく伝わります'),@('売上は1,200億円です。CAUTIONCANARY','caution','伝わりますが、直せる点があります'),@('売上は1,200億円です。WRONGCANARY','wrong','誤りがあります'))){
            $r=Invoke-ModeJob /api/jobs/text @{text=$case[0];direction='auto';back_check=$true}
            Assert-Phase ($r.backCheck.verdict -ceq $case[1] -and $r.backCheck.verdictLabel -ceq $case[2] -and [bool]@($r.backCheck.issues).Count -eq ($case[1] -ne 'ok')) "verdict $($r.backCheck.verdict)"
        }
        # 控えの id からと、画面で直した訳文から。
        $done=Invoke-ModeJob /api/jobs/text @{text='売上は1,200億円です。';direction='auto'}
        $again=Invoke-ModeJob /api/jobs/backcheck @{id=$done.reviewId}
        Assert-ModeKeys $again 'status,resolvedDirection,backCheck,reviewId'
        Assert-Phase ($again.backCheck.verdict -ceq 'ok' -and $again.backCheck.text -match '1,200億円') 'back check by id'
        $edited=Invoke-ModeJob /api/jobs/backcheck @{text='売上は1,200億円です。';quotedTranslation='Sales are 1,300 oku.';direction='ja_to_en';unitMode='oku'}
        Assert-Phase ($edited.backCheck.verdict -ceq 'wrong' -and $edited.backCheck.issues[0] -match '1,300' -and $edited.backCheck.codes -contains 'numbers') "swapped number $($edited.backCheck.verdict) $($edited.backCheck.issues -join ' / ')"
        Assert-Phase (($edited|ConvertTo-Json -Depth 6) -notmatch '⟦|masked') 'mask exposed'
        # 30 件を超えた古い控えは期限切れになる。
        $null=1..30 | ForEach-Object {Invoke-ModeJob /api/jobs/backcheck @{text='売上';quotedTranslation='Sales'}}
        Assert-ModeFailure /api/jobs/backcheck @{id=$done.reviewId} review_expired 409
        Assert-ModeFailure /api/jobs/backcheck @{text='売上';quotedTranslation=' '} invalid_input
        Assert-ModePrompts '1,[23]00'
    }
}
Invoke-ModeCase 'Chat' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Invoke-ModeJob /api/jobs/chat @{message='売上1,200億円、前年比3.5%増を英語のメールで伝えたいです。50語以内で。';unitMode='bn';detailLevel='concise';history=@(@{role='user';text='見積は12,345円です。'},@{role='assistant';text='承知しました。12,345円ですね。'})}
        Assert-ModeKeys $r 'status,reply,sections'
        Assert-Phase ((@($r.sections | ForEach-Object kind) -join ',') -ceq 'prose,callout,prose' -and $r.sections[1].label -ceq '注意') 'sections'
        Assert-Phase ($r.reply -match '発言 3 件' -and $r.reply -match '1,200' -and $r.reply -match '3\.5' -and $r.reply -notmatch '⟦') "reply $($r.reply)"
        $prompt=@(Get-ModePrompts chat)[0]
        Assert-Phase ($prompt -match '五十語以内' -and $prompt -match '=> ⟦#[A-Z]{3}⟧bn') 'word count or amount table'
        Assert-ModePrompts '1,200|3\.5|12,345|50語'
        foreach($bad in @{message=' '},@{message='x';history='x'},@{message='x';history=@(@{role='system';text='x'})},@{message='x';detailLevel='max'}){Assert-Phase ((Send-ModeRequest /api/jobs/chat $bad).status -eq 400) 'invalid chat accepted'}
        Assert-ModeFailure /api/jobs/chat @{message=('あ'*8001)} text_too_long
    }
}
Invoke-ModeCase 'Learn' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Invoke-ModeJob /api/jobs/learn @{submode='correction';text="Thank you for the informations.`nI has 1,250 questions."}
        Assert-Phase ($r.revision -ceq "Thank you for the information.`nI have 1,250 questions." -and !$r.unchanged -and $r.language -ceq 'en' -and $r.cefr -ceq 'B1') "revision $($r.revision)"
        Assert-Phase ((@($r.scores | ForEach-Object key) -join ',') -ceq 'grammar,naturalness,tone,clarity' -and (@($r.scores | ForEach-Object score) -join ',') -ceq '3,2,4,3' -and $r.scores[0].label) 'four scores'
        $old=-join @($r.diff | Where-Object {$_.op -ne 'insert'} | ForEach-Object text)
        $new=-join @($r.diff | Where-Object {$_.op -ne 'delete'} | ForEach-Object text)
        Assert-Phase (($old -replace '\s','') -ceq ($r.original -replace '\s','') -and $new -ceq $r.revision -and @($r.diff | Where-Object {$_.op -eq 'delete'}).Count -ge 1) 'diff does not rebuild both texts'
        Assert-Phase (@($r.feedback).Count -eq 2 -and $r.feedback[1].mark -ceq 'bad' -and $r.feedback[1].phrase -ceq 'informations' -and $r.keyPhrases[0].phrase -ceq 'in advance') 'feedback'
        $r=Invoke-ModeJob /api/jobs/learn @{submode='correction';text='Please check the attached file.'}
        Assert-Phase ($r.revision -ceq 'Please check the attached file.' -and $r.cefr -ceq 'B1' -and $r.feedback[0].phrase -ceq 'check' -and ($r.scores.score -join ',') -ceq '3,2,4,3') 'inline lesson'
        Assert-Phase (($r.keyPhrases.phrase -join ',') -ceq 'attached file,check,review' -and ($r.keyPhrases.meaning -join ',') -ceq '添付ファイル,確認する,見直す') 'inline phrases'
        $r=Invoke-ModeJob /api/jobs/learn @{submode='explain';text='put off'}
        Assert-Phase ($r.summary -and @($r.keyPhrases).Count -eq 2 -and $r.keyPhrases[0].origin -and $r.keyPhrases[0].usage -and $r.keyPhrases[0].example -and $r.keyPhrases[0].exampleJa) 'explanation'
        $r=Invoke-ModeJob /api/jobs/learn @{submode='quiz_generate';topic='会議';level='beginner'}
        $next=Invoke-ModeJob /api/jobs/learn @{submode='quiz_generate';topic='会議';avoid=@($r.question)}
        Assert-Phase ($r.question -and $r.scene -and $r.hint -and $next.question -cne $r.question) 'quiz'
        foreach($case in @(@('I will send it by tomorrow.','correct'),@('I will send the informations.','close'),@('WRONGCANARY','incorrect'))){
            $g=Invoke-ModeJob /api/jobs/learn @{submode='quiz_grade';question=$r.question;answer=$case[0]}
            Assert-Phase ($g.result -ceq $case[1] -and $g.correct -eq ($case[1] -eq 'correct') -and $g.resultLabel -and $g.modelAnswer -and @($g.scores).Count -eq 4 -and $g.answer -ceq $case[0]) "grade $($g.result)"
        }
        Assert-ModePrompts '1,250'
        foreach($bad in @{submode='x';text='a'},@{submode='correction'},@{submode='quiz_grade';question='x'}){Assert-Phase ((Send-ModeRequest /api/jobs/learn $bad).status -eq 400) 'invalid lesson accepted'}
    }
}
Invoke-ModeCase 'TextFiles' {
    $utf8=[Text.UTF8Encoding]::new($false)
    $files=[ordered]@{
        'a.md'="# 設備投資の**報告**`n`n売上は1,200億円で、``営業利益`` は [資料](https://example.com/資料?a=1) を参照。`n`n| 項目 | 金額 |`n|---|---:|`n| 塗装 | 1,234億円 |`n`n``````js`nconst a = `"売上`";`n``````"
        'a.json'='{"title":"売上の報告","id":"sales_report","count":12,"nested":{"text":"売上は1,200億円\nです","url":"https://example.com/日本"}}'
        'a.html'='<!DOCTYPE html><html><head><title>業績の報告</title><script>var a="売上";</script></head><body><p class="x">売上は<strong>1,200億円</strong>でした。</p><img src="a.png" alt="売上の推移"></body></html>'
        'a.xml'='<?xml version="1.0" encoding="utf-8"?><root><msg id="売上">売上は 1,200億円 です</msg><n>12</n></root>'
        'b.xml'='<?xml version="1.0" encoding="utf-16"?><root><msg id="売上">売上は 1,200億円 です</msg><n>12</n></root>'
        'a.srt'="1`r`n00:00:01,000 --> 00:00:03,500`r`n売上は1,200億円です。`r`n`r`n2`r`n00:00:04,000 --> 00:00:05,000`r`n以上です。`r`n"
        'a.vtt'="WEBVTT`n`n00:01.000 --> 00:03.500 align:start`n<v 田中>売上は1,200億円です。`n"
        'a.txt'="１．概要`r`n`r`n・売上は1,200億円です。`r`n・2026年12月25日 第10号`r`n"
    }
    Invoke-TestHost $modesHost -TestApp $app -Check {
        foreach($name in $files.Keys){
            $r=Invoke-ModeJob /api/jobs/file @{name=$name;direction='auto';unitMode='oku';data=[Convert]::ToBase64String($utf8.GetBytes($files[$name]))}
            $out=$utf8.GetString([Convert]::FromBase64String($r.data))
            Assert-Phase ($r.textPreview.Trim() -ceq $out.Trim() -and $r.resolvedDirection -ceq 'ja_to_en' -and $out -match '1,200 oku') "$name $($out.Substring(0,[Math]::Min(80,$out.Length)))"
            switch -Wildcard ($name){
                '*.md' {Assert-Phase ($out -match '(?m)^# .*\*\*.+\*\*' -and $out.Contains('`営業利益`') -and $out.Contains('](https://example.com/資料?a=1)') -and $out.Contains("|---|---:|") -and $out.Contains('const a = "売上";')) 'markdown changed'}
                '*.json' {$j=$out|ConvertFrom-Json;Assert-Phase ($j.id -ceq 'sales_report' -and $j.count -eq 12 -and $j.nested.url -ceq 'https://example.com/日本' -and $j.title -notmatch '[ぁ-ん一-龠]' -and $j.nested.text.Contains("`n")) 'JSON changed'}
                '*.html' {Assert-Phase ($out.Contains('<script>var a="売上";</script>') -and $out -match '<p class="x">[^<]*<strong>1,200 oku</strong>[^<]*</p>' -and $out -match 'alt="[A-Z][^"]*"' -and $out -notmatch '<title>業績') 'HTML changed'}
                '*.xml' {$x=[xml]$out;Assert-Phase ($x.root.msg.id -ceq '売上' -and $x.root.n -ceq '12' -and $x.root.msg.'#text' -match '^[A-Z][a-z]+ .*1,200 oku') 'XML changed'}
                '*.srt' {Assert-Phase ($out.StartsWith("1`r`n00:00:01,000 --> 00:00:03,500`r`n") -and $out.Contains("`r`n`r`n2`r`n00:00:04,000 --> 00:00:05,000`r`n")) 'subtitle timing'}
                '*.vtt' {Assert-Phase ($out.StartsWith("WEBVTT`n`n00:01.000 --> 00:03.500 align:start`n<v 田中>")) 'WebVTT header'}
                '*.txt' {Assert-Phase ($out -match '\A1\. .+\r\n\r\n- .+\r\n- December 25, 2026 .+\r\n\z') "text layout $out"}
            }
        }
        foreach($bad in @(@{name='a.exe';data='AA=='},'file_type'),@(@{name='a.txt';data='AA==';style='none'},'style_not_found')){
            Assert-ModeFailure /api/jobs/file ($bad[0]+@{direction='auto';unitMode='oku'}) $bad[1]
        }
        $null=Invoke-ModeJob /api/jobs/file @{name='bad.txt';direction='auto';unitMode='oku';data=[Convert]::ToBase64String([byte[]](0,1,2,255,254,0,0,3))} invalid_text_file
    }
    Assert-Phase (!@(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -File -Recurse -ErrorAction SilentlyContinue).Count) 'temporary file remains'
}
Invoke-ModeCase 'NumberedHeadings' {
    # 行頭の番号や日付のように、伏せずに送る数が訳文に出ても、送信前の検査で止めない。
    $lines='１．概要','2. 背景','(3) 体制','2026年12月25日','第10号','三千台'
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Invoke-ModeJob /api/jobs/file @{name='a.csv';direction='ja_to_en';unitMode='oku';data=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($lines -join "`r`n"))} succeeded
        Assert-Phase (([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($r.data)) -split "`r`n").Count -eq 6) 'csv rows'
        foreach($style in 'full','business'){
            $r=Invoke-ModeJob /api/jobs/text @{text=($lines -join "`n");direction='ja_to_en';style=$style;unitMode='oku';back_check=$true} $(if($style -eq 'full'){'succeeded'}else{'completed'})
            Assert-Phase ($r.displayText.Trim() -and $r.backCheck.text.Trim()) "$style numbered lines"
        }
    }
}
Invoke-ModeCase 'Speech' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        foreach($language in 'ja','en'){
            $r=Send-ModeRequest /api/tts @{text=$(if($language -eq 'ja'){'売上は12億円です。'}else{'Sales were 12.'});lang=$language;rate='fast'}
            Assert-Phase ($r.status -eq 200 -and $r.data.available -is [bool]) "speech HTTP $($r.status)"
            if($r.data.available){
                $wave=[Convert]::FromBase64String($r.data.audioBase64)
                Assert-Phase ([Text.Encoding]::ASCII.GetString($wave,0,4) -ceq 'RIFF' -and [Text.Encoding]::ASCII.GetString($wave,8,4) -ceq 'WAVE' -and [BitConverter]::ToInt32($wave,4) -eq $wave.Length-8 -and $wave.Length -gt 10000) 'wave header'
            }else{Assert-Phase (!$r.data.PSObject.Properties['audioBase64']) 'audio without a voice'}
            Write-Host "speech $language available=$($r.data.available)"
        }
        Assert-ModeFailure /api/tts @{text=' ';lang='ja'} invalid_input
        Assert-ModeFailure /api/tts @{text='a';lang='fr'} invalid_options
        Assert-ModeFailure /api/tts @{text=('a'*4001);lang='en'} text_too_long
    }
}
Invoke-ModeCase 'PdfExport' {
    . "$app\src\WinRtPdfRenderer.ps1"
    Add-Type -AssemblyName System.Drawing
    $make={
        param($width,$height,$format)
        $bitmap=[Drawing.Bitmap]::new($width,$height)
        $draw=[Drawing.Graphics]::FromImage($bitmap)
        $font=[Drawing.Font]::new('Meiryo',20)
        $stream=[IO.MemoryStream]::new()
        try{
            if($format -eq 'Jpeg'){$draw.Clear([Drawing.Color]::White)}
            $draw.FillRectangle([Drawing.Brushes]::Navy,0,0,$width,40)
            $draw.DrawString('Sales 1,200',$font,[Drawing.Brushes]::Black,20,60)
            $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::$format)
            [Convert]::ToBase64String($stream.ToArray())
        }finally{$stream.Dispose();$font.Dispose();$draw.Dispose();$bitmap.Dispose()}
    }
    $pages=@(
        @{widthPt=595.276;heightPt=841.89;imageBase64=(& $make 600 850 Png)}
        @{widthPt=841.89;heightPt=595.276;imageBase64=(& $make 850 600 Jpeg)}
        @{widthPt=300;heightPt=200.5;imageBase64=(& $make 300 200 Png)}
    )
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Send-ModeRequest /api/pdf/export @{name='報告書.pdf';pages=$pages}
        Assert-Phase ($r.status -eq 200) "export HTTP $($r.status) $($r.body)"
        $pdf=[Convert]::FromBase64String($r.data.pdfData)
        $text=[Text.Encoding]::GetEncoding(28591).GetString($pdf)
        $boxes=@([regex]::Matches($text,'/MediaBox \[(.+?)\]') | ForEach-Object {$_.Groups[1].Value})
        Assert-Phase ($text.StartsWith('%PDF-1.4') -and ($boxes -join ';') -ceq '0 0 595.276 841.89;0 0 841.89 595.276;0 0 300 200.5') "media boxes $($boxes -join ';')"
        $table=[int][regex]::Match($text,'startxref\n(\d+)\n').Groups[1].Value
        $rows=[regex]::Matches($text.Substring($table),'(\d{10}) 00000 n ')
        for($i=0;$i -lt $rows.Count;$i++){Assert-Phase ($text.Substring([int]$rows[$i].Groups[1].Value).StartsWith("$($i+1) 0 obj")) "offset $i"}
        Assert-Phase ($rows.Count -ge 11 -and (Get-YakuPdfPageCount $pdf) -eq 3) "page count, objects $($rows.Count)"
        # 描かれた中身：上端は紺、余白は白。
        $png=@(ConvertTo-YakuPdfPng $pdf 72)[0]
        $stream=[IO.MemoryStream]::new($png)
        $shown=[Drawing.Bitmap]::new($stream)
        try{
            $top=$shown.GetPixel([int]($shown.Width/2),10)
            $side=$shown.GetPixel([int]($shown.Width/2),[int]($shown.Height/2))
            Assert-Phase ($top.B -gt 100 -and $top.R -lt 40 -and $side.R -gt 250 -and $side.G -gt 250) "pixels $top $side"
        }finally{$shown.Dispose();$stream.Dispose()}
        foreach($bad in @(@{pages=@()},'invalid_input'),@(@{pages=@(@{widthPt=0;heightPt=10;imageBase64='AA=='})},'invalid_input'),@(@{pages=@(@{widthPt=10;heightPt=10;imageBase64='AA=='})},'invalid_image'),
            @(@{pages=@(@{widthPt=10;heightPt=10;imageBase64=[Convert]::ToBase64String([Convert]::FromBase64String($pages[0].imageBase64)[0..99])})},'invalid_image')){
            Assert-ModeFailure /api/pdf/export $bad[0] $bad[1]
        }
    }
    Assert-Phase (!@(Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -Recurse -File | Where-Object {$_.Extension -in '.pdf','.png','.jpg'}).Count) 'exported pages stored'
}
Invoke-ModeCase 'HotkeyRegistration' {
    if(!('YakuV0.GlobalHotkey' -as [type])){Add-Type -Path "$app\src\GlobalHotkey.cs"}
    if(!('YakuTest.HotkeyPress' -as [type])){Add-Type -Namespace YakuTest -Name HotkeyPress -MemberDefinition '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool PostThreadMessage(uint thread,uint id,System.UIntPtr first,System.IntPtr second);'}
    $first=[YakuV0.GlobalHotkey]::new()
    try{
        if(!$first.Registered){Write-Host 'hotkey in use by another program';return}
        Assert-Phase (!$first.Take()) 'pressed at start'
        $thread=[YakuV0.GlobalHotkey].GetField('thread',[Reflection.BindingFlags]'NonPublic,Instance').GetValue($first)
        Assert-Phase ([YakuTest.HotkeyPress]::PostThreadMessage($thread,0x312,[UIntPtr]::Zero,[IntPtr]::Zero)) 'post press'
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while(!($taken=$first.Take()) -and $timer.Elapsed.TotalSeconds -lt 5){Start-Sleep -Milliseconds 20}
        Assert-Phase ($taken -and !$first.Take()) 'press not counted once'
        # 先に使われているキーは登録できないだけで、エラーにはならない。
        $second=[YakuV0.GlobalHotkey]::new()
        try{Assert-Phase (!$second.Registered -and !$second.Take()) 'registered twice'}finally{$second.Dispose()}
    }finally{$first.Dispose()}
    $again=[YakuV0.GlobalHotkey]::new()
    try{Assert-Phase $again.Registered 'not released'}finally{$again.Dispose()}
}
Invoke-ModeCase 'HotkeyCapture' {
    Invoke-TestHost $modesHost -TestApp $app -Check {
        $r=Send-ModeRequest /api/hotkey/poll $null GET
        Assert-ModeKeys $r.data 'triggered'
        Assert-Phase ($r.data.triggered -eq $false -and !(Send-ModeRequest /api/ready $null GET).data.hotkey) 'hotkey active without a window'
    }
    # 画面のある起動を、代わりの窓・キー・切り取りで動かす。
    Add-Type -AssemblyName System.Drawing
    . "$dev\tests\OcrFixtures.ps1"
    $image=New-OcrImage
    $capture=@{width=720;height=64;image=$image;boxes=@(@{x=4;y=6;w=120;h=24;text='売上'})}|ConvertTo-Json -Depth 4 -Compress
    $env:YAKU_OCR_CAPTURE=[regex]::Replace($capture,'[^\x00-\x7F]',{param($m) '\u{0:x4}' -f [int]$m.Value[0]})
    if(!('YakuV0.UiHttp' -as [type])){Add-Type -Path "$app\src\UiHttp.cs"}
    $server=[YakuV0.UiHttp]::new()
    $port=$server.Port
    $headers=@{'X-Yaku-Session'=$server.Token;Origin="http://127.0.0.1:$port";Referer="http://127.0.0.1:$port/"}
    $window=Start-Process "$PSHOME\powershell.exe" -ArgumentList '-NoProfile -Command Start-Sleep 90' -WindowStyle Hidden -PassThru
    Register-TestProcess $window.Id
    $keys=[hashtable]::Synchronized(@{press=$false;made=0;released=0})
    $shell=[powershell]::Create()
    try{
        [void]$shell.AddScript({
            param($App,$Dev,$Server,$Edge,$Keys)
            $ErrorActionPreference='Stop'
            foreach($module in 'InAppUpdate','Launcher','JobObject','Glossary','PdfPipeline','ScreenCapture','OcrPipeline','CustomStyles','JobRequests','TtsHelper','PdfExport','UiHost'){. "$App\src\$module.ps1"}
            . "$Dev\tests\TestCapture.ps1"
            function Start-YakuHotkey {
                $Keys.made++
                $fake=[pscustomobject]@{Registered=$true;Keys=$Keys}
                $fake | Add-Member ScriptMethod Take {if($this.Keys.press){$this.Keys.press=$false;$true}else{$false}}
                $fake | Add-Member ScriptMethod Dispose {$this.Keys.released++}
                $fake
            }
            Invoke-YakuUiHost $Server @{Version='0.0.0';Root=(Split-Path $App);AppRoot=$App;Transport='mock';UpdateModules=@();CaptureModules=@("$Dev\tests\TestCapture.ps1");WorkerModules=@("$Dev\tests\TestTranslator.ps1")} $Edge
        }).AddArgument($app).AddArgument($dev).AddArgument($server).AddArgument($window).AddArgument($keys)
        $task=$shell.BeginInvoke()
        Assert-Phase ((Send-ModeRequest /api/hotkey/poll $null GET).data.triggered -eq $false -and $keys.made -eq 1) 'hotkey not registered at start'
        $keys.press=$true
        $timer=[Diagnostics.Stopwatch]::StartNew()
        do{
            Start-Sleep -Milliseconds 100
            $shot=(Send-ModeRequest /api/hotkey/poll $null GET).data
            if($timer.Elapsed.TotalSeconds -gt 20){throw 'capture not delivered'}
        }until($shot.triggered)
        Assert-ModeKeys $shot 'triggered,width,height,image,boxes'
        Assert-Phase ($shot.width -eq 720 -and $shot.height -eq 64 -and $shot.image -ceq $image -and @($shot.boxes).Count -eq 1 -and $shot.boxes[0].text -ceq '売上' -and $shot.boxes[0].w -eq 120) 'capture payload'
        Assert-Phase ((Send-ModeRequest /api/hotkey/poll $null GET).data.triggered -eq $false) 'delivered twice'
        $null=Send-ModeRequest /api/settings @{globalHotkey='off'}
        Assert-Phase ($keys.released -eq 1) 'hotkey kept after switching off'
        $null=Send-ModeRequest /api/settings @{globalHotkey='on'}
        Assert-Phase ($keys.made -eq 2) 'hotkey not registered again'
        $null=Send-TestHttp /api/shutdown POST @{} $headers
        Assert-Phase ($task.AsyncWaitHandle.WaitOne(15000)) 'host did not stop'
        $null=$shell.EndInvoke($task)
        Assert-Phase ($keys.released -eq 2) 'hotkey not released at exit'
    }finally{
        $shell.Dispose()
        $server.Dispose()
        if(!$window.HasExited){$window.Kill();[void]$window.WaitForExit(30000)}
        $window.Dispose()
    }
}
