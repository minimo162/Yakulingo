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
# 方眼紙帳票の合成データ用の訳。原文の数値は # で書き、伏せ字を出てきた順に差し戻す。3 列目は言い直しで本当に短くなる訳。
$script:YakuTestForms=@(
    ,@('設備投資計画申請書','Capital Expenditure Plan Application Form','Capex Application')
    ,@('申請部署','Requesting Department','Dept.')
    ,@('生産技術部 設備計画グループ','Production Engineering Department, Equipment Planning Group','Production Eng., Equipment Planning')
    ,@('申請日','Application Date','Date')
    ,@('投資目的','Investment Purpose','Invest. Aim')
    ,@('申請金額','Requested Amount','Req. Amt.')
    ,@('老朽化した検査装置の更新による不良率低減','Reduce Defects by Replacing Aging Inspection Equipment','Old Equipment Renewal')
    ,@('投資区分','Investment Category','Category')
    ,@('老朽設備の更新および能力増強','Replacement of Aging Equipment and Expansion of Production Capacity','Equipment Renewal and Expansion')
    ,@('承認番号','Approval Number','Approval No.')
    ,@('１．投資の目的および期待される効果について','⟦1⟧. Purpose of the Investment and Expected Effects','⟦1⟧. Purpose and Expected Effects')
    ,@('費用内訳','Cost Breakdown','Costs')
    ,@('塗装ロボット本体および制御装置一式','Painting Robot Main Units and Complete Set of Control Equipment','Painting Robots and Control Equipment')
    ,@('据付工事費および試運転調整費','Installation Work Cost and Commissioning Adjustment Cost','Installation and Commissioning')
    ,@('既存設備の撤去費用および産業廃棄物処理費','Existing Equipment Removal Cost and Industrial Waste Disposal Cost','Removal and Waste Disposal')
    ,@('予備品購入費','Spare Parts Purchase Cost','Spare Parts')
    ,@('合計','Total','Total')
    ,@('当初予算の範囲内で対応する','To Be Covered within the Initial Budget','Within Initial Budget')
    ,@('経理部受付','Received by the Accounting Department','Accounting')
    ,@('※ 上記の金額には消費税および地方消費税を含まない。詳細な見積書は別紙を参照のこと。','* The amounts above do not include consumption tax or local consumption tax. For the detailed quotation, please refer to the attached sheet.','* Amounts do not include consumption taxes. See the attached quotation.')
    ,@('月次業績報告書','Monthly Business Performance Report','Monthly Report')
    ,@('報告部門','Reporting Division','Division')
    ,@('項目','Item Description','Item')
    ,@('当月実績','Actual Results for the Current Month','Actual')
    ,@('当月計画','Planned Figures for the Current Month','Plan')
    ,@('差異','Difference from the Plan','Variance')
    ,@('差異の主な要因および今後の対応方針','Main Reasons for the Differences and Future Response Policy','Main Reasons and Actions')
    ,@('原材料価格の上昇を販売価格へ転嫁できなかったため','Because the increase in raw material prices could not be passed on to selling prices.','Raw material price increases were not passed on.')
    ,@('海外営業統括部','Overseas Sales Management Division','Overseas Sales')
    ,@('確認欄','Confirmation Column','Checked')
    ,@('次回の報告では、在庫の削減状況をあわせて報告すること。','In the next report, the status of inventory reduction must also be reported together.','The next report must also cover inventory reduction.')
)
$script:YakuTestShortWords=@{Department='Dept.';Division='Div.';Management='Mgmt.';Application='Appl.';Equipment='Equip.';Production='Prod.';Number='No.';Quantity='Qty.';Amount='Amt.';Approximately='Approx.';Information='Info.';Description='Desc.'}
function ConvertTo-YakuTestTokens([string]$Template,[object[]]$Tokens){
    # ⟦1⟧ は原文にある数字そのもの、# は伏せ字の順番。
    $queue=[Collections.Queue]::new($Tokens)
    [regex]::Replace($Template.Replace('⟦1⟧','1'),'#',{if($queue.Count){$queue.Dequeue()}else{'#'}})
}
function ConvertTo-YakuTestEnglish([string]$Text){
    $pattern='⟦#[A-Z]{3}⟧'
    $tokens=@([regex]::Matches($Text,$pattern)|ForEach-Object {$_.Value})
    $plain=[regex]::Replace($Text,$pattern,'#')
    foreach($form in $script:YakuTestForms){if($form[0] -ceq $plain){return ConvertTo-YakuTestTokens $form[1] $tokens}}
    $out=[regex]::Replace($Text,'(\d{4})年(\d{1,2})月(\d{1,2})日',{param($m) [datetime]::new([int]$m.Groups[1].Value,[int]$m.Groups[2].Value,[int]$m.Groups[3].Value).ToString('MMMM d, yyyy',[Globalization.CultureInfo]::InvariantCulture)})
    foreach($form in $script:YakuTestForms | Sort-Object {$_[0].Length} -Descending){if($form[0] -notmatch '#|１'){$out=$out.Replace($form[0],' '+$form[1]+' ')}}
    $words='Planned','Equipment','Review','Item','Regional','Production','Schedule','Material','Quality','Improvement','Operating','Summary'
    # 知らない語は、原文 2 文字につき 1 語の英語らしい長さの語で埋める。
    $out=[regex]::Replace($out,'[ぁ-ヿ一-龯々〆]+',{
        param($m)
        $n=[Math]::Max(1,[int][Math]::Ceiling($m.Length/2))
        $seed=0
        foreach($ch in $m.Value.ToCharArray()){$seed=($seed*31+[int]$ch)%9973}
        ' '+((0..($n-1)|ForEach-Object {$words[($seed+$_*5)%$words.Count]}) -join ' ')+' '
    })
    foreach($pair in @('、',', '),@('。','. '),@('※','* '),@('・',' '),@('（',' ('),@('）',') '),@('　',' ')){$out=$out.Replace($pair[0],$pair[1])}
    ([regex]::Replace($out,'[ \t]+',' ') -replace ' ([,.)])','$1' -replace '(?m)^ | $','').Trim()
}
function ConvertTo-YakuTestShort([string]$Text,[int]$Max){
    $pattern='⟦#[A-Z]{3}⟧'
    $tokens=@([regex]::Matches($Text,$pattern)|ForEach-Object {$_.Value})
    $plain=[regex]::Replace($Text,$pattern,'#')
    foreach($form in $script:YakuTestForms){if($form[1].Replace('⟦1⟧','1') -ceq $plain){return ConvertTo-YakuTestTokens $form[2] $tokens}}
    $words=@($Text -split ' ' | ForEach-Object {if($script:YakuTestShortWords.ContainsKey($_)){$script:YakuTestShortWords[$_]}else{$_}})
    # 後ろの語から落とす。伏せ字・書式の目印・否定・条件・比較の語は残す。
    for($i=$words.Count-1;$i -gt 0 -and ($words -join ' ').Length -gt $Max;$i--){
        if($words[$i] -notmatch '⟦|⟪|\d|%|[*(]|^(?:not|no|only|if|unless|excl\.?|excluding|except|over|under|above|below|than|least|most|exceed\w*|including|incl\.?|without|never)$'){
            $words=@($words[0..($i-1)])+@(if($i+1 -lt $words.Count){$words[($i+1)..($words.Count-1)]})
        }
    }
    $words -join ' '
}
function Add-YakuTestTurn([string]$Line){
    [IO.File]::AppendAllText("$env:TEMP\grid-turns.txt","$Line`n")
}
if((Get-Command Open-YakuExcel -CommandType Function -ErrorAction SilentlyContinue) -and ${function:Open-YakuExcel} -notmatch 'Open-YakuTestExcel'){
    # 起動した Excel の PID と開始時刻を控える。テストの最後に、1 つも残っていないことを確かめる。
    Set-Item function:Open-YakuTestExcel ${function:Open-YakuExcel}
    function Open-YakuExcel {
        $excel=Open-YakuTestExcel
        if($excel){[IO.File]::AppendAllText("$env:TEMP\excel.txt","$($excel.guard.Id) $((Get-Process -Id $excel.guard.Id).StartTime.Ticks)`n")}
        $excel
    }
}
function Invoke-YakuTestGridTurn($Client,[string]$Prompt,[string[]]$Attachments){
    # 方眼紙帳票の 4 種類の依頼（翻訳・言い直し・画像チェック・書き直し）。ほかの依頼では何も返さない。
    # 返事を待つ間に隠れた Excel を残すと、利用者が開いたブックがそこへ入ってしまう。
    $grid=Get-Variable run -ValueOnly -ErrorAction SilentlyContinue
    if($grid -is [hashtable] -and $grid['excel']){throw 'Excel is open while waiting'}
    if($Prompt.Contains('[[TASK:layout_check]]')){
        $root=[IO.Path]::GetFullPath("$env:YAKULINGO_V0_DATA_ROOT\tmp\xlsx\")
        if(!$Attachments.Count){throw 'missing layout images'}
        foreach($file in $Attachments){
            $path=[IO.Path]::GetFullPath($file)
            if(!$path.StartsWith($root,[StringComparison]::OrdinalIgnoreCase) -or $path.Substring($root.Length) -cnotmatch '^[a-f0-9]{32}\\check-\d{2}\.png$'){throw 'layout attachment path'}
            if([BitConverter]::ToString([IO.File]::ReadAllBytes($path),0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw 'invalid PNG'}
        }
        foreach($line in [regex]::Matches($Prompt,'(?m)^\[\[ID:\d+\]\] \[sheet=[^\r\n]*? \| addr=\S+\] ([^\r\n]*)')){if($line.Groups[1].Value -match '[0-9０-９]'){throw 'digits in layout list'}}
        Add-YakuTestTurn "vision images=$($Attachments.Count)"
        $seen=@([IO.File]::ReadAllLines("$env:TEMP\grid-turns.txt") | Where-Object {$_ -like 'vision *'}).Count
        $Client.Turns.Add(@{Kind='layout_check';Prompt=$Prompt;Glossary='';Translation=''})
        switch($env:YAKU_GRID_SCENARIO){
            'vision-flag' {if($seen -eq 1){return "[[OVERFLOW:1]]`n[[OVERFLOW:2]]"}}
            'vision-broken' {return 'The layout looks fine to me.'}
            'vision-timeout' {throw 'timeout'}
        }
        return '[[LAYOUT_OK]]'
    }
    if($Prompt.Contains('[[TASK:shorten_fit]]')){
        $rows=[regex]::Matches($Prompt,'(?ms)^(\[\[ID:\d+\]\]) \[role=\w+ \| max=(\d+)\]\r?\n\[\[SOURCE\]\] .*?\r?\n\[\[CURRENT\]\] (.+?)(?=\r?\n\[\[ID:|\r?\n\r?\n(?:OUTPUT FORMAT|出力形式))')
        if(!$rows.Count){throw 'invalid prompt'}
        Add-YakuTestTurn "shorten items=$($rows.Count)"
        $Client.Turns.Add(@{Kind='shorten';Prompt=$Prompt;Glossary='';Translation=''})
        if($env:YAKU_GRID_SCENARIO -eq 'shorten-timeout'){throw 'timeout'}
        return @(foreach($row in $rows){$row.Groups[1].Value+' '+(ConvertTo-YakuTestShort $row.Groups[3].Value ([int]$row.Groups[2].Value))}) -join "`n"
    }
    if($Prompt -cmatch '(?m)^6\. Use at most (\d+) characters in total' -and $Prompt -cmatch '(?ms)^CURRENT TRANSLATION\r?\n(.+?)\r?\n\r?\nOUTPUT FORMAT'){
        $current=$Matches[1]
        $max=[int][regex]::Match($Prompt,'(?m)^6\. Use at most (\d+) characters').Groups[1].Value
        Add-YakuTestTurn 'shorten items=1'
        $short=ConvertTo-YakuTestShort $current $max
        $Client.Turns.Add(@{Kind='shorten';Prompt=$Prompt;Glossary='';Translation=$short})
        return "[[ID:1]] $short"
    }
    if($Prompt.Contains('[[TASK:rewrite_cell]]') -and $Prompt -cmatch '(?ms)^\[\[CURRENT\]\]\r?\n(.+?)\r?\n\r?\n出力形式'){
        $current=$Matches[1]
        Add-YakuTestTurn 'rewrite'
        $Client.Turns.Add(@{Kind='rewrite';Prompt=$Prompt;Glossary='';Translation=$current})
        return "[[ID:1]] Revised $current"
    }
    # 文字数の目安（max=N）が付くのは方眼紙帳票の翻訳だけ。同じ帳票を体裁の調整なしで訳すときも、同じ長さの訳を返す。
    $rows=[regex]::Matches($Prompt,'(?ms)^(\[\[ID:\d+\]\]) \[(sheet=[^\r\n]*?)\] (.+?)(?=\r?\n\[\[ID:|\r?\n\r?\n(?:OUTPUT FORMAT|出力形式))')
    if(!$rows.Count -or !@($rows | Where-Object {$_.Groups[2].Value -cmatch ' \| max=\d+$' -or $_.Groups[3].Value -cin '設備投資計画申請書','月次業績報告書'}).Count){return}
    Add-YakuTestTurn "translate items=$($rows.Count)"
    $Client.Turns.Add(@{Kind='translate';Prompt=$Prompt;Glossary='';Translation=''})
    $japanese=$Prompt -cmatch '(?m)^出力形式'
    @(foreach($row in $rows){$row.Groups[1].Value+' '+$(if($japanese){ConvertTo-YakuTestJapanese $row.Groups[3].Value}else{ConvertTo-YakuTestEnglish $row.Groups[3].Value})}) -join "`n"
}
# [[TASK:…]] で始まる依頼（文体つきの翻訳・調整・質問・別の訳・3 段階の戻し訳・チャット・学習）への決まった応答。
function ConvertTo-YakuTestJapanese([string]$Text){
    # 伏せ字・書式の目印・大文字だけの目印語は残し、ほかの英語を日本語に置き換える。
    -join @(foreach($piece in [regex]::Split($Text,'(⟦#[A-Z]{3}⟧|⟪/?s\d+⟫)')){
        if($piece -match '^[⟦⟪]'){$piece;continue}
        $out=$piece.Replace('Operating Profit','営業利益').Replace('Sales','売上').Replace(' oku','億円').Replace(' k units','千台').Replace(' k yen','千円')
        [regex]::Replace($out,"[A-Za-z][A-Za-z']*(?: [A-Za-z][A-Za-z']*)*",{param($m) if($m.Value -cmatch '^(?:[A-Z]{5,}|bn)$'){$m.Value}else{'試訳'}})
    })
}
function Get-YakuTestBlock([string]$Prompt,[string]$Name){
    # [[NAME]] の次の行から、空行をはさんで次の見出しが来るまで。
    [regex]::Match($Prompt,"(?ms)^\[\[$Name\]\]\r?\n(.*?)(?=\r?\n\r?\n(?:\[\[[A-Z]+\]\]\r?\n|出力形式))").Groups[1].Value
}
function Get-YakuTestModeReply([string]$Task,[string]$Prompt){
    $source=Get-YakuTestBlock $Prompt SOURCE
    $current=Get-YakuTestBlock $Prompt CURRENT
    $request=Get-YakuTestBlock $Prompt REQUEST
    $lesson="[[SCORE:grammar]] 3`n[[SCORE:naturalness]] 2`n[[SCORE:tone]] 4`n[[SCORE:clarity]] 3`n"
    switch($Task){
        'translate' {
            $english=$Prompt -cmatch '日本語から英語へ翻訳'
            $tone=if($Prompt.Contains('STYLECANARY')){'Custom: '}elseif($Prompt.Contains('肩の力の抜けた')){'Hey, '}elseif($Prompt.Contains('格式のある')){'Dear all, '}else{''}
            $lines=@(foreach($row in [regex]::Matches($Prompt,'(?ms)^(\[\[ID:\d+\]\]) (.*?)(?=\r?\n\[\[ID:\d+\]\] |\r?\n\r?\n出力形式)')){
                $row.Groups[1].Value+' '+$tone+$(if($english){ConvertTo-YakuTestEnglish $row.Groups[2].Value}else{ConvertTo-YakuTestJapanese $row.Groups[2].Value})
            })
            $notes='Sales | 決算の「売上」は Sales と訳します。','Operating Profit | 会計で定着した訳です。','Result | 前の文との続きを示します。'
            $wanted=if($Prompt.Contains('一つか二つ')){1}elseif($Prompt.Contains('二つか三つ')){2}elseif($Prompt.Contains('三つか四つ')){3}else{0}
            for($i=0;$i -lt $wanted;$i++){$lines+="[[NOTE:$($i+1)]] $($notes[$i])"}
            return $lines -join "`n"
        }
        'snippet_fit' {
            # 前後の説明や書き写しがあっても読めるように、文脈欄つきの行から訳す。知らない語の長さは帳票の訳と同じ規則になる。
            $english=$Prompt -cmatch '日本語から英語へ'
            return "Sure.`n"+(@(foreach($row in [regex]::Matches($Prompt,'(?ms)^(\[\[ID:\d+\]\]) \[role=\w+ \| max=\d+\] (.*?)(?=\r?\n\[\[ID:\d+\]\] |\r?\n\r?\n出力形式)')){
                $text=$row.Groups[2].Value
                if($text.Contains('BROKENCELL')){continue}
                $row.Groups[1].Value+' '+$(if($text -ceq '数式風'){'- Formula Like'}elseif($english){ConvertTo-YakuTestEnglish $text}else{ConvertTo-YakuTestJapanese $text})
            }) -join "`n")
        }
        'back_translate' {
            $text=[regex]::Match($Prompt,'(?ms)^\[\[ID:1\]\] (.*?)(?=\r?\n\r?\n出力形式)').Groups[1].Value
            return '[[ID:1]] '+$(if($Prompt -cmatch '日本語へ直訳'){ConvertTo-YakuTestJapanese $text}else{ConvertTo-YakuTestEnglish $text})
        }
        'compare' {
            if($source.Contains('WRONGCANARY')){return "[[VERDICT:wrong]]`n[[ISSUE]] 「WRONGCANARY」の訳が原文と逆の意味です。肯定の文に直してください。"}
            if($source.Contains('CAUTIONCANARY')){return "[[VERDICT:caution]]`n[[ISSUE]] 「CAUTIONCANARY」は社内用語なので、説明を添えると伝わります。`n[[ISSUE]] 文末の調子が原文より強めです。"}
            return '[[VERDICT:ok]]'
        }
        'refine' {
            $text=if($request.Contains('箇条書き')){@($current -split '\. ' | ForEach-Object {'・'+$_}) -join "`n"}else{'Revised '+$current}
            return "[[ID:1]] $text`n[[NOTE:1]] 全体 | ご依頼に合わせて言い回しを直しました。"
        }
        'ask' {return "[[SECTION:prose]] 「$(@($current -split '\r?\n')[0])」は、原文の意味に合う訳です。`n`n・主語をそろえています。`n・金額の単位を保っています。`n[[SECTION:callout|ヒント]] 社外向けには、もう少し丁寧な言い方もできます。"}
        'alternatives' {
            $base=if($Prompt.Contains('日本語の原文に対する')){ConvertTo-YakuTestEnglish $source}else{ConvertTo-YakuTestJapanese $source}
            return "[[ALT:1]] In short, $base`n[[NOTE:1]] 要点を先に伝える言い方です。`n[[ALT:2]] Put simply, $base`n[[NOTE:2]] くだけた場面に合います。`n[[ALT:3]] As reported, $base`n[[NOTE:3]] 報告書に合います。"
        }
        'chat' {
            $message=[regex]::Match($Prompt,'(?s).*\[\[USER\]\]\r?\n(.*?)\r?\n\r?\n出力形式').Groups[1].Value
            $turns=[regex]::Matches($Prompt,'(?m)^\[\[(?:USER|ASSISTANT)\]\]\r?$').Count
            $numbers=@([regex]::Matches($message,'⟦#[A-Z]{3}⟧') | ForEach-Object {$_.Value}) -join '、'
            return "[[SECTION:prose]] 発言 $turns 件をふまえて答えます。数値は $numbers です。`n`n・一つ目の案`n・二つ目の案`n[[SECTION:callout|注意]] 送る前に宛先を確かめてください。`n[[SECTION:prose]] 以上です。"
        }
        'learn_correction' {
            $text=Get-YakuTestBlock $Prompt TEXT
            if($text -ceq 'Please check the attached file.'){
                return ($lesson -replace '\s+',' ')+'[[LEVEL]] B1 [[VERDICT]] 自然です。 [[FEEDBACK:good]] check | 適切です。 [[REVISION]] Please check the attached file.[[SUGGESTION]] Please review the attachment. [[PHRASE:覚えておきたい語句]] attached file | 添付ファイル [[PHRASE]] check | 確認する [[PHRASE:review]] 見直す YAKULINGO_END:mock'
            }
            $fixed=$text.Replace('informations','information').Replace('I has','I have')
            return $lesson+"[[LEVEL]] B1`n[[VERDICT]] 意味はよく伝わります。`n[[FEEDBACK:good]] Thank you | 丁寧な書き出しです。`n[[FEEDBACK:bad]] informations | information は数えられない名詞なので s を付けません。`n[[REVISION]] $fixed`n[[SUGGESTION]] $fixed Thanks in advance.`n[[PHRASE:in advance]] 「前もって」という意味で、依頼の結びに使います。"
        }
        'learn_explain' {return "[[SUMMARY]] 期限を先へ延ばすときの言い方です。`n[[PHRASE:put off]]`n[[MEANING]] 延期する`n[[ORIGIN]] put（置く）と off（離して）を合わせた言い方です。`n[[USAGE]] postpone よりくだけた場面で使います。`n[[EXAMPLE]] We put off the meeting.`n[[EXAMPLE_JA]] 会議を延期しました。`n[[PHRASE:postpone]]`n[[MEANING]] 延期する`n[[ORIGIN]] ラテン語で「後ろに置く」という意味の語から来ています。`n[[USAGE]] 改まった文書で使います。`n[[EXAMPLE]] The launch was postponed.`n[[EXAMPLE_JA]] 発売は延期されました。"}
        'learn_quiz' {
            $first='会議の日程を変更してもよろしいでしょうか。'
            return "[[SCENE]] 取引先へのメールです。`n[[QUESTION]] $(if((Get-YakuTestBlock $Prompt AVOID).Contains($first)){'資料は明日までにお送りします。'}else{$first})`n[[HINT]] 相手の都合をたずねる丁寧な形を考えてみましょう。"
        }
        'learn_grade' {
            $answer=Get-YakuTestBlock $Prompt ANSWER
            $grade=if($answer.Contains('WRONGCANARY')){'incorrect'}elseif($answer.Contains('informations')){'close'}else{'correct'}
            return "[[RESULT:$grade]]`n$lesson[[VERDICT]] 言いたいことが伝わる答えです。`n[[FEEDBACK:good]] Could we | 丁寧な依頼の形です。`n[[REVISION]] $($answer.Replace('informations','information'))`n[[MODEL]] Could we reschedule the meeting?`n[[PHRASE:reschedule]] 「日程を変更する」という意味です。"
        }
        default {throw 'invalid prompt'}
    }
}
function Invoke-YakuTestModeTurn($Client,[string]$Prompt){
    if($Prompt -cnotmatch '\A\[\[TASK:([a-z_]+)\]\]'){return}
    $task=$Matches[1]
    if($Prompt -match '\{\{'){throw 'unfilled prompt'}
    [IO.File]::AppendAllText("$env:TEMP\mode-turns.txt",(@{task=$task;prompt=$Prompt}|ConvertTo-Json -Compress)+"`n")
    $before=@($Client.Turns | Where-Object {$_.Kind -ceq $task}).Count
    $reply=Get-YakuTestModeReply $task $Prompt
    switch($env:YAKU_MODE_SCENARIO){
        # 目印の無い応答。garbled は 1 回目だけ、broken は毎回。
        'garbled' {if(!$before){$reply='Sure, here is what you asked for.'}}
        'broken' {$reply='Sure, here is what you asked for.'}
        # 実際の画面の応答と同じように、空行と行頭の印が消えた形。
        'flatten' {$reply=[regex]::Replace([regex]::Replace($reply,'(\r?\n)[ \t]*(?:\r?\n)+','$1'),'(?m)^(\[\[[^\]]+\]\] )?[ \t]*(?:[-*]|\d{1,2}\.)[ \t]+','$1')}
        'number' {if($task -eq 'translate'){$reply+=' 987'}}
        'back-timeout' {if($task -eq 'back_translate'){throw 'timeout'}}
        'delay' {
            $timer=[Diagnostics.Stopwatch]::StartNew()
            while(!$Client.Cancel -and ![IO.File]::Exists("$env:TEMP\release")){
                if($timer.Elapsed.TotalSeconds -gt 20){throw 'timeout'}
                Start-Sleep -Milliseconds 25
            }
            if($Client.Cancel){throw 'cancelled'}
        }
    }
    $Client.Turns.Add(@{Kind=$task;Prompt=$Prompt;Glossary='';Translation=$reply})
    $reply
}
function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
    if($Client.Cancel){throw 'cancelled'}
    if($Client.Anchor -and $Client.Anchor.Phase -eq 'signin_required'){throw 'signin_required'}
    if(!$Prompt.Contains("YAKULINGO_END:$RequestId")){throw 'missing end marker'}
    $grid=Invoke-YakuTestGridTurn $Client $Prompt $Attachments
    if($grid){return $grid}
    $mode=Invoke-YakuTestModeTurn $Client $Prompt
    if($mode){return $mode}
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
            if($line -cmatch '^(?:・|- )(.+?) => (.+)$'){$translated=$translated.Replace($Matches[1],$Matches[2])}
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
