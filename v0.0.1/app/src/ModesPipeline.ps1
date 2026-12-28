# ModesPipeline.ps1 — 翻訳（文体・訳注・別の訳・調整・質問・戻し訳の判定）、チャット、学習の依頼。
# 原文・訳文・指示・会話のどれも、数値を伏せて検査を通したものだけを外部へ送る。

$script:YakuModeLanguages=@{ja_to_en=@('日本語','英語');en_to_ja=@('英語','日本語')}
$script:YakuVerdictLabels=@{ok='問題なく伝わります';caution='伝わりますが、直せる点があります';wrong='誤りがあります'}
$script:YakuLogicMessages=@{
    taxExcluded='原文の税抜に当たる表現が、訳文に見当たりません。'
    taxIncluded='原文の税込に当たる表現が、訳文に見当たりません。'
    negation='原文の否定（ない・未達など）に当たる語が、訳文に見当たりません。'
    condition='原文の条件（場合・限りなど）に当たる語が、訳文に見当たりません。'
    comparison='原文の比較（以上・未満など）に当たる語が、訳文に見当たりません。'
    exclusion='原文の除外（除く・以外など）に当たる語が、訳文に見当たりません。'
}
$script:YakuMannerRules=@{
    natural='意味と含みをすべて保ったうえで、{0}として自然な言い回しと語順を優先してください。'
    literal='原文の語句と文の組み立てにできるだけ沿ってください。文をまとめたり分けたりせず、言い換えは文法のうえで必要なところだけにしてください。'
}
$script:YakuNoteCounts=@{concise='一つか二つ';standard='二つか三つ';detailed='三つか四つ'}
$script:YakuDetailRules=@{
    concise='要点だけを短く書いてください。'
    standard='必要な説明を添えて、読みやすい長さにまとめてください。'
    detailed='理由、背景、使い分けの例も含めて、くわしく書いてください。'
}
$script:YakuLevelNames=@{beginner='初級（A2〜B1）';intermediate='中級（B1〜B2）';advanced='上級（C1〜C2）'}
$script:YakuScoreLabels=[ordered]@{grammar='文法・語法';naturalness='自然な表現';tone='トーン';clarity='伝わりやすさ'}

# ---- 言語と文の分け方
function Resolve-YakuDirection([AllowNull()][string]$Text,[string]$Direction='auto'){
    if($Direction -cin 'ja_to_en','en_to_ja'){return $Direction}
    $japanese=[regex]::Matches([string]$Text,'[぀-ヿ㐀-䶿一-鿿々〆ｦ-ﾟ]').Count
    $latin=[regex]::Matches([string]$Text,'[A-Za-z]').Count
    if($latin -and $japanese/($japanese+$latin) -lt 0.15){'en_to_ja'}else{'ja_to_en'}
}
function Split-YakuLongText([string]$Text,[int]$Limit=3000){
    # 空行・改行・文末・読点や空白の順に切れ目を探し、Limit 文字以内に分ける。text と after をつなぐと元の文に戻る。
    $rest=$Text
    while($rest.Length -gt $Limit){
        $head=$rest.Substring(0,$Limit)
        $end=0
        foreach($pattern in '\r?\n[ \t　]*\r?\n','\r?\n','(?<=[。！？!?])|(?<=．)(?![０-９0-9])|(?<=[.!?])\s','(?<=[、，；;])|(?<=,)(?![0-9])|\s'){
            foreach($found in [regex]::Matches($head,$pattern)){if($found.Index -ge $Limit*0.3){$end=$found.Index}}
            if($end){break}
        }
        if(!$end){
            # 切れ目が無いときは、語・数・サロゲートの途中を避けて切る。
            $end=$Limit
            while($end -gt $Limit-60 -and ([char]::IsLowSurrogate($rest[$end]) -or ($rest.Substring($end-1,2) -match '\A[\w.,%⟦⟧#]{2}\z' -and $rest.Substring($end-1,2) -match '[A-Za-z0-9０-９]'))){$end--}
            if([char]::IsLowSurrogate($rest[$end])){$end--}
        }
        $space=[regex]::Match($rest.Substring($end),'\A\s*').Value
        [pscustomobject]@{text=$rest.Substring(0,$end);after=$space}
        $rest=$rest.Substring($end+$space.Length)
    }
    if($rest){[pscustomobject]@{text=$rest;after=''}}
}
function Split-YakuPairs([string]$Source,[string]$Target,[int]$Limit=3000){
    # 長い原文と訳文を、段落（または行）の数がそろうときだけ同じ切れ目で分ける。
    if($Source.Length -le $Limit -and $Target.Length -le $Limit*3){return [pscustomobject]@{source=$Source;target=$Target;after=''}}
    foreach($break in '\r?\n[ \t　]*(?:\r?\n[ \t　]*)+','\r?\n'){
        $left=[regex]::Split($Source,$break)
        $right=[regex]::Split($Target,$break)
        if($left.Length -lt 2 -or $left.Length -ne $right.Length){continue}
        if(@($left | Where-Object {$_.Length -gt $Limit*2}).Count){continue}
        $gaps=[regex]::Matches($Target,$break)
        $from=0
        for($i=1;$i -le $left.Length;$i++){
            if($i -lt $left.Length -and ($left[$from..$i] -join "`n`n").Length -le $Limit){continue}
            $joint=if($break -eq '\r?\n'){"`n"}else{"`n`n"}
            [pscustomobject]@{source=($left[$from..($i-1)] -join $joint);target=($right[$from..($i-1)] -join $joint);after=$(if($i -lt $left.Length){$gaps[$i-1].Value}else{''})}
            $from=$i
        }
        return
    }
    if($Source.Length+$Target.Length -gt 12000){throw 'text_too_long'}
    [pscustomobject]@{source=$Source;target=$Target;after=''}
}
function Restore-YakuLineLayout([string]$Source,[string]$Translated){
    # 応答の表示では、空行・字下げ・箇条書きの印が消えることがある。行の対応が取れるときだけ、原文のものを戻す。
    $before=[regex]::Split($Source,'\r\n?|\n')
    $after=@([regex]::Split($Translated,'\r\n?|\n') | Where-Object {$_.Trim()})
    if(@($before | Where-Object {$_.Trim()}).Count -ne $after.Count){return $Translated}
    $i=0
    @(foreach($line in $before){
        if(!$line.Trim()){'';continue}
        $text=$after[$i]
        $i++
        $lead=[regex]::Match($line,'\A([ \t]*)((?:(?:[-*+]|\d{1,3}[.)]|#{1,6}|>)[ \t]+)?)')
        if($lead.Groups[2].Value -and $text -notmatch '\A\s*(?:[•・▪]|(?:[-*+]|\d{1,3}[.)]|#{1,6}|>)[ \t])'){$text=$lead.Groups[2].Value+$text.TrimStart()}
        if($text -match '\A[ \t]'){$text}else{$lead.Groups[1].Value+$text}
    }) -join "`n"
}

# ---- 数値を伏せた文
function New-YakuMaskBook {@{Map=@{};Next=1;Masked=''}}
function Add-YakuMaskedText($Book,[AllowNull()][string]$Text,[switch]$Instruction){
    # 同じ値には同じ伏せ字を使う。Instruction は「50字以内で」のような分量の数字を、先に語へ直す。
    if($Instruction){$Text=ConvertTo-YakuCountWords $Text}
    $joined=Join-YakuMaskedText -Text $Text -Map $Book.Map -NextIndex $Book.Next -Masked $Book.Masked
    $Book.Map=$joined.Map
    $Book.Next=$joined.NextIndex
    $Book.Masked=($Book.Masked+"`n"+$joined.Text).Trim()
    $joined.Text
}
function Add-YakuSourceItem($Book,[string]$Text,$Direction,$UnitMode,[string]$Context=''){
    # 原文を単位換算して伏せる。英語の円建て金額は、AI に桁を計算させないよう先に億円へ直す。
    $item=New-YakuMaskedItem -Id 1 -Text $Text -Direction $Direction -UnitMode $UnitMode -Role body -CtxText $Context -StartIndex $Book.Next
    $Book.Map=$Book.Map+$item.Map
    $Book.Next=$item.NextIndex
    $item
}
function Add-YakuTranslation($Book,$Item,[string]$Text){
    # 画面から届いた訳文を伏せる。原文と同じ値は同じ伏せ字に、原文で伏せずに送る数（日付など）はそのままにする。
    $joined=Join-YakuMaskedText -Text $Text -Map $Item.Map -NextIndex $Book.Next -Masked $Item.Masked
    $sent=Get-YakuSentNumbers $Item.Masked
    $out=$joined.Text
    foreach($token in @($joined.Map.Keys)){
        if($Item.Map.ContainsKey($token)){continue}
        $plain=$out.Replace($token,$joined.Map[$token])
        if($sent.ContainsKey((ConvertTo-YakuMaskNormalizedText $joined.Map[$token]).Replace(',','')) -and (ConvertTo-YakuMaskNormalizedText $plain) -notmatch $script:YakuPartialMaskPattern){$out=$plain}
        else{$Book.Map[$token]=$joined.Map[$token]}
    }
    $Book.Next=$joined.NextIndex
    $out
}
function Protect-YakuStrayNumbers($Book,[string]$Masked,[string]$Translated){
    # AI の訳文にだけある、原文から説明のつかない数字を、新しい伏せ字に置き換える。
    if(!(Get-YakuMaskProblems (Get-YakuGuardText $Masked $Translated))){return $Translated}
    $sent=Get-YakuSentNumbers $Masked
    $spans=Get-YakuNumericMaskProtectedSpans -Text $Translated
    $out=$Translated
    $found=[regex]::Matches((ConvertTo-YakuMaskNormalizedText $out),'\d[\d,]*(?:\.\d+)?')
    for($i=$found.Count-1;$i -ge 0;$i--){
        $number=$found[$i].Value.TrimEnd(',')
        $at=$found[$i].Index
        if($sent.ContainsKey($number.Replace(',','')) -or (Test-YakuMaskSpanCovered -Spans $spans -Start $at -End ($at+$number.Length))){continue}
        do{$token=Get-YakuMaskToken $Book.Next;$Book.Next++}while($out.Contains($token) -or $Book.Map.ContainsKey($token))
        $Book.Map[$token]=$out.Substring($at,$number.Length)
        $out=$out.Remove($at,$number.Length).Insert($at,$token)
    }
    $out
}
function Restore-YakuVisibleText([AllowNull()][string]$Text,$Map){
    # 崩れた伏せ字（⟦ABC⟧ など）を直してから戻す。対応の無い伏せ字は、記号のまま見せない。
    $fixed=[regex]::Replace([string]$Text,'⟦\s*[#＃]?\s*([A-Za-z]{3})\s*⟧',{param($m) '⟦#'+$m.Groups[1].Value.ToUpperInvariant()+'⟧'})
    [regex]::Replace((Restore-YakuNumericMask $fixed $Map),'⟦#[A-Za-z]{0,3}⟧?','（数値不明）')
}
function ConvertTo-YakuJapaneseAmounts([AllowNull()][string]$Text,[switch]$Notation){
    # 戻し訳で明示的に選択した表記のときだけ、通貨表記のない bn も円として読む。
    (Convert-YakuUnits -Text $Text -Direction en_to_ja -Notation:$Notation).Text
}

# ---- 依頼文と応答
function New-YakuModePrompt([string]$Name,[hashtable]$Checked,[hashtable]$Fixed,[string]$Id){
    # Checked は利用者の文や AI の訳文。伏せ残しが無いことを確かめてから入れる（@{Text;Guard} は Guard の側を検査する）。Fixed は同梱の指示文。
    $values=@{REQUEST_ID=$Id}
    foreach($key in $Checked.Keys){
        $value=$Checked[$key]
        if($value -is [hashtable]){Assert-YakuNumericMaskClean $value.Guard "${Name}:$key";$values[$key]=[string]$value.Text}
        else{Assert-YakuNumericMaskClean ([string]$value) "${Name}:$key";$values[$key]=[string]$value}
    }
    foreach($key in $Fixed.Keys){$values[$key]=[string]$Fixed[$key]}
    [regex]::Replace((Get-YakuPromptTemplate $Name),'\{\{([A-Z_]+)\}\}',{param($m) $values[$m.Groups[1].Value]})
}
function Invoke-YakuModeTurn($Client,[string]$Step,[scriptblock]$Compose,[scriptblock]$Read){
    # 依頼文を組み立てて送り、読み取れない応答（Read が $null を返す）は一度だけ頼み直す。
    for($turn=0;$turn -lt 2;$turn++){
        if($Client.Cancel){throw 'cancelled'}
        $turnId=[guid]::NewGuid().ToString('N')
        $turnPrompt=& $Compose $turnId
        Set-YakuClientNote $Client Step $Step
        $turnReply=Invoke-YakuTranslatorTurn $Client $turnPrompt $turnId
        if($Client.Cancel){throw 'cancelled'}
        $turnValue=& $Read $turnReply
        if($null -ne $turnValue){return $turnValue}
    }
    throw 'invalid_mode_output'
}
function Read-YakuTagged([string]$Reply,[string[]]$Names){
    # [[NAME]]・[[NAME:値]] で区切られた応答を、出てきた順の一覧にする。
    # 改行が消えた応答でも、このモードの目印だけを区切りにする。
    $tag='\[\[('+($Names -join '|')+')(?:[:：]\s*([^\[\]\r\n]{0,200}?))?\s*\]\]'
    $body=[regex]::Replace($Reply.Trim(),'(?<=[^\r\n])(?='+$tag+'|YAKULINGO_END:)',"`n")
    $body=$body -creplace '(?m)^YAKULINGO_END:[A-Za-z0-9_-]+\s*\z',''
    $found=[regex]::Matches($body,$tag)
    for($i=0;$i -lt $found.Count;$i++){
        $start=$found[$i].Index+$found[$i].Length
        $end=if($i+1 -lt $found.Count){$found[$i+1].Index}else{$body.Length}
        $name=$found[$i].Groups[1].Value
        $value=$found[$i].Groups[2].Value.Trim()
        $text=$body.Substring($start,$end-$start).Trim()
        if($name -ceq 'PHRASE' -and (!$value -or $value -cmatch '^(?:覚えておきたい)?(?:英語の)?(?:重要)?語句$')){
            $pair=$text -split '\s*[|｜]\s*',2
            $value=if($pair.Count -eq 2 -or 'MEANING' -cin $Names){$pair[0]}else{''}
            $text=if($pair.Count -eq 2){$pair[1]}else{''}
        }
        [pscustomobject]@{Name=$name;Value=$value;Text=$text}
    }
}
function Get-YakuTagged([object[]]$Parts,[string]$Name){
    # 最初に出てきた目印の本文。無ければ空文字列。
    foreach($part in $Parts){if($part.Name -ceq $Name){return [string]$part.Text}}
    ''
}
function Read-YakuNotes([object[]]$Parts,$Map){
    foreach($part in $Parts){
        if($part.Name -cne 'NOTE' -or !$part.Text){continue}
        $cut=[regex]::Match($part.Text,'\s*[|｜]\s*')
        if($cut.Success){$term=$part.Text.Substring(0,$cut.Index);$body=$part.Text.Substring($cut.Index+$cut.Length)}else{$term='';$body=$part.Text}
        if($body.Trim()){@{term=(Restore-YakuVisibleText $term $Map).Trim();text=(Restore-YakuVisibleText $body $Map).Trim()}}
    }
}
function Read-YakuSections([string]$Reply,$Map){
    # [[SECTION:prose]]・[[SECTION:callout|名前]] を読む。目印が崩れていたら、全文を 1 つの本文として扱う。
    $sections=@(foreach($part in Read-YakuTagged $Reply SECTION){
        $text=(Restore-YakuVisibleText ([regex]::Replace($part.Text,$script:YakuReservedPattern,'')) $Map).Trim()
        if(!$text){continue}
        $kind,$label=[regex]::Split($part.Value,'\s*[|｜]\s*')
        if($kind -ne 'callout'){@{kind='prose';label='';text=$text};continue}
        if($label -cnotin 'メモ','ヒント','重要','注意','警告'){$label='メモ'}
        @{kind='callout';label=$label;text=$text}
    })
    if($sections.Count){return $sections}
    $text=(Restore-YakuVisibleText ([regex]::Replace($Reply,$script:YakuReservedPattern,'')) $Map).Trim()
    if($text){@{kind='prose';label='';text=$text}}
}
function Join-YakuSections([object[]]$Sections){
    @(foreach($section in $Sections){if($section.kind -eq 'callout'){'【'+$section.label+'】'+$section.text}else{$section.text}}) -join "`n`n"
}
function Format-YakuGlossaryLines([string]$Text,$Direction,$UnitMode,$Use,[string]$Style){
    # 同梱の用語集の略語（OP・FX など）は、簡潔な文体のとき以外は正式な語で書いてもらう。利用者が登録した語はそのまま使う。
    $short=[Collections.Generic.List[string]]::new()
    $lines=@(if($Use){foreach($match in (Get-YakuPromptGlossaryMatches -Text $Text -Direction $Direction -UnitMode $UnitMode)){
        if($Direction -eq 'ja_to_en' -and $Style -cne 'brief' -and $match.Target -cmatch '\A[A-Z][A-Z/&]{1,4}\z' -and !(Test-YakuUserTerm $match.Source $Direction)){$short.Add($match.Target)}
        '・{0} => {1}' -f $match.Source,$match.Target
    }})
    if(!$lines.Count){return '・（なし）'}
    if($short.Count){$lines+="（$($short -join '、') は略語です。訳文では略さずに、正式な語で書いてください。）"}
    [regex]::Replace($lines -join "`n",$script:YakuReservedPattern,'_')
}
function Get-YakuModeUnitRule($Direction,$UnitMode){
    if($Direction -eq 'en_to_ja'){return '⟦#ABC⟧ oku は ⟦#ABC⟧億円、⟦#ABC⟧ k units は ⟦#ABC⟧千台、⟦#ABC⟧ k yen は ⟦#ABC⟧千円 と書き、負の金額は ▲⟦#ABC⟧億円 と書いてください。すでに 億円・兆円・万円 と書いてある金額は、そのまま残してください。billion yen のような単位が残っている金額は、換算せずに ⟦#ABC⟧十億円 のように単位だけを訳してください。'}
    $amount=if($UnitMode -eq 'bn'){'億円の金額は、あらかじめ計算して ⟦#ABC⟧bn の形に直してあります。bn'}else{'億円の金額は、あらかじめ ⟦#ABC⟧ oku の形に直してあります。oku'}
    $amount+' と k units、k yen は、そのまま残してください。'
}

# ---- 翻訳
function New-YakuModeTranslatePrompt([object[]]$Items,[hashtable]$Frame,$Direction,$UnitMode,[string]$RequestId,[string[]]$Corrections=@()){
    # Frame: style（文体の定義）、manner、notes、glossary、hint（字幕などの種類の説明）。
    $names=$script:YakuModeLanguages[$Direction]
    $lines=foreach($item in $Items){'[[ID:{0}]] {1}' -f $item.Id,$item.Masked}
    $context=''
    if($Items.Count -eq 1 -and $Items[0].CtxText){$context="`n直前の文章（続きとして自然につながるようにするための参考です。訳さないでください）`n$($Items[0].CtxText)`n"}
    if($Corrections.Count){$context+="`n前回の訳で直すところ`n"+(@($Corrections | ForEach-Object {'・'+(ConvertTo-YakuSafeNote $_)}) -join "`n")+"`n"}
    $notes=''
    if($Frame['notes'] -and $Frame.notes -ne 'off'){
        $side=if($Direction -eq 'ja_to_en'){'訳文の英語'}else{'原文の英語'}
        $notes="`n訳文の後に、訳し方の説明が読み手の役に立つ語句を$($script:YakuNoteCounts[$Frame.notes])選び、[[NOTE:1]] 語句 | 説明 の形で、1 行に一つずつ書いてください。番号は順に増やします。語句は$($side)から抜き出し、説明は、です・ます調の日本語で、なぜその訳にしたか、どんな含みがあるかを書いてください。だれでも分かることは書かず、説明するほどの語句が無ければ [[NOTE:1]] の行ごと省いてください。"
    }
    $rule=[string]$Frame.style[$(if($Direction -eq 'ja_to_en'){'en'}else{'ja'})]
    if($Frame['hint']){$rule+="`n"+$Frame.hint}
    New-YakuModePrompt mode_translate @{ITEMS=($lines -join "`n");CONTEXT=$context;STYLE_RULE=$rule} @{
        SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1];MANNER_RULE=($script:YakuMannerRules[$Frame.manner] -f $names[1]);UNIT_RULE=(Get-YakuModeUnitRule $Direction $UnitMode);NOTES_RULE=$notes
        GLOSSARY=(Format-YakuGlossaryLines (@($Items | ForEach-Object {$_.Masked}) -join "`n") $Direction $UnitMode $Frame.glossary $Frame.style.id)
    } $RequestId
}
function ConvertTo-YakuSafeNote([string]$Text){
    # 検査の指摘を次の依頼へ添えるための写し。伏せ字は残し、ほかの数字は伏せる。
    (New-YakuNumericMaskMap ('|'+$Text) -StartIndex 9000).Text.Substring(1)
}
function Test-YakuModeTranslation($Item,[string]$Text,$Direction){
    # Hard は伏せ字・符号・目印の問題（この訳は使えない）。用語・未訳・余分な数の問題は、印（Codes）を付けて使う。
    $audit=Test-YakuTranslationAudit $Item.Masked $Text $Direction $Item.StyleIds
    $soft=@($audit.Issues | Where-Object {$_.Code -cin 'ng_term','japanese_left'})
    $hard=@($audit.Issues | Where-Object {$_.Code -cnotin 'ng_term','japanese_left'})
    if($audit.Text -match $script:YakuReservedPattern){$hard+=[pscustomobject]@{Code='marker';Message='do not add [[ ]] markers to the translation'}}
    # 原文から説明のつかない数字が増えている訳。「倍増」を 2x と書くような正しい訳もあるので、止めずに印を付ける。
    if(!$hard.Count -and (Get-YakuMaskProblems (Get-YakuGuardText $Item.Masked $audit.Text))){$soft+=[pscustomobject]@{Code='numbers';Message='do not write numbers that are not in the source'}}
    $codes=@(
        if($hard.Count -or @($soft | Where-Object {$_.Code -ceq 'numbers'}).Count){'numbers'}
        if(@($soft | Where-Object {$_.Code -ceq 'japanese_left'}).Count){'untranslated'}
        Get-YakuLogicDropWarnings $Item.Masked $audit.Text $Direction
    )
    @{Text=$audit.Text;Hard=$hard;Messages=@($hard+$soft | ForEach-Object {$_.Message});Codes=$codes}
}
function Invoke-YakuModeChunk($Client,$Item,[hashtable]$Frame,$Direction,$UnitMode){
    # 1 つの塊を訳す。検査を通らなければ、指摘を添えて一度だけやり直す。
    $fixes=@()
    for($try=0;;$try++){
        $answer=Invoke-YakuModeTurn $Client translate {param($id) New-YakuModeTranslatePrompt @($Item) $Frame $Direction $UnitMode $id $fixes} {
            param($reply)
            $parts=@(Read-YakuTagged $reply @('ID','NOTE'))
            $text=Get-YakuTagged $parts ID
            if($text){@{text=$text;parts=$parts}}
        }
        $check=Test-YakuModeTranslation $Item $answer.text $Direction
        if(!$check.Messages.Count -or ($try -ge 1 -and !$check.Hard.Count)){
            return @{text=(Restore-YakuLineLayout $Item.Masked $check.Text);parts=$answer.parts;codes=$check.Codes}
        }
        if($try -ge 1){throw 'translation_audit'}
        $fixes=$check.Messages
    }
}
function Invoke-YakuModeTranslate($Client,$Request,$Direction,$Style){
    # 長い文は 3000 文字以内の塊に分け、進み具合と、そこまでの訳を知らせながら順に訳す。
    $frame=@{style=$Style;manner=$Request.manner;notes=$Request.notesLevel;glossary=$Request.useGlossary}
    $book=New-YakuMaskBook
    $chunks=@(Split-YakuLongText $Request.text.Trim())
    $display=[Text.StringBuilder]::new()
    $notes=[Collections.Generic.List[object]]::new()
    $codes=[Collections.Generic.List[string]]::new()
    $pairs=[Collections.Generic.List[object]]::new()
    $previous=''
    $done=0
    foreach($chunk in $chunks){
        if($Client.Cancel){throw 'cancelled'}
        if($chunks.Count -gt 1){Set-YakuClientNote $Client Batch @{done=$done;total=$chunks.Count}}
        if(Test-YakuPassthroughCell $chunk.text $Direction){[void]$display.Append($chunk.text)}
        else{
            $item=Add-YakuSourceItem $book $chunk.text $Direction $Request.unitMode $previous
            $answer=Invoke-YakuModeChunk $Client $item $frame $Direction $Request.unitMode
            [void]$display.Append((Complete-YakuTranslatedText $answer.text $item.Map $Direction))
            if($frame.notes -cne 'off'){foreach($note in Read-YakuNotes $answer.parts $item.Map){if(!@($notes | Where-Object {$_.term -and $_.term -eq $note.term}).Count){$notes.Add($note)}}}
            foreach($code in $answer.codes){if(!$codes.Contains($code)){$codes.Add($code)}}
            $pairs.Add(@{masked=$item.Masked;translated=$answer.text;after=$chunk.after})
        }
        [void]$display.Append($chunk.after)
        $previous=$chunk.text.Substring([Math]::Max(0,$chunk.text.Length-120))
        $done++
        if($chunks.Count -gt 1){
            Set-YakuClientNote $Client Batch @{done=$done;total=$chunks.Count}
            Set-YakuClientNote $Client Preview @{displayText=$display.ToString()}
        }
    }
    @{displayText=$display.ToString();notes=$notes.ToArray();codes=$codes.ToArray();review=$(if($pairs.Count){@{pairs=$pairs.ToArray();map=$book.Map;next=$book.Next;direction=$Direction}})}
}

# ---- 戻し訳と 3 段階の判定
function New-YakuReviewContext([string]$Source,[string]$Translated,$Direction,$UnitMode){
    # 画面で直した訳文など、手元の控えに無い訳文から、戻し訳に使う控えを作る。
    $book=New-YakuMaskBook
    $pairs=@(foreach($pair in Split-YakuPairs $Source.Trim() $Translated.Trim()){
        $item=Add-YakuSourceItem $book $pair.source $Direction $UnitMode
        @{masked=$item.Masked;translated=(Add-YakuTranslation $book $item $pair.target);after=$pair.after}
    })
    @{pairs=$pairs;map=$book.Map;next=$book.Next;direction=$Direction}
}
function Invoke-YakuModeBackCheck($Client,$Context){
    # 原文を見せずに訳文だけを直訳で戻し、原文・訳文・戻し訳を比べて判定する。塊ごとに行い、いちばん悪い判定を採る。
    $ranks='ok','caution','wrong'
    $names=$script:YakuModeLanguages[$Context.direction]
    $unit=if($Context.direction -eq 'ja_to_en'){'oku は 億円、k units は 千台、k yen は 千円 と書き、bn はそのまま残してください。'}else{'億円 は oku、千台 は k units、千円 は k yen と書いてください。'}
    $book=@{Map=$Context.map.Clone();Next=[int]$Context.next}
    $worst=0
    $issues=[Collections.Generic.List[string]]::new()
    $codes=[Collections.Generic.List[string]]::new()
    $display=[Text.StringBuilder]::new()
    $done=0
    foreach($pair in $Context.pairs){
        if($Context.pairs.Count -gt 1){Set-YakuClientNote $Client Batch @{done=$done;total=$Context.pairs.Count}}
        $translated=Protect-YakuStrayNumbers $book $pair.masked $pair.translated
        $numbers=Test-YakuNumericMaskIntegrity $pair.masked $translated
        $shown=@{Text=$translated;Guard=(Get-YakuGuardText $pair.masked $translated)}
        $back=(Invoke-YakuModeTurn $Client back_check {param($id) New-YakuModePrompt mode_back @{TEXT=$shown} @{SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1];UNIT_RULE=$unit} $id} {
            param($reply)
            $text=Get-YakuTagged @(Read-YakuTagged $reply ID) ID
            if($text -and $text -notmatch $script:YakuReservedPattern){@{text=$text}}
        }).text
        $back=Restore-YakuLineLayout $translated $back
        $plain=Restore-YakuVisibleText $back $book.Map
        if($Context.direction -eq 'ja_to_en'){$plain=ConvertTo-YakuJapaneseNegatives (ConvertTo-YakuJapaneseAmounts $plain -Notation)}
        [void]$display.Append($plain).Append($pair.after)
        $returned=Protect-YakuStrayNumbers $book $pair.masked $back
        $rank=1
        $found=@()
        try{
            $answer=Invoke-YakuModeTurn $Client compare {param($id) New-YakuModePrompt mode_compare @{SOURCE=$pair.masked;TRANSLATION=$shown;BACK=@{Text=$returned;Guard=(Get-YakuGuardText $pair.masked $returned)}} @{SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1]} $id} {
                param($reply)
                $parts=@(Read-YakuTagged $reply @('VERDICT','ISSUE'))
                $first=@($parts | Where-Object {$_.Name -ceq 'VERDICT'})
                if(!$first.Count){return}
                $word=[regex]::Match(($first[0].Value+' '+$first[0].Text).ToLowerInvariant(),'ok|caution|wrong').Value
                if($word){@{verdict=$word;issues=@($parts | Where-Object {$_.Name -ceq 'ISSUE' -and $_.Text} | Select-Object -First 3 | ForEach-Object {$_.Text})}}
            }
            $rank=[Array]::IndexOf($ranks,$answer.verdict)
            $found=@($answer.issues | ForEach-Object {(Restore-YakuVisibleText ([regex]::Replace($_,$script:YakuReservedPattern,'')) $book.Map).Trim()})
            # 「問題なし」と言いながら指摘があるときは、直せる点ありとして扱う。
            if($found.Count -and $rank -eq 0){$rank=1}
        }catch{
            if($_.Exception.GetBaseException().Message -cne 'invalid_mode_output'){throw}
            $found=@('自動の判定を読み取れませんでした。戻し訳を原文と見比べて確かめてください。')
        }
        if(!$numbers.Ok){
            # 数値の入れ替わりは誤り、足りない・余るだけなら直せる点とする。
            $rank=[Math]::Max($rank,$(if($numbers.Missing.Count -and $numbers.Unexpected.Count){2}else{1}))
            $odd=@($numbers.Unexpected+$numbers.Missing+$numbers.Duplicated | Select-Object -First 4 | ForEach-Object {if($book.Map.ContainsKey($_)){$book.Map[$_]}} | Select-Object -Unique)
            $found=@("原文と訳文で、数値がそろっていません（$($odd -join '、')）。")+$found
            if(!$codes.Contains('numbers')){$codes.Add('numbers')}
        }
        # 否定や条件の語が見当たらないときは、AI の判定が「問題なし」でも見比べてもらう。
        foreach($code in @(Get-YakuLogicDropWarnings $pair.masked $translated $Context.direction)){
            $rank=[Math]::Max($rank,1)
            $found+=$script:YakuLogicMessages[$code]+'見比べて確かめてください。'
            if(!$codes.Contains($code)){$codes.Add($code)}
        }
        if($rank -gt 0 -and !$found.Count){$found=@('訳文の伝わり方が原文と違う可能性があります。戻し訳を原文と見比べて確かめてください。')}
        foreach($text in $found){if($text -and !$issues.Contains($text)){$issues.Add($text)}}
        $worst=[Math]::Max($worst,$rank)
        $done++
    }
    if($Context.pairs.Count -gt 1){Set-YakuClientNote $Client Batch @{done=$done;total=$done}}
    $verdict=$ranks[$worst]
    @{text=$display.ToString().Trim();verdict=$verdict;verdictLabel=$script:YakuVerdictLabels[$verdict];issues=$issues.ToArray();codes=$codes.ToArray();failed=''}
}

# ---- 訳文への追い指示
function Invoke-YakuModeRefine($Client,$Request,$Direction,$Style){
    $names=$script:YakuModeLanguages[$Direction]
    $rule=[string]$Style[$(if($Direction -eq 'ja_to_en'){'en'}else{'ja'})]
    $book=New-YakuMaskBook
    $display=[Text.StringBuilder]::new()
    $notes=[Collections.Generic.List[object]]::new()
    $codes=[Collections.Generic.List[string]]::new()
    $pairs=[Collections.Generic.List[object]]::new()
    $split=@(Split-YakuPairs $Request.text.Trim() $Request.quotedTranslation.Trim())
    # 行や箇条書きの形を変える依頼では、元の形へ戻さない。
    $reshape=$Request.instruction -match '箇条|番号|記号|改行|段落|行|表|リスト|見出し|(?i:bullet|list|line|paragraph|heading)'
    foreach($pair in $split){
        $item=Add-YakuSourceItem $book $pair.source $Direction $Request.unitMode
        $current=Add-YakuTranslation $book $item $pair.target
        $current=Protect-YakuStrayNumbers $book $item.Masked $current
        $ask=@{Map=$book.Map;Next=$book.Next;Masked=$item.Masked}
        $instruction=Add-YakuMaskedText $ask $Request.instruction -Instruction
        $book.Map=$ask.Map
        $book.Next=$ask.Next
        $glossary=Format-YakuGlossaryLines $item.Masked $Direction $Request.unitMode $Request.useGlossary $Style.id
        $answer=Invoke-YakuModeTurn $Client refine {param($id) New-YakuModePrompt mode_refine @{SOURCE=$item.Masked;CURRENT=@{Text=$current;Guard=(Get-YakuGuardText $item.Masked $current)};INSTRUCTION=$instruction;STYLE_RULE=$rule} @{SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1];GLOSSARY=$glossary} $id} {
            param($reply)
            $parts=@(Read-YakuTagged $reply @('ID','NOTE'))
            $text=Get-YakuTagged $parts ID
            # 知らない伏せ字や、伏せ字に接した数字がある訳は使わない。
            if(!$text -or $text -match $script:YakuReservedPattern -or (ConvertTo-YakuMaskNormalizedText $text) -match $script:YakuPartialMaskPattern -or
                @(Get-YakuNumericMaskTokens $text | Where-Object {!$book.Map.ContainsKey($_)}).Count){return}
            @{text=$text;parts=$parts}
        }
        $text=if($reshape){$answer.text}else{Restore-YakuLineLayout $current $answer.text}
        $check=Test-YakuModeTranslation $item $text $Direction
        foreach($code in $check.Codes){if(!$codes.Contains($code)){$codes.Add($code)}}
        [void]$display.Append((Complete-YakuTranslatedText $check.Text $book.Map $Direction)).Append($pair.after)
        foreach($note in Read-YakuNotes $answer.parts $book.Map){if($notes.Count -lt 6){$notes.Add($note)}}
        $pairs.Add(@{masked=$item.Masked;translated=$check.Text;after=$pair.after})
    }
    @{displayText=$display.ToString();notes=$notes.ToArray();codes=$codes.ToArray();review=@{pairs=$pairs.ToArray();map=$book.Map;next=$book.Next;direction=$Direction}}
}
function Invoke-YakuModeAsk($Client,$Request,$Direction){
    $names=$script:YakuModeLanguages[$Direction]
    $book=New-YakuMaskBook
    # 質問には全文を要しない。長い文は先頭から 6000 文字までを見せる。
    $source,$target=foreach($text in $Request.text,$Request.quotedTranslation){$text=$text.Trim();if($text.Length -gt 6000){@(Split-YakuLongText $text 6000)[0].text+"`n（以下は省略）"}else{$text}}
    $item=Add-YakuSourceItem $book $source $Direction $Request.unitMode
    $current=Protect-YakuStrayNumbers $book $item.Masked (Add-YakuTranslation $book $item $target)
    $ask=@{Map=$book.Map;Next=$book.Next;Masked=$item.Masked}
    $question=Add-YakuMaskedText $ask $Request.instruction -Instruction
    $sections=@((Invoke-YakuModeTurn $Client ask {param($id) New-YakuModePrompt mode_ask @{SOURCE=$item.Masked;CURRENT=@{Text=$current;Guard=(Get-YakuGuardText $item.Masked $current)};INSTRUCTION=$question} @{SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1];DETAIL_RULE=$script:YakuDetailRules[$Request.detailLevel]} $id} {
        param($reply)
        $list=@(Read-YakuSections $reply $ask.Map)
        if($list.Count){@{sections=$list}}
    }).sections)
    @{displayText=(Join-YakuSections $sections);sections=$sections}
}
function Invoke-YakuModeAlternatives($Client,$Request,$Direction,$Style){
    $names=$script:YakuModeLanguages[$Direction]
    $book=New-YakuMaskBook
    $item=Add-YakuSourceItem $book $Request.text.Trim() $Direction $Request.unitMode
    $current='（まだありません）'
    if($Request.quotedTranslation.Trim()){$current=Protect-YakuStrayNumbers $book $item.Masked (Add-YakuTranslation $book $item $Request.quotedTranslation.Trim())}
    $rule=[string]$Style[$(if($Direction -eq 'ja_to_en'){'en'}else{'ja'})]
    $glossary=Format-YakuGlossaryLines $item.Masked $Direction $Request.unitMode $Request.useGlossary $Style.id
    $list=@((Invoke-YakuModeTurn $Client alternatives {param($id) New-YakuModePrompt mode_alternatives @{SOURCE=$item.Masked;CURRENT=@{Text=$current;Guard=(Get-YakuGuardText $item.Masked $current)};STYLE_RULE=$rule} @{SOURCE_LANGUAGE=$names[0];TARGET_LANGUAGE=$names[1];GLOSSARY=$glossary} $id} {
        param($reply)
        $parts=@(Read-YakuTagged $reply @('ALT','NOTE'))
        $seen=@{$current=$true}
        # 数値や符号が合わない案、今の訳と同じ案は出さない。
        $good=@(for($i=0;$i -lt $parts.Count;$i++){
            if($parts[$i].Name -cne 'ALT' -or !$parts[$i].Text -or $seen.ContainsKey($parts[$i].Text)){continue}
            $check=Test-YakuModeTranslation $item $parts[$i].Text $Direction
            if($check.Hard.Count){continue}
            $seen[$parts[$i].Text]=$true
            $note=if($i+1 -lt $parts.Count -and $parts[$i+1].Name -ceq 'NOTE'){$parts[$i+1].Text}else{''}
            @{text=(Complete-YakuTranslatedText (Restore-YakuLineLayout $item.Masked $check.Text) $book.Map $Direction);note=(Restore-YakuVisibleText $note $book.Map)}
        })
        if($good.Count){@{list=$good}}
    }).list)
    @{displayText=$(if($Request.quotedTranslation.Trim()){$Request.quotedTranslation}else{$list[0].text});alternatives=$list}
}
# ---- Excel の一部を短く訳す
function Invoke-YakuSnippetFit($Client,$Request,$Direction,$Style){
    # 貼り付けた範囲（または 1 つの文）を、セルごとに目標の幅へ収めて訳す。行列・空のセル・空行・前後の空白は原文のまま組み立て直す。
    $hints=$Request.cellHints
    $table=[object[]]@(Read-YakuTsvRows $Request.text)
    $many=$hints -and @($hints.rows | ForEach-Object {$_}).Count -gt 1
    # 行ごとに訳さない文は、全体を 1 つとして訳す。
    if(!$Request.lineByLine -and !$many -and $table.Count -gt 1 -and !$Request.text.Contains("`t")){
        $table=[object[]]@(,[object[]]@([pscustomobject]@{Raw=$Request.text;Value=$Request.text;Quoted=$false;Sep=''}))
    }
    $columns=0
    $cellCount=0
    foreach($line in $table){$columns=[Math]::Max($columns,$line.Count);$cellCount+=$line.Count}
    if($cellCount -gt $script:YakuSnippetCells){throw 'text_too_long'}
    $isGrid=[bool]($many -or $table.Count -gt 1 -or $columns -gt 1)
    # 貼った後に行や列が増えていたら、枠の情報は位置が合わないので使わない。
    if($hints -and ($hints.rows.Count -lt $table.Count -or @($hints.rows | Where-Object {$_.Count -ge $columns}).Count -eq 0)){$hints=$null}
    $boxes=$false
    $book=New-YakuMaskBook
    $unique=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $grid=[Collections.Generic.List[object]]::new()
    for($r=0;$r -lt $table.Count;$r++){
        $line=[Collections.Generic.List[object]]::new()
        for($c=0;$c -lt $table[$r].Count;$c++){
            if($Client.Cancel){throw 'cancelled'}
            $field=$table[$r][$c]
            $hint=if($hints -and $c -lt $hints.rows[$r].Count){$hints.rows[$r][$c]}else{@{colspan=1;rowspan=1;boxChars=0;skip=$false}}
            $parts=[regex]::Match($field.Value,'(?s)\A(\s*)(.*?)(\s*)\z')
            $core=$parts.Groups[2].Value
            $width=Get-YakuVisualWidth $core
            $cell=@{source=$field.Value;text=$field.Value;empty=(!$core);passthrough=[bool](Test-YakuPassthroughCell $core $Direction);colspan=$hint.colspan;rowspan=$hint.rowspan;skip=($hint.skip -and !$core)
                sourceWidth=$width;targetWidth=$width;resultWidth=$width;origRatioPercent=$(if($core){100}else{0});shortened=$false;overBudget=$false}
            $entry=$null
            if(!$cell.passthrough){
                if($core.Length -gt 3000){throw 'text_too_long'}
                $box=if($hints -and $hints.hasBoxWidths){$hint.boxChars}else{0}
                if($box){$boxes=$true}
                $lines=[regex]::Matches($core,'\r\n?|\n').Count+1
                $promptTargetWidth=Get-YakuFitWidth $width $Request.fitLevel $Direction $box $Request.maxChars $lines
                # 翻訳・短縮の目標とは別に、上限指定がなければ実枠で表示・集計する。
                $cell.targetWidth=$promptTargetWidth
                if($boxes -and $Request.maxChars -le 0 -and $box -gt 0){
                    $boxLimit=[Math]::Max(4,[int]$box)*$lines
                    $cell.targetWidth=$boxLimit
                }
                $key="$promptTargetWidth|$core"
                if(!$unique.ContainsKey($key)){$unique[$key]=@{Core=$core;Role=(Get-YakuTextRole $core);Target=$promptTargetWidth;Item=$null;Translated=$null;Codes=@();Locked=$false;Failed=$false;Shortened=$false;Value=$core;Fixes=@()}}
                $entry=$unique[$key]
            }
            $line.Add(@{cell=$cell;entry=$entry;field=$field;lead=$parts.Groups[1].Value;trail=$parts.Groups[3].Value})
        }
        $grid.Add($line.ToArray())
    }
    $entries=[object[]]@($unique.Values)
    # 用語集とセル全体が一致する語は、用語集の訳をそのまま使う。利用者が登録した訳は短縮もしない。
    foreach($entry in $entries){
        $entry.Item=Add-YakuSourceItem $book $entry.Core $Direction $Request.unitMode
        $entry.Item.Role=$entry.Role
        $exact=if($Request.useGlossary){Resolve-YakuGlossaryExact $entry.Core $Direction $Request.unitMode}
        if(!$exact){continue}
        $entry.Locked=[bool](Test-YakuUserTerm $entry.Core $Direction)
        if(!$entry.Locked -and $Request.fitLevel -ceq 'standard' -and $exact -cmatch '\A[A-Z][A-Z/&]{1,4}\z'){continue}
        $entry.Translated=Add-YakuTranslation $book $entry.Item $exact
    }
    Invoke-YakuSnippetTurns $Client $entries $Request $Direction $Style $isGrid
    # 訳文だけにある説明のつかない数は、短縮や戻し訳で送り返す前に伏せる。
    foreach($entry in $entries){if(!$entry.Failed){$entry.Translated=Protect-YakuStrayNumbers $book $entry.Item.Masked $entry.Translated;Set-YakuSnippetValue $entry $book $Direction}}
    foreach($entry in $entries){$entry.InitialWidth=Get-YakuVisualWidth $entry.Value}
    $fit=$Request.fitLevel -in 'compact','tight' -or $Request.maxChars -gt 0
    for($round=1;$fit -and $round -le 2;$round++){
        $long=[object[]]@($entries | Where-Object {!$_.Failed -and !$_.Locked -and (Get-YakuVisualWidth $_.Value) -gt $_.Target})
        if($long.Count){
            $short=@{}
            try{$short=Invoke-YakuShortenFit $Client @(foreach($entry in $long){
                $goal=if($round -eq 1){$entry.Target}else{[Math]::Max(4,[int][Math]::Floor($entry.Target*0.88))}
                @{Masked=$entry.Item.Masked;Current=$entry.Translated;Role=$entry.Role;StyleIds=@();MaxChars=(Get-YakuMaskedLength (Get-YakuFitChars $goal $Direction) $entry.Translated $book.Map)}
            }) $Direction}
            catch{if(Test-YakuStopFailure $_){throw}}
            foreach($index in $short.Keys){
                $entry=$long[$index]
                $before=@{Translated=$entry.Translated;Value=$entry.Value}
                $entry.Translated=Format-YakuSnippetText $entry $short[$index] $Direction
                Set-YakuSnippetValue $entry $book $Direction
                # 改行のあるセルの行が減った案は使わない。
                $rows=@($before.Value,$entry.Value | ForEach-Object {@([regex]::Split($_,'\r\n?|\n') | Where-Object {$_.Trim()}).Count})
                if($rows[0] -eq $rows[1] -and (Get-YakuVisualWidth $entry.Value) -lt (Get-YakuVisualWidth $before.Value)){$entry.Shortened=$true}
                else{$entry.Translated=$before.Translated;$entry.Value=$before.Value}
            }
        }
    }
    $display=[Text.StringBuilder]::new()
    $warnings=[Collections.Generic.List[string]]::new()
    $rows=[object[]]::new($grid.Count)
    $counted=[Collections.Generic.List[object]]::new()
    $plain=[Collections.Generic.List[object]]::new()
    for($r=0;$r -lt $grid.Count;$r++){
        $column=0
        $rows[$r]=[object[]]@(foreach($slot in $grid[$r]){
            $cell=$slot.cell
            if(!$cell.skip){$column++}
            if($slot.entry){
                $entry=$slot.entry
                $cell.text=$slot.lead+$entry.Value+$slot.trail
                $cell.resultWidth=Get-YakuVisualWidth $entry.Value
                $cell.origRatioPercent=Get-YakuOrigRatio $cell.sourceWidth $cell.resultWidth
                $cell.shortened=$entry.Shortened
                $cell.overBudget=$cell.resultWidth -gt $cell.targetWidth
                if(!$entry.Failed){
                    $place=if($isGrid){"$($r+1)行$($column)列"}else{'単文'}
                    if(Test-YakuHeavyShortening $Direction $cell.sourceWidth $cell.resultWidth $entry.InitialWidth){
                        $warnings.Add("大幅な短縮（意味の省略がないか確認）: $place")
                    }
                    foreach($issue in Get-YakuLogicDropWarnings $entry.Item.Masked $entry.Translated $Direction){
                        $label=@{taxExcluded='税抜';taxIncluded='税込';negation='否定';comparison='比較';condition='条件';exclusion='除外'}[$issue]
                        $warnings.Add("訳文で「$label」が抜けていないか確認してください: $place")
                    }
                }
                $counted.Add($cell)
                [void]$display.Append($(if($isGrid -or $slot.field.Quoted){ConvertTo-YakuTsvCell $cell.text $slot.field.Quoted}else{$cell.text}))
            }else{
                if(!$cell.empty){$plain.Add($cell)}
                [void]$display.Append($slot.field.Raw)
            }
            [void]$display.Append($slot.field.Sep)
            $cell
        })
    }
    # 集計は訳したセルだけで行う。数値だけの範囲では、そのまま残したセルを数える。
    if(!$counted.Count){$counted=$plain}
    $metrics=@{sourceWidth=0;targetWidth=0;resultWidth=0;totalCells=$counted.Count;fittedCells=0;overBudgetCells=0}
    foreach($cell in $counted){
        foreach($key in 'sourceWidth','targetWidth','resultWidth'){$metrics[$key]+=$cell[$key]}
        if($cell.overBudget){$metrics.overBudgetCells++}else{$metrics.fittedCells++}
    }
    $metrics.origRatioPercent=Get-YakuOrigRatio $metrics.sourceWidth $metrics.resultWidth
    $answer=@{displayText=$display.ToString();codes=@($entries | ForEach-Object {$_.Codes} | Select-Object -Unique)
        extra=@{warnings=$warnings.ToArray();fitLevel=$Request.fitLevel;isGrid=$isGrid;hasBoxWidths=$boxes;rows=$grid.Count;cols=$columns;metrics=$metrics;grid=$rows;clipboardHtml=$(if($isGrid){ConvertTo-YakuClipboardTable $rows $columns}else{''})}}
    # 1 つの文では、翻訳と同じ控えを残して、戻し訳・調整・質問につなげる。
    if(!$isGrid -and $entries.Count){$answer.review=@{pairs=@(@{masked=$entries[0].Item.Masked;translated=$entries[0].Translated;after=''});map=$book.Map;next=$book.Next;direction=$Direction}}
    $answer
}
$script:YakuSnippetCells=5000
function Get-YakuFitChars([int]$Width,$Direction){
    # 目標の幅を、AI に伝える文字数へ直す。日本語の訳は全角なので半分になる。
    if($Direction -eq 'en_to_ja'){[Math]::Max(2,[int][Math]::Floor($Width/2))}else{$Width}
}
function Format-YakuSnippetText($Entry,[string]$Text,$Direction){
    # セルの形を崩す字を直す。1 行のセルの訳は 1 行に、改行のあるセルは原文の行にそろえる。
    $Text=$Text.Trim().Replace("`t",' ')
    if($Entry.Core -match '[\r\n]'){return Restore-YakuLineLayout $Entry.Item.Masked $Text}
    [regex]::Replace((Restore-YakuLineLayout $Entry.Item.Masked $Text),'\s*[\r\n]+\s*',$(if($Direction -eq 'en_to_ja'){''}else{' '}))
}
function Set-YakuSnippetValue($Entry,$Book,$Direction){
    $map=@{}
    foreach($token in Get-YakuNumericMaskTokens $Entry.Translated){if($Book.Map.ContainsKey($token)){$map[$token]=$Book.Map[$token]}}
    $Entry.Value=(Complete-YakuTranslatedText $Entry.Translated $map $Direction).Trim()
}
function Invoke-YakuSnippetTurns($Client,[object[]]$Entries,$Request,$Direction,$Style,[bool]$IsGrid){
    # 用語集で決まらなかった項目を、40 件・2800 文字までの塊で訳す。検査を通らない項目だけ、指摘を添えて一度やり直す。
    $wanted=[object[]]@($Entries | Where-Object {$null -eq $_.Translated})
    $first=$wanted.Count
    for($try=0;$try -lt 2 -and $wanted.Count;$try++){
        $again=[Collections.Generic.List[object]]::new()
        for($from=0;$from -lt $wanted.Count;$from+=$batch.Count){
            if($wanted.Count -gt 40){Set-YakuClientNote $Client Batch @{done=$from;total=$wanted.Count}}
            $batch=[Collections.Generic.List[object]]::new()
            $size=0
            for($i=$from;$i -lt $wanted.Count -and $batch.Count -lt 40;$i++){
                $size+=$wanted[$i].Item.Masked.Length
                if($batch.Count -and $size -gt 2800){break}
                $batch.Add($wanted[$i])
                $wanted[$i].Item.Id=$batch.Count
                $goal=$wanted[$i].Target
                if($Request.fitLevel -in 'compact','tight' -or $Request.maxChars -gt 0){$goal=[Math]::Max(4,[int][Math]::Floor($goal*0.92))}
                $wanted[$i].Item.MaxChars=Get-YakuMaskedLength (Get-YakuFitChars $goal $Direction) $wanted[$i].Item.Masked $wanted[$i].Item.Map
            }
            $items=@($batch | ForEach-Object {$_.Item})
            $fixes=@(foreach($entry in $batch){foreach($note in $entry.Fixes){"・[[ID:$($entry.Item.Id)]] "+(ConvertTo-YakuSafeNote $note)}})
            $values=@{}
            try{$values=Invoke-YakuModeTurn $Client translate {param($id) New-YakuSnippetPrompt $items $Direction $Request.unitMode $Request.fitLevel $Style $Request.useGlossary $id $fixes} {
                param($reply)
                $found=@{}
                foreach($part in Read-YakuTagged $reply ID){
                    # 文脈欄まで書き写した応答からは、文脈欄を外す。同じ番号が 2 回出たら、どちらも使わない。
                    $found[$part.Value]=if($found.ContainsKey($part.Value)){''}else{[regex]::Replace($part.Text,'\A\[role=[^\]\r\n]*\]\s*','')}
                }
                if($found.Count){$found}
            }}catch{if(!$try -or $_.Exception.GetBaseException().Message -cne 'invalid_mode_output'){throw}}
            foreach($entry in $batch){
                $text=[string]$values[[string]$entry.Item.Id]
                $entry.Fixes=@('translate this item')
                if($text){
                    $check=Test-YakuModeTranslation $entry.Item (Format-YakuSnippetText $entry $text $Direction) $Direction
                    $entry.Fixes=@($check.Messages)
                    if(!$check.Hard.Count){
                        $entry.Translated=$check.Text
                        $entry.Codes=@($check.Codes)
                    }
                }
                if($entry.Fixes.Count){$again.Add($entry)}
            }
        }
        $wanted=$again.ToArray()
    }
    # 訳せない項目が残っても、表ではほかのセルを生かし、そのセルを原文のまま返して印を付ける。
    $failed=[object[]]@($Entries | Where-Object {$null -eq $_.Translated})
    if($failed.Count -and (!$IsGrid -or $failed.Count -eq $first)){throw 'translation_audit'}
    foreach($entry in $failed){$entry.Failed=$true;$entry.Codes=@('untranslated')}
}
function Invoke-YakuModeText($State,$Client,$Request){
    # POST /api/jobs/text の拡張。どの action も同じ形で返す。
    $style=Resolve-YakuStyle $Request.style
    $direction=Resolve-YakuDirection $Request.text $Request.direction
    $answer=switch -CaseSensitive ($Request.action){
        'translate' {Invoke-YakuModeTranslate $Client $Request $direction $style}
        'refine' {Invoke-YakuModeRefine $Client $Request $direction $style}
        'ask' {Invoke-YakuModeAsk $Client $Request $direction}
        'alternatives' {Invoke-YakuModeAlternatives $Client $Request $direction $style}
        'snippet_fit' {Invoke-YakuSnippetFit $Client $Request $direction $style}
        default {throw 'invalid_input'}
    }
    $result=@{status='completed';action=$Request.action;displayText=$answer.displayText;resolvedDirection=$direction;styleUsed=$style.id;notes=@($answer['notes'] | Where-Object {$_})
        alternatives=@($answer['alternatives'] | Where-Object {$_});sections=@($answer['sections'] | Where-Object {$_});logicCheck=@{issues=@($answer['codes'] | Where-Object {$_})}
        backCheck=@{text='';verdict='';verdictLabel='';issues=@();codes=@();failed=''};reviewId=$null}
    if($answer['extra']){$result+=$answer.extra}
    if($answer['review']){
        $State.modeReview=$answer.review
        $result.reviewId=$State.id
        if($Request.back_check){
            Set-YakuClientNote $Client Preview @{displayText=$answer.displayText}
            # 戻し訳だけが失敗したときは、できあがった訳文を返す。確認は reviewId でやり直せる。
            try{$result.backCheck=Invoke-YakuModeBackCheck $Client $answer.review}
            catch{
                if(Test-YakuStopFailure $_){throw}
                $result.backCheck.failed=Get-YakuFailureCode $_
            }
        }
    }elseif($Request.back_check -and $Request.action -ceq 'translate'){
        $result.backCheck=@{text=$answer.displayText;verdict='ok';verdictLabel=$script:YakuVerdictLabels.ok;issues=@();codes=@();failed=''}
    }
    $result
}
function Invoke-YakuModeReview($State,$Client,$Body){
    # POST /api/jobs/backcheck の拡張。Body は控え（context）か、画面の原文と訳文。
    $context=if($Body.PSObject.Properties['context']){$Body.context}else{
        New-YakuReviewContext $Body.text $Body.quotedTranslation (Resolve-YakuDirection $Body.text $Body.direction) $Body.unitMode
    }
    $State.modeReview=$context
    @{status='completed';resolvedDirection=$context.direction;backCheck=(Invoke-YakuModeBackCheck $Client $context);reviewId=$State.id}
}

# ---- チャット
function Get-YakuAmountTable($Book,[string[]]$Texts,$UnitMode){
    # 会話に出た円の金額と台数について、英語で書くときの表記を先に計算しておく（AI に桁を計算させない）。
    $number=$script:YakuNumberPattern
    $seen=@{}
    $lines=@(foreach($text in $Texts){
        foreach($match in [regex]::Matches([string]$text,"[▲△]?\s*$number\s*(?:兆\s*$number\s*億円|兆円|億円|万円|千円|万台|千台)")){
            if($seen.ContainsKey($match.Value) -or $seen.Count -ge 20){continue}
            $seen[$match.Value]=$true
            $english=(Convert-YakuUnits -Text $match.Value -UnitMode $UnitMode).Text
            if($english -cne $match.Value){'・'+(Add-YakuMaskedText $Book $match.Value)+' => '+(Add-YakuMaskedText $Book $english)}
        }
    })
    if($lines.Count){"`n金額の英語表記（この会話の金額や台数を英語で書くときは、右側の表記をそのまま使ってください）`n"+($lines -join "`n")+"`n"}else{''}
}
function Invoke-YakuModeChat($Client,$Request){
    $book=New-YakuMaskBook
    $message=Add-YakuMaskedText $book $Request.message -Instruction
    $turns=@($Request.history | Select-Object -Last 6 | ForEach-Object {
        $text=$_.text.Trim()
        if($text.Length -gt 1500){$text=$text.Substring(0,1500)+'（以下は省略）'}
        "[[$(if($_.role -ceq 'user'){'USER'}else{'ASSISTANT'})]]`n"+(Add-YakuMaskedText $book $text)
    })
    $amounts=Get-YakuAmountTable $book @(@($Request.message)+@($Request.history | Select-Object -Last 6 | ForEach-Object {$_.text})) $Request.unitMode
    $sections=@((Invoke-YakuModeTurn $Client chat {param($id) New-YakuModePrompt mode_chat @{MESSAGE=$message;HISTORY=($turns -join "`n");AMOUNTS=$amounts} @{DETAIL_RULE=$script:YakuDetailRules[$Request.detailLevel]} $id} {
        param($reply)
        $list=@(Read-YakuSections $reply $book.Map)
        if($list.Count){@{sections=$list}}
    }).sections)
    @{status='completed';reply=(Join-YakuSections $sections);sections=$sections}
}

# ---- 学習
function Get-YakuTextDiff([string]$Before,[string]$After){
    # 語ごとの差分。equal・delete・insert を読む順に並べ、続く同じ種類はまとめる。日本語は 1 文字ずつ比べる。
    $pattern="(?s)[A-Za-z0-9\u00C0-\u024F]+(?:['\u2019.\-][A-Za-z0-9\u00C0-\u024F]+)*\s*|.\s*"
    $left=@([regex]::Matches($Before,$pattern) | ForEach-Object {$_.Value})
    $right=@([regex]::Matches($After,$pattern) | ForEach-Object {$_.Value})
    $a=@($left | ForEach-Object {$_.Trim()})
    $b=@($right | ForEach-Object {$_.Trim()})
    $head=0
    while($head -lt $a.Count -and $head -lt $b.Count -and $a[$head] -ceq $b[$head]){$head++}
    $tail=0
    while($tail -lt $a.Count-$head -and $tail -lt $b.Count-$head -and $a[$a.Count-1-$tail] -ceq $b[$b.Count-1-$tail]){$tail++}
    $n=$a.Count-$head-$tail
    $m=$b.Count-$head-$tail
    $width=$m+1
    $table=[int[]]::new(($n+1)*$width)
    for($i=$n-1;$i -ge 0;$i--){
        $word=$a[$head+$i]
        $row=$i*$width
        for($j=$m-1;$j -ge 0;$j--){
            if($word -ceq $b[$head+$j]){$table[$row+$j]=$table[$row+$width+$j+1]+1}
            else{
                $down=$table[$row+$width+$j]
                $side=$table[$row+$j+1]
                $table[$row+$j]=if($down -ge $side){$down}else{$side}
            }
        }
    }
    $steps=[Collections.Generic.List[object]]::new()
    $push={
        param($op,$text)
        if($steps.Count -and $steps[$steps.Count-1].op -ceq $op){$steps[$steps.Count-1].text+=$text}else{$steps.Add(@{op=$op;text=$text})}
    }
    for($i=0;$i -lt $head;$i++){& $push equal $left[$i]}
    $i=0
    $j=0
    while($i -lt $n -or $j -lt $m){
        if($i -lt $n -and $j -lt $m -and $a[$head+$i] -ceq $b[$head+$j]){& $push equal $right[$head+$j];$i++;$j++}
        elseif($i -lt $n -and ($j -ge $m -or $table[($i+1)*$width+$j] -ge $table[$i*$width+$j+1])){& $push delete $left[$head+$i];$i++}
        else{& $push insert $right[$head+$j];$j++}
    }
    for($i=$tail;$i -gt 0;$i--){& $push equal $right[$right.Count-$i]}
    $steps.ToArray()
}
function Read-YakuLesson([object[]]$Parts,$Map){
    # 添削と採点に共通の部分（4 軸の点数・講評・指摘・覚えたい語句）を読む。
    $scores=@(foreach($key in $script:YakuScoreLabels.Keys){
        $part=@($Parts | Where-Object {$_.Name -ceq 'SCORE' -and $_.Value -eq $key})
        $value=if($part.Count){[regex]::Match((ConvertTo-YakuMaskNormalizedText $part[0].Text),'[1-4]').Value}else{''}
        @{key=$key;label=$script:YakuScoreLabels[$key];score=$(if($value){[int]$value}else{$null})}
    })
    $split={
        param([string]$text)
        $cut=[regex]::Match($text,'\s*[|｜]\s*')
        $pair=if($cut.Success){$text.Substring(0,$cut.Index),$text.Substring($cut.Index+$cut.Length)}else{'',$text}
        @{phrase=(Restore-YakuVisibleText $pair[0] $Map).Trim(' ','「','」','"');text=(Restore-YakuVisibleText $pair[1] $Map).Trim()}
    }
    $feedback=@(foreach($part in $Parts){
        if($part.Name -cne 'FEEDBACK' -or !$part.Text){continue}
        $row=& $split $part.Text
        if($row.text){@{mark=$(if($part.Value -cin 'good','warn','bad'){$part.Value}else{'warn'});phrase=$row.phrase;text=$row.text}}
    })
    $phrases=@(foreach($part in $Parts){if($part.Name -ceq 'PHRASE' -and $part.Value -and $part.Text){@{phrase=(Restore-YakuVisibleText $part.Value $Map);meaning=(Restore-YakuVisibleText $part.Text $Map)}}})
    @{scores=$scores;verdict=(Restore-YakuVisibleText (Get-YakuTagged $Parts VERDICT) $Map);feedback=@($feedback | Select-Object -First 6);keyPhrases=@($phrases | Select-Object -First 4)}
}
function Invoke-YakuLearnCorrection($Client,$Request){
    $book=New-YakuMaskBook
    $source=$Request.text.Trim()
    $japanese=(Resolve-YakuDirection $source) -eq 'ja_to_en'
    $text=Add-YakuMaskedText $book $source
    $intent=if($Request.question.Trim()){Add-YakuMaskedText $book $Request.question.Trim()}else{'（書かれていません）'}
    $parts=@((Invoke-YakuModeTurn $Client learn {param($id) New-YakuModePrompt learn_correction @{TEXT=$text;INTENT=$intent} @{LANGUAGE=$(if($japanese){'日本語'}else{'英語'});LEVEL=$script:YakuLevelNames[$Request.level];DETAIL_RULE=$script:YakuDetailRules[$Request.detailLevel]} $id} {
        param($reply)
        $list=@(Read-YakuTagged $reply @('SCORE','LEVEL','VERDICT','FEEDBACK','REVISION','SUGGESTION','PHRASE'))
        if((Get-YakuTagged $list REVISION) -and @($list | Where-Object {$_.Name -ceq 'SCORE'}).Count){@{parts=$list}}
    }).parts)
    $lesson=Read-YakuLesson $parts $book.Map
    $revision=Restore-YakuVisibleText (Restore-YakuLineLayout $text (Get-YakuTagged $parts REVISION)) $book.Map
    $lesson+@{status='completed';submode='correction';language=$(if($japanese){'ja'}else{'en'});original=$source;revision=$revision;unchanged=($revision -ceq $source)
        suggestion=(Restore-YakuVisibleText (Get-YakuTagged $parts SUGGESTION) $book.Map);cefr=[regex]::Match((Get-YakuTagged $parts LEVEL).ToUpperInvariant(),'[ABC][12]').Value;diff=@(Get-YakuTextDiff $source $revision)}
}
function Invoke-YakuLearnExplain($Client,$Request){
    $book=New-YakuMaskBook
    $text=Add-YakuMaskedText $book $Request.text.Trim()
    $count=@{concise='二つまで';standard='三つまで';detailed='五つまで'}[$Request.detailLevel]
    $parts=@((Invoke-YakuModeTurn $Client learn {param($id) New-YakuModePrompt learn_explain @{TEXT=$text} @{LEVEL=$script:YakuLevelNames[$Request.level];DETAIL_RULE=$script:YakuDetailRules[$Request.detailLevel];PHRASE_COUNT=$count} $id} {
        param($reply)
        $list=@(Read-YakuTagged $reply @('SUMMARY','PHRASE','MEANING','ORIGIN','USAGE','EXAMPLE','EXAMPLE_JA'))
        if((Get-YakuTagged $list SUMMARY) -or @($list | Where-Object {$_.Name -ceq 'PHRASE' -and $_.Value}).Count){@{parts=$list}}
    }).parts)
    $phrases=[Collections.Generic.List[object]]::new()
    $fields=@{MEANING='meaning';ORIGIN='origin';USAGE='usage';EXAMPLE='example';EXAMPLE_JA='exampleJa'}
    foreach($part in $parts){
        if($part.Name -ceq 'PHRASE' -and $part.Value){$phrases.Add(@{phrase=(Restore-YakuVisibleText $part.Value $book.Map);meaning=(Restore-YakuVisibleText $part.Text $book.Map);origin='';usage='';example='';exampleJa=''})}
        elseif($phrases.Count -and $fields.ContainsKey($part.Name) -and $part.Text){$phrases[$phrases.Count-1][$fields[$part.Name]]=Restore-YakuVisibleText $part.Text $book.Map}
    }
    @{status='completed';submode='explain';summary=(Restore-YakuVisibleText (Get-YakuTagged $parts SUMMARY) $book.Map);keyPhrases=$phrases.ToArray()}
}
function Invoke-YakuLearnQuiz($Client,$Request){
    $book=New-YakuMaskBook
    $topic=if($Request.topic.Trim()){Add-YakuMaskedText $book $Request.topic.Trim() -Instruction}else{'（指定なし。仕事でよくある場面から選んでください）'}
    $avoid=@($Request.avoid | Where-Object {$_} | Select-Object -Last 8 | ForEach-Object {'・'+(Add-YakuMaskedText $book $_)})
    $avoid=if($avoid.Count){"次の問題はもう出しました。似た問題は避けてください。`n"+($avoid -join "`n")}else{'（ありません）'}
    $parts=@((Invoke-YakuModeTurn $Client learn {param($id) New-YakuModePrompt learn_quiz @{TOPIC=$topic;AVOID=$avoid} @{LEVEL=$script:YakuLevelNames[$Request.level]} $id} {
        param($reply)
        $list=@(Read-YakuTagged $reply @('SCENE','QUESTION','HINT'))
        if(Test-YakuHasJapanese (Get-YakuTagged $list QUESTION)){@{parts=$list}}
    }).parts)
    $read={param($name) Restore-YakuVisibleText (Get-YakuTagged $parts $name) $book.Map}
    @{status='completed';submode='quiz_generate';question=(& $read QUESTION);scene=(& $read SCENE);hint=(& $read HINT);level=$Request.level;topic=$Request.topic.Trim()}
}
function Invoke-YakuLearnGrade($Client,$Request){
    $book=New-YakuMaskBook
    $question=Add-YakuMaskedText $book $Request.question.Trim()
    $source=$Request.answer.Trim()
    $answer=Add-YakuMaskedText $book $source
    $parts=@((Invoke-YakuModeTurn $Client learn {param($id) New-YakuModePrompt learn_grade @{QUESTION=$question;ANSWER=$answer} @{LEVEL=$script:YakuLevelNames[$Request.level];DETAIL_RULE=$script:YakuDetailRules[$Request.detailLevel]} $id} {
        param($reply)
        $list=@(Read-YakuTagged $reply @('RESULT','SCORE','VERDICT','FEEDBACK','REVISION','MODEL','PHRASE'))
        if(@($list | Where-Object {$_.Name -ceq 'RESULT' -and $_.Value -cin 'correct','close','incorrect'}).Count){@{parts=$list}}
    }).parts)
    $grade=@($parts | Where-Object {$_.Name -ceq 'RESULT'})[0].Value
    $lesson=Read-YakuLesson $parts $book.Map
    $revision=Restore-YakuVisibleText (Get-YakuTagged $parts REVISION) $book.Map
    if(!$revision){$revision=$source}
    $lesson+@{status='completed';submode='quiz_grade';result=$grade;correct=($grade -ceq 'correct');resultLabel=@{correct='正解です';close='惜しいです';incorrect='もう一度考えてみましょう'}[$grade]
        question=$Request.question.Trim();answer=$source;revision=$revision;modelAnswer=(Restore-YakuVisibleText (Get-YakuTagged $parts MODEL) $book.Map);diff=@(Get-YakuTextDiff $source $revision)}
}
function Invoke-YakuModeLearn($Client,$Request){
    switch -CaseSensitive ($Request.submode){
        'correction' {Invoke-YakuLearnCorrection $Client $Request}
        'explain' {Invoke-YakuLearnExplain $Client $Request}
        'quiz_generate' {Invoke-YakuLearnQuiz $Client $Request}
        'quiz_grade' {Invoke-YakuLearnGrade $Client $Request}
        default {throw 'invalid_input'}
    }
}
