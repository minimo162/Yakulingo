# MaskAndUnits.ps1 — ① 単位換算 → ② ⟦#ABC⟧ 数値マスク → ③ 送信直前ガード → 復元。
# V91.60 Translation.ps1 の実機検証済みロジック（xorshift32 固定シャッフル・非マスク例外）を移植し、
# V92.00 の 3 単位モード（oku / bn / 100M_yen）と ▲→(N) 符号規則を加えた。

. "$PSScriptRoot\TranslationFacts.ps1"

$script:YakuMaskTokenPool=$null
$script:YakuNumberPattern = '(?:[0-9０-９][0-9０-９,，]*(?:[\.．][0-9０-９]+)?)'

function ConvertTo-YakuHalfWidthNumber {
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $full = '０１２３４５６７８９，．'
    $half = '0123456789,.'
    for ($i = 0; $i -lt $full.Length; $i++) { $t = $t.Replace([string]$full[$i], [string]$half[$i]) }
    return $t
}

function ConvertTo-YakuInvariantNumberText {
    param([Parameter(Mandatory=$true)][decimal]$Value, [switch]$UseGrouping)
    if ($Value -eq [decimal]::Truncate($Value)) {
        $fmt = if ($UseGrouping) { '#,0' } else { '0' }
        return ([decimal]::Truncate($Value)).ToString($fmt, [Globalization.CultureInfo]::InvariantCulture)
    }
    $fmt = if ($UseGrouping) { '#,0.################' } else { '0.################' }
    return $Value.ToString($fmt, [Globalization.CultureInfo]::InvariantCulture)
}

function ConvertTo-YakuDecimal {
    param([string]$NumberText)
    $n = (ConvertTo-YakuHalfWidthNumber $NumberText).Replace(',', '')
    $d = [decimal]0
    if ([decimal]::TryParse($n, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $d }
    return $null
}

function ConvertTo-YakuAmountText {
    <#
      億円の金額を unitMode の英語表記にする。Decimal で計算し、AI に割り算させない。
        oku      : 12 oku / (461) oku
        bn       : 1.2bn / 1,200bn / (46.1)bn
        100M_yen : 本文 12 hundred million yen ／ 表・注記 12 (100M yen)
    #>
    param([Parameter(Mandatory=$true)][string]$NumberText, [string]$UnitMode = 'oku', [string]$Register = 'body', [switch]$Negative)
    $half = ConvertTo-YakuHalfWidthNumber $NumberText
    $grouping = $half.Contains(',')
    $value = ConvertTo-YakuDecimal $half
    if ($null -eq $value) { $numText = $half } else {
        switch ($UnitMode) {
            'bn' { $numText = ConvertTo-YakuInvariantNumberText -Value ($value / 10) -UseGrouping:($grouping -or ($value / 10) -ge 1000) }
            default { $numText = ConvertTo-YakuInvariantNumberText -Value $value -UseGrouping:($grouping -or $value -ge 1000) }
        }
    }
    if ($Negative) { $numText = '(' + $numText + ')' }
    switch ($UnitMode) {
        'bn' { return ($numText + 'bn') }
        '100M_yen' { if ($Register -eq 'body') { return ($numText + ' hundred million yen') } else { return ($numText + ' (100M yen)') } }
        default { return ($numText + ' oku') }
    }
}

function Convert-YakuUnits {
    # 数量を一つの値として確定してから各言語の倍率へ直す。解釈できない部分には原文上の位置を付けて返す。
    param([AllowNull()][string]$Text,[string]$UnitMode='oku',[string]$Register='body',
          [ValidateSet('ja_to_en','en_to_ja')][string]$Direction='ja_to_en',[switch]$Notation)
    $source=[string]$Text
    if($Direction -eq 'ja_to_en' -and $source -match '[\(（\[［]\s*億円|単位\s*[:：]\s*億円'){
        if($UnitMode -notin 'oku','bn','100M_yen'){$UnitMode='oku'}
        $mode=(Get-YakuGlossary).Units.modes.$UnitMode
        $source=[regex]::Replace($source,'[\(（\[［]\s*億円\s*[\)）\]］]',[string]$mode.standaloneParen)
        $source=[regex]::Replace($source,'単位\s*[:：]\s*億円',[string]$mode.standaloneUnit)
    }
    [YakuV0.TranslationFacts]::ConvertUnits($source,$UnitMode,($Register -eq 'body'),($Direction -eq 'en_to_ja'),$Notation.IsPresent)
}

# ---------------------------------------------------------------- ⟦#ABC⟧ マスク

function Get-YakuMaskTokenPattern { return '⟦#[A-Z]{3}⟧' }

function Get-YakuMaskTokenPool {
    if ($null -ne $script:YakuMaskTokenPool) { return ,$script:YakuMaskTokenPool }
    $letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    $pool = New-Object System.Collections.Generic.List[string]
    foreach ($a in $letters.ToCharArray()) { foreach ($b in $letters.ToCharArray()) { foreach ($c in $letters.ToCharArray()) {
        $code = [string]$a + [string]$b + [string]$c
        if ($code -ne 'XXX' -and $code -ne 'YYY') { $pool.Add($code) }
    } } }
    $arr = $pool.ToArray()
    # xorshift32 で決定的に混ぜる（V91.60 と同一の種・手順）。
    [uint32]$x = 2463534242
    for ($i = $arr.Length - 1; $i -gt 0; $i--) {
        $x = $x -bxor [uint32](($x * 8192) % 4294967296)
        $x = $x -bxor [uint32][Math]::Floor($x / 131072)
        $x = $x -bxor [uint32](($x * 32) % 4294967296)
        $j = [int]($x % [uint32]($i + 1))
        $tmp = $arr[$i]; $arr[$i] = $arr[$j]; $arr[$j] = $tmp
    }
    $script:YakuMaskTokenPool = $arr
    return ,$arr
}

function Get-YakuMaskToken {
    param([Parameter(Mandatory=$true)][int]$Index)
    $pool = Get-YakuMaskTokenPool
    if ($Index -lt 1 -or $Index -gt $pool.Length) { throw "NUMERIC_MASK_TOKEN_EXHAUSTED: index=$Index" }
    return ('⟦#' + $pool[$Index - 1] + '⟧')
}

function ConvertTo-YakuMaskNormalizedText {
    # 1 文字→1 文字の全角→半角写像。位置は原文と一致する。
    param([AllowNull()][string]$Text)
    $s = [string]$Text
    if ([string]::IsNullOrEmpty($s)) { return '' }
    $full = '０１２３４５６７８９，．／％＋－ｘＸ　ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ（）'
    $half = "0123456789,./%+-xX ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz()"
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) {
        $i = $full.IndexOf($ch)
        if ($i -ge 0) { [void]$sb.Append($half[$i]) } else { [void]$sb.Append($ch) }
    }
    return $sb.ToString()
}

function Get-YakuNumericMaskExemptPatterns {
    # 非マスク保護範囲：決算期・年月日・四半期・箇条番号・ラベル付き証券コード 等（V91.60 準拠）。
    return @(
        '(?<![0-9,])\d{2,4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日',
        '(?<![0-9,])\d{2,4}\s*年\s*\d{1,2}\s*月期',
        '(?<![0-9,])\d{2,4}\s*年\s*\d{1,2}\s*月',
        '(?<![0-9,])\d{2,4}\s*年度',
        '(?:令和|平成|昭和)\s*\d{1,2}\s*年',
        '(?<![0-9,])\d{2,4}\s*年',
        'FY\s?\d{2,4}(?:\s?/\s?\d{1,2})?',
        '(?<![0-9,])\d{2,4}\s?/\s?\d{1,2}\s?期',
        '第\s*\d{1,3}\s*期',
        '第\s*\d\s*四半期',
        '(?<![0-9,.])\d\s?[Qq](?![0-9A-Za-z])',
        '(?<![0-9A-Za-z])[Qq]\s?\d(?![0-9])',
        '(?<![0-9,.])[12]\s?H(?![0-9A-Za-z])',
        '(?<![0-9,.])\d{1,2}\s*月\s*\d{1,2}\s*日',
        '(?<![0-9,.])\d{1,2}\s*月(?!期)',
        '第\s*\d{1,3}\s*(?:章|条|項|号)',
        '(?:(?<![0-9,.])\d|一)\s*株\s*(?:当たり|あたり)',
        '(?:(?<![0-9,.])\d|一)\s*(?:台|人|件|名)\s*(?:当たり|あたり)',
        '(?<![0-9,.\-])(?:\+\d{1,3}[-\s])?\d{2,4}-\d{2,4}-\d{4}(?![0-9])',
        '(?:コ\s*ー\s*ド\s*番\s*号|証券コード|品番)\s*[:：]?\s*\d{4,6}',
        '(?i)\bCode\s+No\.?\s*[:：]?\s*\d{4,6}\b',
        '(?<![0-9A-Za-z])[Vv]\d+(?:\.\d+)*',
        '(?i)\bp\.\s?\d{1,3}\b',
        '(?i)(?<![A-Za-z])(?:CO2|ZEV|GHG|CX-\d{1,2}|MX-\d{1,2})(?![0-9])',
        # 単位ラベル文脈 (100M yen) / Unit: 100M yen / 単独セル 100M yen の「100」のみ免除（実金額 1,100M yen 等は必ずマスク）。
        '(?i)(?:[\(\[［/]\s*|\bUnit\s*[:：]\s*)100M\s+yen\b',
        '(?im)^[ \t]*100M[ \t]+yen\s*?$'
    )
}

function Get-YakuNumericMaskProtectedSpans {
    param([AllowNull()][string]$Text, [switch]$SkipGlossary)
    $spans = New-Object System.Collections.Generic.List[object]
    $normalized = ConvertTo-YakuMaskNormalizedText -Text $Text
    if ([string]::IsNullOrEmpty($normalized)) { return ,$spans }
    foreach ($pattern in (Get-YakuNumericMaskExemptPatterns)) {
        foreach ($m in [regex]::Matches($normalized, $pattern)) { if ($m.Length -gt 0) { $spans.Add([pscustomobject]@{ Start = $m.Index; End = $m.Index + $m.Length }) } }
    }
    # 行頭の箇条番号（1. / (1)）。直後が数字なら小数なので除外しない。
    # 会計負数 (45) oku と区別するため、直後が単位・行末・数値なら箇条番号とみなさない。
    foreach ($m in [regex]::Matches($normalized, '(?m)^[ \t]*(?:\(\d{1,2}\)|\d{1,2}[\.\)、](?!\d))(?![ \t]*(?:oku|bn|k\b|%|hundred|\(100M|億|千|万|兆|円|台|株|件|人|名|pt|ポイント|[\-+→~〜]|\d|$))')) {
        if ($m.Length -gt 0) { $spans.Add([pscustomobject]@{ Start = $m.Index; End = $m.Index + $m.Length }) }
    }
    # 自分が入れた伏せ字・スタイルタグ・構造マーカー。
    foreach ($pat in @((Get-YakuMaskTokenPattern), '⟪/?s\d+⟫', '\[\[(?:ID|FIX):\d+\]\]')) {
        foreach ($m in [regex]::Matches([string]$Text, $pat)) { $spans.Add([pscustomobject]@{ Start = $m.Index; End = $m.Index + $m.Length }) }
    }
    if (-not $SkipGlossary) { foreach ($sp in (Get-YakuGlossarySpans -Text $Text)) { $spans.Add($sp) } }
    return ,$spans
}

function Test-YakuMaskSpanCovered {
    param($Spans, [int]$Start, [int]$End)
    # 保護範囲の一部だけが重なっても、長い数全体を送ってよいことにはならない。
    foreach ($sp in $Spans) { if ($Start -ge [int]$sp.Start -and $End -le [int]$sp.End) { return $true } }
    return $false
}

$script:YakuReservedPattern='\[\[[^\[\]\r\n]*\]\]|\[\[(?:ID|FIX):|YAKULINGO_END:[A-Za-z0-9_-]*|(?<![A-Za-z0-9_])(?:ctx|sheet|addr|role)=|\{\{[A-Z_]+\}\}'
function Protect-YakuReservedDelimiters([string]$Text,[int]$StartIndex,[switch]$Translation){
    $map=@{}
    $builder=[Text.StringBuilder]::new()
    $offset=0
    $pattern=$script:YakuReservedPattern
    if($Translation){$pattern+='|(?i:'+[YakuV0.TranslationFacts]::LiteralPattern+')'}
    foreach($match in [regex]::Matches($Text,$pattern)){
        do{$token=Get-YakuMaskToken $StartIndex;$StartIndex++}while($Text.Contains($token))
        $map[$token]=$match.Value
        [void]$builder.Append($Text,$offset,$match.Index-$offset).Append($token)
        $offset=$match.Index+$match.Length
    }
    [void]$builder.Append($Text,$offset,$Text.Length-$offset)
    @{Text=$builder.ToString();Map=$map;NextIndex=$StartIndex}
}
function ConvertTo-YakuSafeContext([string]$Text){
    if([string]::IsNullOrWhiteSpace($Text)){return ''}
    # 文脈欄では行頭に来ないので、「1. 」のような箇条番号も伏せる（先頭に付けた印は最後に外す）。
    $clean='|'+([regex]::Replace($Text,$script:YakuReservedPattern,'_') -replace '[\r\n]',' ')
    $mask=New-YakuNumericMaskMap $clean
    $safe=[regex]::Replace($mask.Text,(Get-YakuMaskTokenPattern),'⟦#XXX⟧').Substring(1)
    return ($safe -replace '[|=]',' ').Replace('"',"'").Replace('[','(').Replace(']',')')
}

function New-YakuNumericMaskMap {
    <#
      数値の「大きさ」だけを ⟦#ABC⟧ に置き換える。符号と単位は外に残す。
      戻り値: Text / Map(@{'⟦#ABC⟧'='72'}) / MaskedCount / KeptCount / NextIndex
    #>
    param([AllowNull()][string]$Text, [int]$StartIndex = 1)
    $source = [string]$Text
    $map = @{}
    if ([string]::IsNullOrEmpty($source)) {
        return [pscustomobject]@{ Text = $source; Map = $map; MaskedCount = 0; KeptCount = 0; NextIndex = $StartIndex }
    }
    $normalized = ConvertTo-YakuMaskNormalizedText -Text $source
    $candidates = @([regex]::Matches($normalized, '(?:\d+(?:,\d+)*(?:\.\d+)?|(?<![\d.])\.\d+)'))
    if ($candidates.Count -eq 0) { return [pscustomobject]@{ Text = $source; Map = $map; MaskedCount = 0; KeptCount = 0; NextIndex = $StartIndex } }
    $protected = Get-YakuNumericMaskProtectedSpans -Text $source -SkipGlossary
    $uncovered = @($candidates | Where-Object { -not (Test-YakuMaskSpanCovered -Spans $protected -Start $_.Index -End ($_.Index + $_.Length)) })
    if ($uncovered.Count -gt 0) { foreach ($sp in (Get-YakuGlossarySpans -Text $source)) { $protected.Add($sp) } }
    $targets = New-Object System.Collections.Generic.List[object]
    $kept = 0
    foreach ($m in $candidates) {
        if (Test-YakuMaskSpanCovered -Spans $protected -Start $m.Index -End ($m.Index + $m.Length)) { $kept++; continue }
        # 末尾のカンマは数値の一部ではない（「12,」の読点代わり）。
        $len = $m.Length
        while ($len -gt 1 -and $normalized[$m.Index + $len - 1] -eq ',') { $len-- }
        $targets.Add([pscustomobject]@{ Start = $m.Index; Length = $len })
    }
    if ($targets.Count -eq 0) { return [pscustomobject]@{ Text = $source; Map = $map; MaskedCount = 0; KeptCount = $kept; NextIndex = $StartIndex } }
    $ordered = @($targets.ToArray() | Sort-Object Start)
    $index = $StartIndex
    $tokens = foreach($target in $ordered){
        do { $token = Get-YakuMaskToken $index; $index++ } while ($source.Contains($token))
        $map[$token]=$source.Substring($target.Start,$target.Length)
        $token
    }
    $tokens=@($tokens)
    $result = $source
    for ($i = $ordered.Count - 1; $i -ge 0; $i--) {
        $result = $result.Remove([int]$ordered[$i].Start, [int]$ordered[$i].Length).Insert([int]$ordered[$i].Start, $tokens[$i])
    }
    return [pscustomobject]@{ Text = $result; Map = $map; MaskedCount = [int]$ordered.Count; KeptCount = $kept; NextIndex = $index }
}

function Join-YakuMaskedText {
    # 訳文・指示・履歴の数値を伏せる。原文（Masked と Map）と同じ値には同じ伏せ字を、原文に無い値には新しい伏せ字を割り当てる。
    param([AllowNull()][string]$Text,[hashtable]$Map=@{},[int]$NextIndex=1,[AllowNull()][string]$Masked='')
    $protected=Protect-YakuReservedDelimiters $Text $NextIndex
    $mask=New-YakuNumericMaskMap $protected.Text -StartIndex $protected.NextIndex
    $fresh=$protected.Map+$mask.Map
    $all=$Map.Clone()
    $known=[Collections.Generic.Dictionary[string,Collections.Generic.Queue[string]]]::new()
    # 同じ値が並ぶときに符号や % が入れ替わらないよう、原文に出てくる順で割り当てる。
    foreach($token in @(Get-YakuNumericMaskTokens $Masked)+@($Map.Keys | Sort-Object) | Select-Object -Unique){
        if(!$Map.ContainsKey($token)){continue}
        $value=(ConvertTo-YakuMaskNormalizedText $Map[$token]).Replace(',','')
        if(!$known.ContainsKey($value)){$known[$value]=[Collections.Generic.Queue[string]]::new()}
        $known[$value].Enqueue($token)
    }
    $swap=@{}
    foreach($token in Get-YakuNumericMaskTokens $mask.Text){
        if(!$fresh.ContainsKey($token)){continue}
        $value=(ConvertTo-YakuMaskNormalizedText $fresh[$token]).Replace(',','')
        if($known.ContainsKey($value)){
            # 同じ値が何度も出るときは、使い切るまで順に割り当て、足りなければ最後の 1 つを重ねて使う。
            $swap[$token]=if($known[$value].Count -gt 1){$known[$value].Dequeue()}else{$known[$value].Peek()}
        }else{$all[$token]=$fresh[$token]}
    }
    $joined=[regex]::Replace($mask.Text,(Get-YakuMaskTokenPattern),{param($m) if($swap.ContainsKey($m.Value)){$swap[$m.Value]}else{$m.Value}})
    @{Text=$joined;Map=$all;NextIndex=$mask.NextIndex}
}

function ConvertTo-YakuCountWords([AllowNull()][string]$Text){
    # 「3行以内」「50文字で」「within 20 words」のような分量の指示だけは、伏せ字にせず読める語へ直す（送信直前の検査は緩めない）。
    $kanji={
        param($m)
        $out=''
        $n=[int]$m.Groups[1].Value
        foreach($unit in @(1000,'千'),@(100,'百'),@(10,'十'),@(1,'')){
            $d=[int][Math]::Floor($n/$unit[0])
            $n=$n%$unit[0]
            if($d){$out+=$(if($d -gt 1 -or $unit[0] -eq 1){[string]'一二三四五六七八九'[$d-1]}else{''})+$unit[1]}
        }
        if($out){$out}else{'零'}
    }
    $english={
        param($m)
        $n=[int]$m.Groups[1].Value
        $small='zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen'.Split(' ')
        $tens='twenty thirty forty fifty sixty seventy eighty ninety'.Split(' ')
        $words=[Collections.Generic.List[string]]::new()
        if($n -ge 100){$words.Add($small[[int][Math]::Floor($n/100)]);$words.Add('hundred');$n=$n%100}
        if($n -ge 20){$words.Add($tens[[int][Math]::Floor($n/10)-2]);$n=$n%10;if($n){$words.Add($small[$n])}}
        elseif($n -or !$words.Count){$words.Add($small[$n])}
        $words -join ' '
    }
    $half=[regex]::Replace([string]$Text,'[０-９]+(?=\s*(?:行|文|字|語|単語|段落|案|通り|パターン|つ|個|点))',{param($m) ConvertTo-YakuMaskNormalizedText $m.Value})
    $half=[regex]::Replace($half,'(?<![\d.,])(\d{1,4})(?=\s*(?:行|文字|文(?![書字章])|字|語|単語|段落|案(?!件)|通り|パターン))',$kanji)
    # 「例文を3つ作って」「3つの言い方」のように、答えの個数を頼むときだけ語にする（「工場を3つ閉鎖」は伏せる）。
    $asked='(?:の\s*)?(?:別の|違う|ほかの|他の)?(?:案|例|候補|言い方|言い回し|表現|理由|方法|選択肢|ポイント|要点|訳|件名|タイトル)|(?:に|で|を)?\s*(?:作って|作成して|挙げて|あげて|教えて|考えて|出して|示して|書いて|選んで|絞って|まとめて|提案して|ください|お願い|ほしい|欲しい)'
    $half=[regex]::Replace($half,"(?<![\d.,])(\d{1,2})(?=\s*(?:つ|個|点)(?:ほど|くらい|ぐらい|ずつ|だけ|まで|以内)?\s*(?:$asked))",$kanji)
    [regex]::Replace($half,'(?i)(?<![\d.,])(\d{1,3})(?=[\s-]+(?:words?|characters?|chars?|lines?|sentences?|paragraphs?|options?|versions?|bullets?|examples?|alternatives?|suggestions?)(?![a-z]))',$english)
}

function Get-YakuNumericMaskTokens {
    param([AllowNull()][string]$Text)
    return @([regex]::Matches([string]$Text, (Get-YakuMaskTokenPattern)) | ForEach-Object { [string]$_.Value })
}

function Restore-YakuNumericMask {
    param([AllowNull()][string]$Text, $Map)
    $result = [string]$Text
    if ([string]::IsNullOrEmpty($result) -or $null -eq $Map) { return $result }
    $keys = @()
    if ($Map -is [hashtable]) { $keys = @($Map.Keys) } else { $keys = @($Map.PSObject.Properties.Name) }
    # 伏せ字に直結する序数だけを補正する。末尾 2 桁で判定し、桁数や元の数字表記は変えない。
    $result = [regex]::Replace($result, '(⟦#[A-Z0-9]+⟧)(st|nd|rd|th|ST|ND|RD|TH)\b', {
        param($m)
        $token = $m.Groups[1].Value
        if ($token -cnotin $keys) { return $m.Value }
        $val = if ($Map -is [hashtable]) { [string]$Map[$token] } else { [string]$Map.$token }
        $number = ConvertTo-YakuMaskNormalizedText $val
        if ($number -notmatch '^(?:\d+|\d{1,3}(?:,\d{3})+)\z') { return $m.Value }
        $suffix = 'th'
        if ($number.Length -lt 2 -or [char]::GetNumericValue($number, $number.Length - 2) -ne 1) {
            switch ([int][char]::GetNumericValue($number, $number.Length - 1)) {
                1 { $suffix = 'st' }
                2 { $suffix = 'nd' }
                3 { $suffix = 'rd' }
            }
        }
        if ($m.Groups[2].Value -cmatch '^[A-Z]') { $suffix = $suffix.ToUpperInvariant() }
        return $token + $suffix
    })
    # 原文の URL や差込記号の中に伏せ字と同じ文字列があっても、再帰的に展開しない。
    return [regex]::Replace($result,'⟦#[A-Z0-9]+⟧',{
        param($m)
        $token=$m.Value
        if($token -cnotin $keys){return $token}
        if($Map -is [hashtable]){return [string]$Map[$token]}
        return [string]$Map.$token
    })
}

function Remove-YakuStructuralTokens {
    # 送信直前ガードの対象外にする構造マーカー（ID・セル番地・要求 ID）。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    # 枠に入る文字数の目安（max=N）は、番号と文脈欄で始まる行の末尾にある分だけを構造とみなす。
    $t = [regex]::Replace($t, '(?m)^(\[\[ID:\d+\]\] \[[^\r\n\]]*?) \| max=\d{1,5}\]', '$1]')
    # 番号や文脈欄に続く本文を行頭へ戻し、「1. 」「(1) 」を伏せるときと同じく箇条番号として読む。
    $t = [regex]::Replace($t, '(?m)^(\[\[ID:\d+\]\] (?:\[[^\r\n\]]*\]|SOURCE:)|TRANSLATION:|\[\[(?:SOURCE|CURRENT)\]\]) ', "`$1`n").Replace('⏎', "`n")
    $t = [regex]::Replace($t, '\[\[(?:ID|FIX):\d+\]\]', ' ')
    $t = [regex]::Replace($t, 'addr=[^\s|\]]+', 'addr=_')
    $t = [regex]::Replace($t, 'YAKULINGO_END:[A-Za-z0-9_\-]+', ' ')
    $t = [regex]::Replace($t, '⟪/?s\d+⟫', ' ')
    return $t
}

$script:YakuPartialMaskPattern = '\d⟦#|⟧\d|\d[,.]⟦#|⟧[,.]\d'
function Get-YakuMaskProblems {
    # マスク済み本文をもう一度マスクし、伏せる数値の残りと部分マスク（\d⟦# 等）を数える。問題が無ければ空文字列。
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $body = Remove-YakuStructuralTokens -Text $Text
    $problems = New-Object System.Collections.Generic.List[string]
    $again = New-YakuNumericMaskMap -Text $body
    if ([int]$again.MaskedCount -gt 0) { $problems.Add('unmasked=' + [int]$again.MaskedCount) }
    $partial = [regex]::Matches((ConvertTo-YakuMaskNormalizedText -Text $body), $script:YakuPartialMaskPattern).Count
    if ($partial -gt 0) { $problems.Add('partial=' + $partial) }
    return ($problems -join ' ')
}

function ConvertFrom-YakuKanjiNumber([string]$Text){
    # 三千二百 → 3200、二〇二六 → 2026。読めない並びは空文字列。
    $digits='〇一二三四五六七八九'
    $plain=$Text.Replace('零','〇')
    if($plain -match '\A[〇一二三四五六七八九]+\z'){return (-join @($plain.ToCharArray() | ForEach-Object {$digits.IndexOf($_)})).TrimStart('0')}
    [decimal]$total=0;[decimal]$section=0;[decimal]$digit=-1
    foreach($ch in $plain.ToCharArray()){
        $value=$digits.IndexOf($ch)
        if($value -ge 0){if($digit -ge 0){return ''};$digit=$value;continue}
        $small='十百千'.IndexOf($ch)
        if($small -ge 0){$section+=[Math]::Pow(10,$small+1)*$(if($digit -lt 0){1}else{$digit})}
        else{
            if($digit -gt 0){$section+=$digit}
            $total+=$section*[decimal][Math]::Pow(10,4*('万億兆'.IndexOf($ch)+1))
            $section=0
        }
        $digit=-1
    }
    if($digit -gt 0){$section+=$digit}
    ($total+$section).ToString('0',[Globalization.CultureInfo]::InvariantCulture)
}
function Get-YakuSentNumbers([AllowNull()][string]$Masked){
    # 原文で伏せずに送る数（日付・期・番号・漢数字・英語の数詞）。訳文に同じ数が出てきても漏れではない。和暦は西暦、月期・月末は末日にも読み替える。
    $text=ConvertTo-YakuMaskNormalizedText $Masked
    $sent=@{}
    foreach($m in [regex]::Matches($text,'\d[\d,]*(?:\.\d+)?')){$sent[$m.Value.Replace(',','')]=$true}
    foreach($m in [regex]::Matches($text,'(令和|平成|昭和)\s*(\d{1,2}|元)\s*年')){
        $year=if($m.Groups[2].Value -eq '元'){1}else{[int]$m.Groups[2].Value}
        $sent[[string]($year+@{'令和'=2018;'平成'=1988;'昭和'=1925}[$m.Groups[1].Value])]=$true
    }
    foreach($m in [regex]::Matches($text,'(?<!\d)(\d{2})\s*年')){$sent['20'+$m.Groups[1].Value]=$true}
    foreach($m in [regex]::Matches($text,'(?<!\d)(\d{1,2})\s*月\s*(?:期|末)')){
        $month=[int]$m.Groups[1].Value
        if($month -in 1..12){foreach($year in 2023,2024){$sent[[string][datetime]::DaysInMonth($year,$month)]=$true}}
    }
    foreach($m in [regex]::Matches($text,'[〇零一二三四五六七八九十百千万億兆]+')){
        $value=ConvertFrom-YakuKanjiNumber $m.Value
        if($value){$sent[$value]=$true}
    }
    foreach($m in [regex]::Matches($text,'[①-⑳]')){$sent[[string]([int][char]$m.Value-0x245F)]=$true}
    if($text -match '[㎟㎠㎡㎢]|平方|平米'){$sent['2']=$true}
    if($text -match '[㎣㎤㎥]|立方|立米'){$sent['3']=$true}
    $units='zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen'.Split(' ')
    $tens='twenty thirty forty fifty sixty seventy eighty ninety'.Split(' ')
    $ordinals='first second third fourth fifth sixth seventh eighth ninth tenth'.Split(' ')
    foreach($m in [regex]::Matches($text.ToLowerInvariant(),'(?<![a-z])(?:(?:twen|thir|for|fif|six|seven|eigh|nine)ty(?:[ -](?:one|two|three|four|five|six|seven|eight|nine))?|'+($units -join '|')+'|'+($ordinals -join '|')+')(?:[ -](hundred|thousand|million|billion))?(?![a-z])')){
        $parts=$m.Value -split '[ -]'
        [decimal]$value=0
        foreach($part in $parts){
            if($units -contains $part){$value+=[Array]::IndexOf($units,$part)}
            elseif($tens -contains $part){$value+=20+10*[Array]::IndexOf($tens,$part)}
            elseif($ordinals -contains $part){$value+=1+[Array]::IndexOf($ordinals,$part)}
        }
        $sent[$value.ToString('0')]=$true
        if($m.Groups[1].Success){$sent[($value*[decimal]@{hundred=100;thousand=1000;million=1000000;billion=1000000000}[$m.Groups[1].Value]).ToString('0')]=$true}
    }
    $sent
}
function Get-YakuGuardText([AllowNull()][string]$Masked,[AllowNull()][string]$Translated){
    # AI の訳文を送り返すときに検査へかける写し。原文から既に送った数だけを外す。説明のつかない数と、伏せ字に接した数字は残り、検査で止まる。
    $sent=Get-YakuSentNumbers $Masked
    $out=[string]$Translated
    $found=[regex]::Matches((ConvertTo-YakuMaskNormalizedText $out),'(?<!⟧[,.]?|⟪/?s)\d[\d,]*(?:\.\d+)?(?![,.]?⟦#)')
    for($i=$found.Count-1;$i -ge 0;$i--){
        if($sent.ContainsKey($found[$i].Value.Replace(',',''))){$out=$out.Remove($found[$i].Index,$found[$i].Length)}
    }
    $out
}
function Assert-YakuNumericMaskClean {
    # 送信直前ガード。伏せる数値が 1 つでも残っていれば ERR_NUMERIC_MASK_LEAK で送信を遮断する（フェイルクローズ）。
    param([AllowNull()][string]$Text, [string]$Location = 'unknown')
    $detail = Get-YakuMaskProblems $Text
    if (-not $detail) { return }
    $ex = New-Object System.InvalidOperationException("ERR_NUMERIC_MASK_LEAK: 数値を伏せきれなかったため送信を中止しました。location=$Location $detail")
    $ex.Data['YakuCode'] = 'ERR_NUMERIC_MASK_LEAK'
    throw $ex
}

function Test-YakuNumericMaskIntegrity {
    # 伏せ字の種類・出現回数が原文と完全 1 対 1 か。
    param([AllowNull()][string]$MaskedSource, [AllowNull()][string]$Translated)
    $sc = @{}; $tc = @{}
    foreach ($t in (Get-YakuNumericMaskTokens -Text $MaskedSource)) { if (-not $sc.ContainsKey($t)) { $sc[$t] = 0 }; $sc[$t]++ }
    foreach ($t in (Get-YakuNumericMaskTokens -Text $Translated)) { if (-not $tc.ContainsKey($t)) { $tc[$t] = 0 }; $tc[$t]++ }
    $missing = New-Object System.Collections.Generic.List[string]; $dup = New-Object System.Collections.Generic.List[string]; $unexpected = New-Object System.Collections.Generic.List[string]
    foreach ($k in $sc.Keys) {
        $a = if ($tc.ContainsKey($k)) { $tc[$k] } else { 0 }
        if ($a -lt $sc[$k]) { $missing.Add($k) } elseif ($a -gt $sc[$k]) { $dup.Add($k) }
    }
    foreach ($k in $tc.Keys) { if (-not $sc.ContainsKey($k)) { $unexpected.Add($k) } }
    $total = 0; foreach ($v in $sc.Values) { $total += $v }
    $matched = 0; foreach ($k in $sc.Keys) { $matched += [Math]::Min($sc[$k], $(if ($tc.ContainsKey($k)) { $tc[$k] } else { 0 })) }
    return [pscustomobject]@{
        Ok = ($missing.Count -eq 0 -and $dup.Count -eq 0 -and $unexpected.Count -eq 0)
        Missing = @($missing.ToArray()); Duplicated = @($dup.ToArray()); Unexpected = @($unexpected.ToArray())
        Total = $total; Matched = $matched
    }
}

function ConvertTo-YakuEnglishTypography {
    # 決定論の記号規則：【】→[]・行頭の中黒→▪・全角＋＜＞（）→半角・全角空白の字下げ→半角 2 つ。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    if ([string]::IsNullOrEmpty($t)) { return $t }
    $t = $t.Replace('【', '[').Replace('】', ']').Replace('＋', '+').Replace('＜', '<').Replace('＞', '>').Replace('（', '(').Replace('）', ')')
    $t = [regex]::Replace($t, '(?m)^(\s*)・\s*', '$1▪ ')
    $t = [regex]::Replace($t, '(?m)^(　+)', { param($m) return (' ' * (2 * $m.Value.Length)) })
    $t = $t.Replace('　', ' ')
    return $t
}

function ConvertTo-YakuJapaneseNegatives {
    # 英→日：単位付きの (N) を ▲N に戻す（例 (461)億円 → ▲461億円）。
    param([AllowNull()][string]$Text)
    return [regex]::Replace([string]$Text, '\((?<n>[0-9][0-9,]*(?:\.[0-9]+)?)\)\s*(?<u>億円|千台|千円|万台|万円|%|％|兆円)', '▲${n}${u}')
}
