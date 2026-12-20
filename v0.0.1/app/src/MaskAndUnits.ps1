# MaskAndUnits.ps1 — ① 単位換算 → ② ⟦#ABC⟧ 数値マスク → ③ 送信直前ガード → 復元。
# V91.60 Translation.ps1 の実機検証済みロジック（xorshift32 固定シャッフル・非マスク例外）を移植し、
# V92.00 の 3 単位モード（oku / bn / 100M_yen）と ▲→(N) 符号規則を加えた。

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
    <#
      外部送信前の単位前処理。戻り値：Text / Tokens / Warnings
      -Register body|table（100M_yen の書き分け用。表見出し・注記は table）
    #>
    param([AllowNull()][string]$Text, [string]$UnitMode = 'oku', [string]$Register = 'body')
    $result = [string]$Text
    $tokens = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrEmpty($result)) { return [pscustomobject]@{ Text = $result; Tokens = @(); Warnings = @() } }
    $num = $script:YakuNumberPattern
    $g = Get-YakuGlossary
    $mode = $g.Units.modes.$UnitMode
    if ($null -eq $mode) { $mode = $g.Units.modes.oku; $UnitMode = 'oku' }

    # 単独単位ラベル（数値を含まない表頭）。bn でも 100M yen（表本体の数値セルは換算しないため）。
    $result = [regex]::Replace($result, '[\(（\[［]\s*億円\s*[\)）\]］]', [string]$mode.standaloneParen)
    $result = [regex]::Replace($result, '単位\s*[:：]\s*億円', [string]$mode.standaloneUnit)

    # 範囲 10〜20億円
    $result = [regex]::Replace($result, "(?<sa>[▲△])?(?<a>$num)\s*(?<sep>[〜~～])\s*(?<sb>[▲△])?(?<b>$num)\s*億円", {
        param($m)
        $a = ConvertTo-YakuAmountText -NumberText $m.Groups['a'].Value -UnitMode $UnitMode -Register $Register -Negative:($m.Groups['sa'].Success)
        $b = ConvertTo-YakuAmountText -NumberText $m.Groups['b'].Value -UnitMode $UnitMode -Register $Register -Negative:($m.Groups['sb'].Success)
        $tokens.Add($a); $tokens.Add($b)
        return ($a + '~' + $b)
    })
    # 兆＋億
    $result = [regex]::Replace($result, "(?<s>[▲△])?(?<t>$num)\s*兆\s*(?<o>$num)\s*億円", {
        param($m)
        $t = ConvertTo-YakuDecimal $m.Groups['t'].Value; $o = ConvertTo-YakuDecimal $m.Groups['o'].Value
        if ($null -eq $t -or $null -eq $o) { $warnings.Add("unparsable: $($m.Value)"); return $m.Value }
        $txt = ConvertTo-YakuAmountText -NumberText (ConvertTo-YakuInvariantNumberText -Value ($t * 10000 + $o) -UseGrouping) -UnitMode $UnitMode -Register $Register -Negative:($m.Groups['s'].Success)
        $tokens.Add($txt); return $txt
    })
    $result = [regex]::Replace($result, "(?<s>[▲△])?(?<t>$num)\s*兆円", {
        param($m)
        $t = ConvertTo-YakuDecimal $m.Groups['t'].Value
        if ($null -eq $t) { return $m.Value }
        $txt = ConvertTo-YakuAmountText -NumberText (ConvertTo-YakuInvariantNumberText -Value ($t * 10000) -UseGrouping) -UnitMode $UnitMode -Register $Register -Negative:($m.Groups['s'].Success)
        $tokens.Add($txt); return $txt
    })
    $result = [regex]::Replace($result, "(?<s>[▲△])?(?<n>$num)\s*億円", {
        param($m)
        $txt = ConvertTo-YakuAmountText -NumberText $m.Groups['n'].Value -UnitMode $UnitMode -Register $Register -Negative:($m.Groups['s'].Success)
        $tokens.Add($txt); return $txt
    })
    # 全モード共通の単位
    foreach ($spec in @($g.Units.commonUnits)) {
        $ja = [string]$spec.ja; $en = [string]$spec.en; $factor = [decimal]$spec.factor; $integralOnly = $null -ne $spec.PSObject.Properties['integralOnly'] -and $spec.integralOnly
        $result = [regex]::Replace($result, "(?<s>[▲△])?(?<n>$num)\s*" + [regex]::Escape($ja), {
            param($m)
            $v = ConvertTo-YakuDecimal $m.Groups['n'].Value
            if ($null -eq $v) { return $m.Value }
            $v = $v * $factor
            if ($integralOnly -and $v -ne [decimal]::Truncate($v)) { $warnings.Add("non-integral: $($m.Value)"); return $m.Value }
            $grouping = (ConvertTo-YakuHalfWidthNumber $m.Groups['n'].Value).Contains(',') -or $v -ge 1000
            $n = ConvertTo-YakuInvariantNumberText -Value $v -UseGrouping:$grouping
            if ($m.Groups['s'].Success) { $n = '(' + $n + ')' }
            $txt = $n + ' ' + $en
            $tokens.Add($txt); return $txt
        })
    }
    # 残った ▲N / △N（単位なし・%）は丸括弧 (N) に統一。既存の括弧内なら自然に二重括弧になる。
    $result = [regex]::Replace($result, "[▲△]\s*(?<n>$num)", { param($m) return ('(' + (ConvertTo-YakuHalfWidthNumber $m.Groups['n'].Value) + ')') })
    return [pscustomobject]@{ Text = $result; Tokens = @($tokens.ToArray()); Warnings = @($warnings.ToArray()) }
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
        '(?i)^\s*100M\s+yen\s*$'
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
    foreach ($sp in $Spans) { if ($Start -lt [int]$sp.End -and $End -gt [int]$sp.Start) { return $true } }
    return $false
}

$script:YakuReservedPattern='\[\[[^\[\]\r\n]*\]\]|\[\[(?:ID|FIX):|YAKULINGO_END:[A-Za-z0-9_-]*|(?<![A-Za-z0-9_])(?:ctx|sheet|addr|role)=|\{\{[A-Z_]+\}\}'
function Protect-YakuReservedDelimiters([string]$Text,[int]$StartIndex){
    $map=@{}
    $builder=[Text.StringBuilder]::new()
    $offset=0
    foreach($match in [regex]::Matches($Text,$script:YakuReservedPattern)){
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
    $clean=[regex]::Replace($Text,$script:YakuReservedPattern,'_')
    $mask=New-YakuNumericMaskMap $clean
    $safe=[regex]::Replace($mask.Text,(Get-YakuMaskTokenPattern),'⟦#XXX⟧')
    return ($safe -replace '[\r\n|=]',' ').Replace('"',"'").Replace('[','(').Replace(']',')')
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
    $candidates = @([regex]::Matches($normalized, '\d[\d,]*(?:\.\d+)?'))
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
    foreach ($token in $keys) {
        $val = if ($Map -is [hashtable]) { [string]$Map[$token] } else { [string]$Map.$token }
        $result = $result.Replace([string]$token, $val)
    }
    return $result
}

function Remove-YakuStructuralTokens {
    # 送信直前ガードの対象外にする構造マーカー（ID・セル番地・要求 ID）。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $t = [regex]::Replace($t, '\[\[(?:ID|FIX):\d+\]\]', ' ')
    $t = [regex]::Replace($t, 'addr=[^\s|\]]+', 'addr=_')
    $t = [regex]::Replace($t, 'YAKULINGO_END:[A-Za-z0-9_\-]+', ' ')
    $t = [regex]::Replace($t, '⟪/?s\d+⟫', ' ')
    return $t
}

function Assert-YakuNumericMaskClean {
    <#
      送信直前ガード。マスク済み本文をもう一度マスクし、伏せる数値が 1 つでも残る、
      または部分マスク（\d⟦# 等）があれば ERR_NUMERIC_MASK_LEAK で送信を遮断する（フェイルクローズ）。
    #>
    param([AllowNull()][string]$Text, [string]$Location = 'unknown')
    if ([string]::IsNullOrEmpty($Text)) { return }
    $body = Remove-YakuStructuralTokens -Text $Text
    $problems = New-Object System.Collections.Generic.List[string]
    $again = New-YakuNumericMaskMap -Text $body
    if ([int]$again.MaskedCount -gt 0) { $problems.Add('unmasked=' + [int]$again.MaskedCount) }
    $normalized = ConvertTo-YakuMaskNormalizedText -Text $body
    $partial = [regex]::Matches($normalized, '\d⟦#|⟧\d|\d[,.]⟦#|⟧[,.]\d').Count
    if ($partial -gt 0) { $problems.Add('partial=' + $partial) }
    if ($problems.Count -eq 0) { return }
    $detail = ($problems -join ' ')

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
