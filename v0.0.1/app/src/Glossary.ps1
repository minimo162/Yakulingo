# Glossary.ps1 — 統合用語集（同梱＋ユーザー用語集の最優先マージ）・完全一致/正規表現/文脈置換・NG 検査。

$script:YakuGlossaryCache = $null
$script:YakuJaCharPattern = '[぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ々〆]'

function Test-YakuHasJapanese {
    param([AllowNull()][string]$Text)
    return [regex]::IsMatch([string]$Text, $script:YakuJaCharPattern)
}

function Get-YakuGlossKey {
    # v31.3 と同じ鍵：NFKC・<u> 除去・空白除去。
    param([AllowNull()][string]$Text)
    $t = [regex]::Replace([string]$Text, '</?u>', '')
    try { $t = $t.Normalize([Text.NormalizationForm]::FormKC) } catch {}
    return [regex]::Replace($t, '\s+', '')
}

function Get-YakuEnglishKey {
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    try { $t = $t.Normalize([Text.NormalizationForm]::FormKC) } catch {}
    return ([regex]::Replace($t.Trim(), '\s+', ' ')).ToLowerInvariant()
}

function Split-YakuCsvLine {
    param([string]$Line)
    $fields = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQ = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($inQ) {
            if ($ch -eq '"') { if ($i + 1 -lt $Line.Length -and $Line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ } else { $inQ = $false } }
            else { [void]$sb.Append($ch) }
        } else {
            if ($ch -eq '"') { $inQ = $true } elseif ($ch -eq ',') { $fields.Add($sb.ToString()); [void]$sb.Clear() } else { [void]$sb.Append($ch) }
        }
    }
    $fields.Add($sb.ToString())
    return ,$fields.ToArray()
}

function Read-YakuGlossaryCsv {
    param([string]$Path)
    $rows = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return ,$rows }
    foreach ($line in ([IO.File]::ReadAllText($Path) -split "`r?`n")) {
        $l = $line.TrimStart([char]0xFEFF)
        if ([string]::IsNullOrWhiteSpace($l) -or $l.StartsWith('#')) { continue }
        $f = Split-YakuCsvLine -Line $l
        if ($f.Count -lt 2 -or [string]::IsNullOrWhiteSpace($f[0]) -or [string]::IsNullOrWhiteSpace($f[1])) { continue }
        $variants = @(($f[1] -split '\|') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
        if ($variants.Count -eq 0) { continue }
        $rows.Add([pscustomobject]@{ Source = $f[0].Trim(); Variants = $variants; Scope = $(if ($f.Count -ge 3) { $f[2].Trim() } else { '' }) })
    }
    return ,$rows
}

function Get-YakuGlossaryFileStamp {
    param([string[]]$Paths)
    $parts = foreach ($p in $Paths) {
        if (Test-Path -LiteralPath $p -PathType Leaf) { $i = Get-Item -LiteralPath $p; '{0}|{1}|{2}' -f $p, $i.Length, $i.LastWriteTimeUtc.Ticks } else { "$p|-" }
    }
    return ($parts -join ';')
}


function Get-YakuUserTerms {
    $file=Join-Path (Get-YakuDataDir) 'glossary.tsv'
    if([IO.File]::Exists($file)){
        foreach($line in [IO.File]::ReadAllLines($file)){
            $fields=$line.Split([char]9)
            if($fields.Length -ne 2){throw 'invalid_glossary'}
            [pscustomobject]@{Source=$fields[0];Target=$fields[1];Variants=@($fields[1]);Scope=''}
        }
    }
}
function Set-YakuUserTerm([ValidateSet('POST','PUT','DELETE')]$Method,[string]$Source,[string]$Target){
    $key=Get-YakuGlossKey $Source
    if(!$key -or ($Method -ne 'DELETE' -and !$Target.Trim()) -or ($Source+$Target) -match '[\x00-\x1f]'){throw 'invalid_term'}
    $terms=@(Get-YakuUserTerms)
    $rest=@($terms | Where-Object {(Get-YakuGlossKey $_.Source) -ne $key})
    if(($Method -eq 'POST') -ne ($rest.Count -eq $terms.Count)){throw 'term_conflict'}
    $lines=@($rest | ForEach-Object {$_.Source+[char]9+$_.Target})
    if($Method -ne 'DELETE'){$lines+=($Source.Trim()+[char]9+$Target.Trim())}
    Save-YakuData 'glossary.tsv' ($lines -join [Environment]::NewLine)
    $script:YakuGlossaryCache=$null
}
function Test-YakuUserTerm([string]$Text,$Direction){
    $glossary=Get-YakuGlossary
    $key=if($Direction -eq 'en_to_ja'){$glossary.Reverse[(Get-YakuEnglishKey $Text)]}else{Get-YakuGlossKey $Text}
    $key -and $glossary.ExactSource.ContainsKey($key) -and $glossary.ExactSource[$key] -eq 'user'
}
function Get-YakuGlossary {
    param([switch]$Force)
    $dataDir = Join-Path (Get-YakuAppRoot) 'data'
    $userDir = Get-YakuDataDir
    $files = @(
        (Join-Path $dataDir 'glossary_merged.tsv'), (Join-Path $dataDir 'glossary_ng.txt'), (Join-Path $dataDir 'prompt_glossary.csv'), (Join-Path $dataDir 'units.json'),
        (Join-Path $userDir 'glossary.tsv')
    )
    $stamp = Get-YakuGlossaryFileStamp -Paths $files
    if (-not $Force -and $null -ne $script:YakuGlossaryCache -and $script:YakuGlossaryCache.Stamp -eq $stamp) { return $script:YakuGlossaryCache }

    $exact = @{}; $exactSource = @{}; $textlink = @{}; $patterns = New-Object System.Collections.Generic.List[object]; $context = @{}
    $reverse = @{}
    foreach ($line in ([IO.File]::ReadAllText($files[0]) -split "`r?`n")) {
        $l = $line.TrimStart([char]0xFEFF)
        if ([string]::IsNullOrWhiteSpace($l) -or $l.StartsWith('#')) { continue }
        $c = $l.Split("`t")
        if ($c.Count -lt 3) { continue }
        switch ($c[0]) {
            'E' { if (-not $exact.ContainsKey($c[1])) { $exact[$c[1]] = $c[2]; $exactSource[$c[1]] = $c[3] } }
            'L' { $textlink[$c[1]] = $c[2] }
            'P' { $patterns.Add([pscustomobject]@{ Regex = New-Object regex($c[1], [Text.RegularExpressions.RegexOptions]::CultureInvariant); Replacement = $c[2] }) }
            'X' { $context[$c[1]] = $c[2] }
        }
    }
    $userRows = @(Get-YakuUserTerms)
    foreach ($r in $userRows) { $k = Get-YakuGlossKey $r.Source; $exact[$k] = [string]$r.Variants[0]; $exactSource[$k] = 'user' }
    foreach ($k in @($exact.Keys)) {
        $ek = Get-YakuEnglishKey $exact[$k]
        if ($ek -ne '' -and (-not $reverse.ContainsKey($ek) -or $exactSource[$k] -eq 'user')) { $reverse[$ek] = $k }
    }

    $ng = New-Object System.Collections.Generic.List[object]
    foreach ($line in ([IO.File]::ReadAllText($files[1]) -split "`r?`n")) {
        $l = $line.TrimStart([char]0xFEFF)
        if ([string]::IsNullOrWhiteSpace($l) -or $l.StartsWith('#')) { continue }
        $c = $l.Split("`t")
        if ($c.Count -lt 3) { continue }
        $ng.Add([pscustomobject]@{ Regex = New-Object regex($c[0]); Pattern = $c[0]; Replacement = $c[1]; Mode = $c[2].Trim() })
    }

    $prompt = New-Object System.Collections.Generic.List[object]
    $seenPrompt = @{}
    $promptSources = New-Object System.Collections.Generic.List[object]
    foreach ($x in $userRows) { $promptSources.Add($x) }
    foreach ($x in (Read-YakuGlossaryCsv -Path $files[2])) { $promptSources.Add($x) }
    foreach ($r in $promptSources) {
        $k = Get-YakuGlossKey $r.Source
        if ($k -eq '' -or $seenPrompt.ContainsKey($k)) { continue }
        $seenPrompt[$k] = $true
        $prompt.Add([pscustomobject]@{ Source = $r.Source; Key = $k; Variants = $r.Variants; Scope = $r.Scope })
    }
    $units = [IO.File]::ReadAllText($files[3]) | ConvertFrom-Json

    $fpSource = New-Object System.Text.StringBuilder
    foreach ($p in $files) { if (Test-Path -LiteralPath $p -PathType Leaf) { [void]$fpSource.Append([IO.File]::ReadAllText($p)) } }
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $fp = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($fpSource.ToString())) | Select-Object -First 8 | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }

    # 数字を含む用語だけをマスク保護スパン用に別保持（全件照合を避ける）。
    $digitTerms = New-Object System.Collections.Generic.List[string]
    foreach ($k in $exact.Keys) { if ($k -match '\d' -and $k.Length -ge 2) { $digitTerms.Add($k) } }
    foreach ($p in $prompt) { if ($p.Key -match '\d' -and $p.Key.Length -ge 2) { $digitTerms.Add($p.Key) } }

    $script:YakuGlossaryCache = [pscustomobject]@{
        Stamp = $stamp; Fingerprint = $fp; Exact = $exact; ExactSource = $exactSource; TextLink = $textlink; Patterns = $patterns; Context = $context
        Reverse = $reverse; Ng = $ng; Prompt = $prompt; Units = $units; DigitTerms = @($digitTerms | Sort-Object Length -Descending -Unique)
        UserEntryCount = $userRows.Count
    }
    return $script:YakuGlossaryCache
}

function Get-YakuStandaloneUnitLabel {
    # 数値を含まない単独単位ラベル（(億円) / 単位：億円）。1.2bn モードでも 100M yen にする（10 倍ズレ防止）。
    param([AllowNull()][string]$Text, [string]$UnitMode = 'oku')
    $g = Get-YakuGlossary
    $mode = $g.Units.modes.$UnitMode
    if ($null -eq $mode) { $mode = $g.Units.modes.oku }
    $k = Get-YakuGlossKey $Text
    switch -Regex ($k) {
        '^[\(\[]億円[\)\]]$' { return [string]$mode.standaloneParen }
        '^単位[:]?億円$' { return [string]$mode.standaloneUnit }
        '^億円$' { if ($UnitMode -eq 'oku') { return 'oku' } else { return '100M yen' } }
    }
    return $null
}

function Resolve-YakuGlossaryExact {
    <#
      セル全体の完全一致（Step 0）。見つからなければ $null。
      -TextLink はセルリンク（TxLink）のリンク元セル用の L| 訳を優先する。
    #>
    param([AllowNull()][string]$Text, [string]$Direction = 'ja_to_en', [string]$UnitMode = 'oku', [switch]$TextLink, [string[]]$SheetTexts = @())
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $g = Get-YakuGlossary
    if ($Direction -eq 'en_to_ja') {
        $ek = Get-YakuEnglishKey $Text
        if ($ek -eq '(oku)' -or $ek -eq '(100m yen)') { return '(億円)' }
        if ($g.Reverse.ContainsKey($ek)) { return [string]$g.Reverse[$ek] }
        # bn / 100M_yen で出力した表ラベル（Revenue (100M yen) 等）も oku 表記の正本へ戻して逆引きする。
        $okuKey = Get-YakuEnglishKey (Convert-YakuGlossaryUnitLabelToOku -Text $Text)
        if ($okuKey -ne $ek -and $g.Reverse.ContainsKey($okuKey)) { return [string]$g.Reverse[$okuKey] }
        return $null
    }
    $unitLabel = Get-YakuStandaloneUnitLabel -Text $Text -UnitMode $UnitMode
    if ($null -ne $unitLabel) { return $unitLabel }
    $k = Get-YakuGlossKey $Text
    if ($TextLink -and $g.TextLink.ContainsKey($k)) { return (Convert-YakuGlossaryUnitLabel -Text ([string]$g.TextLink[$k]) -UnitMode $UnitMode) }
    if ($g.Exact.ContainsKey($k)) { return (Convert-YakuGlossaryUnitLabel -Text ([string]$g.Exact[$k]) -UnitMode $UnitMode) }
    if ($g.Context.ContainsKey($k) -and $SheetTexts.Count -gt 0) {
        $re = New-Object regex([string]$g.Context[$k])
        $quarters = New-Object System.Collections.Generic.List[string]
        foreach ($t in $SheetTexts) { $m = $re.Match((Get-YakuGlossKey $t)); if ($m.Success) { $quarters.Add($m.Groups[2].Value) } }
        if ($quarters.Count -ge 2) { if ($quarters[0] -eq $quarters[1]) { return 'YoY' } else { return 'QoQ' } }
    }
    foreach ($p in $g.Patterns) {
        $m = $p.Regex.Match($k)
        if ($m.Success) {
            $out = $p.Regex.Replace($k, [string]$p.Replacement)
            if ($out.Contains('{UNIT_OKU}')) { $out = Convert-YakuUnitOkuPlaceholder -Text $out -UnitMode $UnitMode }
            return $out
        }
    }
    return $null
}

function Convert-YakuGlossaryUnitLabel {
    <#
      用語集訳（v31.3 / V91.60 補完）に直書きされた単位ラベル (oku) ・ /oku を unitMode に連動させる。
        oku      : そのまま
        bn / 100M_yen : (oku) → (100M yen)、k units/oku → k units/100M yen
      bn でも表ラベルは 100M yen（表本体の数値セルは換算しないため 10 倍ズレを防ぐ）。
    #>
    param([AllowNull()][string]$Text, [string]$UnitMode = 'oku')
    $t = [string]$Text
    if ([string]::IsNullOrEmpty($t) -or $UnitMode -notin @('bn', '100M_yen')) { return $t }
    if ($t.Trim() -eq 'oku') { return '100M yen' }
    $t = [regex]::Replace($t, '[\(（]\s*oku\s*[\)）]', '(100M yen)')
    $t = [regex]::Replace($t, '/\s*oku(?![A-Za-z])', '/100M yen')
    $t = [regex]::Replace($t, '(?i)\bUnit\s*:\s*oku(?![A-Za-z])', 'Unit: 100M yen')
    return $t
}

function Convert-YakuGlossaryUnitLabelToOku {
    # Convert-YakuGlossaryUnitLabel の逆（英→日の逆引き用）。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $t = [regex]::Replace($t, '(?i)\(\s*100M\s+yen\s*\)', '(oku)')
    $t = [regex]::Replace($t, '(?i)/\s*100M\s+yen(?![A-Za-z])', '/oku')
    return $t
}

function Convert-YakuUnitOkuPlaceholder {
    # 「222 {UNIT_OKU}」「(45) {UNIT_OKU}」を unitMode に合わせて書き換える（本文の文として扱う）。
    param([string]$Text, [string]$UnitMode = 'oku')
    return [regex]::Replace($Text, '(?<neg>\()?(?<num>[0-9][0-9,]*(?:\.[0-9]+)?)(?<close>\))?\s*\{UNIT_OKU\}', {
        param($m)
        $n = $m.Groups['num'].Value
        $neg = $m.Groups['neg'].Success -and $m.Groups['close'].Success
        $amount = ConvertTo-YakuAmountText -NumberText $n -UnitMode $UnitMode -Register 'body' -Negative:$neg
        return $amount
    })
}

function Get-YakuNormalizedIndexMap {
    # 1 文字ずつ NFKC・空白除去した文字列と、元テキスト位置への対応表を作る。
    param([AllowNull()][string]$Text)
    $sb = New-Object System.Text.StringBuilder
    $map = New-Object System.Collections.Generic.List[int]
    $s = [string]$Text
    for ($i = 0; $i -lt $s.Length; $i++) {
        $ch = [string]$s[$i]
        if ([char]::IsHighSurrogate($s[$i]) -and $i + 1 -lt $s.Length) { $ch = $s.Substring($i, 2) }
        $n = $ch
        try { $n = $ch.Normalize([Text.NormalizationForm]::FormKC) } catch {}
        foreach ($c in $n.ToCharArray()) {
            if ([char]::IsWhiteSpace($c)) { continue }
            [void]$sb.Append($c); $map.Add($i)
        }
        if ($ch.Length -eq 2) { $i++ }
    }
    return [pscustomobject]@{ Text = $sb.ToString(); Map = $map }
}

function Get-YakuGlossarySpans {
    # 数字を含む用語集一致スパン（CX-50・AAT OP(50%) 等）を元テキスト上の範囲で返す。マスク対象外にする。
    param([AllowNull()][string]$Text)
    $spans = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrEmpty($Text)) { return ,$spans }
    $g = Get-YakuGlossary
    $nm = Get-YakuNormalizedIndexMap -Text $Text
    if ($nm.Text.Length -eq 0) { return ,$spans }
    foreach ($term in $g.DigitTerms) {
        $start = 0
        while ($start -lt $nm.Text.Length) {
            $idx = $nm.Text.IndexOf($term, $start, [StringComparison]::Ordinal)
            if ($idx -lt 0) { break }
            $endIdx = $idx + $term.Length - 1
            $spans.Add([pscustomobject]@{ Start = [int]$nm.Map[$idx]; End = [int]$nm.Map[$endIdx] + 1 })
            $start = $idx + $term.Length
        }
    }
    return ,$spans
}

function Get-YakuPromptGlossaryMatches {
    <#
      原文に出現した語のみを最長一致優先・重なりなしで最大 Limit 件返す（文中注入用）。
      戻り値：@{ Source; Target; Variants }
    #>
    param([AllowNull()][string]$Text, [string]$Direction = 'ja_to_en', [int]$Limit = 48, [string]$UnitMode = 'oku')
    $result = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($Text)) { return ,$result }
    $g = Get-YakuGlossary
    if ($Direction -eq 'en_to_ja') {
        $lower = (Get-YakuEnglishKey $Text)
        $cands = New-Object System.Collections.Generic.List[object]
        foreach ($k in $g.Exact.Keys) {
            $en = [string]$g.Exact[$k]
            $ek = Get-YakuEnglishKey $en
            if ($ek.Length -lt 2) { continue }
            if ($ek -match '^[a-z]' ) { $pat = '(?<![a-z])' + [regex]::Escape($ek) + '(?![a-z])' } else { $pat = [regex]::Escape($ek) }
            if ([regex]::IsMatch($lower, $pat)) { $cands.Add([pscustomobject]@{ Source = $en; Target = $k; Variants = @($k); Len = $ek.Length }) }
        }
        foreach ($c in @($cands | Sort-Object Len -Descending | Select-Object -First $Limit)) { $result.Add($c) }
        return ,$result
    }
    $nm = Get-YakuNormalizedIndexMap -Text $Text
    $taken = New-Object bool[] ($nm.Text.Length + 1)
    $cands = New-Object System.Collections.Generic.List[object]
    foreach ($p in $g.Prompt) { if ($p.Key.Length -ge 1 -and $nm.Text.Contains($p.Key)) { $cands.Add([pscustomobject]@{ Key = $p.Key; Source = $p.Source; Variants = $p.Variants; Kind = 'prompt' }) } }
    foreach ($k in $g.Exact.Keys) {
        if ($k.Length -lt 2 -or -not (Test-YakuHasJapanese $k)) { continue }
        if ($nm.Text.Contains($k)) { $cands.Add([pscustomobject]@{ Key = $k; Source = $k; Variants = @([string]$g.Exact[$k]); Kind = 'exact' }) }
    }
    foreach ($c in @($cands | Sort-Object { $_.Key.Length } -Descending)) {
        if ($result.Count -ge $Limit) { break }
        $idx = $nm.Text.IndexOf($c.Key, [StringComparison]::Ordinal)
        $free = $false
        while ($idx -ge 0) {
            $ok = $true
            for ($j = $idx; $j -lt $idx + $c.Key.Length; $j++) { if ($taken[$j]) { $ok = $false; break } }
            if ($ok) { for ($j = $idx; $j -lt $idx + $c.Key.Length; $j++) { $taken[$j] = $true }; $free = $true; break }
            $idx = $nm.Text.IndexOf($c.Key, $idx + 1, [StringComparison]::Ordinal)
        }
        if ($free) {
            $tgt = Convert-YakuGlossaryUnitLabel -Text ([string]$c.Variants[0]) -UnitMode $UnitMode
            $vars = @($c.Variants | ForEach-Object { Convert-YakuGlossaryUnitLabel -Text ([string]$_) -UnitMode $UnitMode })
            $result.Add([pscustomobject]@{ Source = $c.Source; Target = $tgt; Variants = $vars })
        }
    }
    return ,$result
}

function Find-YakuNgTerms {
    # 訳文に含まれる禁止旧表記。戻り値：@{ Pattern; Replacement; Mode; Match }
    param([AllowNull()][string]$Text)
    $hits = New-Object System.Collections.Generic.List[object]
    $g = Get-YakuGlossary
    foreach ($r in $g.Ng) {
        $m = $r.Regex.Match([string]$Text)
        if ($m.Success) { $hits.Add([pscustomobject]@{ Pattern = $r.Pattern; Replacement = $r.Replacement; Mode = $r.Mode; Match = $m.Value }) }
    }
    return ,$hits
}

function Repair-YakuNgTerms {
    # auto 指定の NG 語は正規表現で自動正規化し、retry 指定が残れば Remaining に返す。
    param([AllowNull()][string]$Text)
    $g = Get-YakuGlossary
    $t = [string]$Text
    $fixed = 0
    foreach ($r in $g.Ng) {
        if ($r.Mode -ne 'auto') { continue }
        $n = $r.Regex.Matches($t).Count
        if ($n -gt 0) { $t = $r.Regex.Replace($t, ($r.Replacement -replace '\$', '$$')); $fixed += $n }
    }
    $remaining = Find-YakuNgTerms -Text $t
    return [pscustomobject]@{ Text = $t; Fixed = $fixed; Remaining = $remaining }
}
