# Audit.ps1 — 決定論的監査（⟦#ABC⟧ 1 対 1・符号極性・否定/条件・NG 語・未訳文字・スタイルタグ・膨張率）。

$script:YakuNegationTriggerJa = 'ない|ず|未|非|不|除く|除き|以外|場合|限り|以上|以下|未満|超|うち|※|但し|ただし'

function Test-YakuHasNegationTrigger {
    param([AllowNull()][string]$Text)
    return [regex]::IsMatch([string]$Text, $script:YakuNegationTriggerJa)
}

function Get-YakuEnglishLogicCategories {
    # 否定・除外・条件・比較・内訳の各カテゴリが訳文に現れているか。
    param([AllowNull()][string]$Text)
    $t = ' ' + ([string]$Text).ToLowerInvariant() + ' '
    $cats = New-Object System.Collections.Generic.List[string]
    $rules = [ordered]@{
        negation   = "(?<![a-z])(not|no|non-|never|without|cannot|can't|isn't|aren't|wasn't|weren't|doesn't|didn't|un[a-z]+ed)(?![a-z])"
        exclusion  = '(?<![a-z])(excl\.?|excluding|except|other than|aside from)(?![a-z])'
        condition  = '(?<![a-z])(if|unless|only|provided|subject to|when|where applicable)(?![a-z])'
        comparison = '(?<![a-z])(less than|more than|fewer than|over|under|below|above|at least|at most|up to|exceed(?:s|ed|ing)?|or more|or less)(?![a-z])'
        partitive  = '(?<![a-z])(of which|incl\.?|including|includes|among which)(?![a-z])'
        note       = '(\*|※|note:)'
    }
    foreach ($k in $rules.Keys) { if ([regex]::IsMatch($t, $rules[$k])) { $cats.Add($k) } }
    return ,$cats
}

function Get-YakuJapaneseLogicCategories {
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $cats = New-Object System.Collections.Generic.List[string]
    $rules = [ordered]@{
        # 丁寧体・過去形の否定（〜ません／〜なかった）も否定として数える（英→日の短縮で否定が落ちたことを検出するため）。
        negation = 'ない|ず|未|非|不|ません|なかっ'; exclusion = '除く|除き|以外'; condition = '場合|限り|但し|ただし'
        comparison = '以上|以下|未満|超'; partitive = 'うち|含む|内訳'; note = '※'
    }
    foreach ($k in $rules.Keys) { if ([regex]::IsMatch($t, $rules[$k])) { $cats.Add($k) } }
    return ,$cats
}

function Get-YakuSignProfile {
    # 伏せ字ごとの符号：負（括弧/▲/△/マイナス）・正（+）・%。
    param([AllowNull()][string]$Text)
    $profile = @{}
    $t = [string]$Text
    foreach ($m in [regex]::Matches($t, '⟦#[A-Z]{3}⟧')) {
        $tok = $m.Value
        if (-not $profile.ContainsKey($tok)) { $profile[$tok] = @{ Neg = $false; Plus = $false; Pct = $false } }
        $before = $t.Substring(0, $m.Index)
        $after = $t.Substring($m.Index + $m.Length)
        if ($before -match '(\(|▲|△|−|-|マイナス)\s*$' -and ($before -notmatch '[A-Za-z0-9]-\s*$')) {
            if ($before -match '\(\s*$') {
                # 会計負数は数値トークン直後で括弧が閉じる形 (N) / (N) oku / (N)bn / (N)% のみ。
                # (25%) や (3 companies) のような括弧内補足は負数と誤判定しない。
                if ($after -match '^\s*\)') { $profile[$tok].Neg = $true }
            }
            else { $profile[$tok].Neg = $true }
        }
        if ($before -match '\+\s*$') { $profile[$tok].Plus = $true }
        if ($after -match '^\s*(%|％|percent|pt|pts|ポイント)') { $profile[$tok].Pct = $true }
    }
    return $profile
}

function Test-YakuStyleTags {
    # ⟪s1⟫...⟪/s1⟫ の開閉整合（各 1 回・開き→閉じ・入れ子交差なし）。
    param([AllowNull()][string]$Text, [string[]]$ExpectedIds = @())
    $t = [string]$Text
    $seq = @([regex]::Matches($t, '⟪(/?)s(\d+)⟫'))
    if ($ExpectedIds.Count -eq 0) { return ($seq.Count -eq 0) }
    $open = $null; $seen = @{}
    foreach ($m in $seq) {
        $id = 's' + $m.Groups[2].Value
        $isClose = $m.Groups[1].Value -eq '/'
        if (-not ($ExpectedIds -contains $id)) { return $false }
        if (-not $isClose) {
            if ($null -ne $open -or $seen.ContainsKey($id)) { return $false }
            $open = $id
        } else {
            if ($open -ne $id) { return $false }
            $seen[$id] = $true; $open = $null
        }
    }
    if ($null -ne $open) { return $false }
    foreach ($id in $ExpectedIds) { if (-not $seen.ContainsKey($id)) { return $false } }
    return $true
}

function Get-YakuDisplayWidth {
    # 全角 2・半角 1 の概算表示幅。
    param([AllowNull()][string]$Text)
    $w = 0.0
    foreach ($ch in ([string]$Text).ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x2E80 -or ($c -ge 0x1100 -and $c -le 0x115F)) { $w += 2 } elseif ($c -eq 10) { } else { $w += 1 }
    }
    return $w
}

function Get-YakuExpansionRatio {
    param([AllowNull()][string]$Source, [AllowNull()][string]$Translation)
    $s = Get-YakuDisplayWidth $Source
    if ($s -le 0) { return 1.0 }
    return [Math]::Round((Get-YakuDisplayWidth $Translation) / $s, 2)
}

function Test-YakuTranslationAudit {
    <#
      1 項目の決定論的監査。戻り値：Ok / Issues(@{Code;Message}) / Text（NG 自動正規化後の訳文）
      -MaskedSource はマスク済み原文（スタイルタグ付きのまま）。
    #>
    param(
        [AllowNull()][string]$MaskedSource,
        [AllowNull()][string]$Translation,
        [string]$Direction = 'ja_to_en',
        [string[]]$StyleIds = @(),
        [switch]$SkipStyleCheck
    )
    $issues = New-Object System.Collections.Generic.List[object]
    $text = [string]$Translation
    if ([string]::IsNullOrWhiteSpace($text) -and -not [string]::IsNullOrWhiteSpace($MaskedSource)) {
        $issues.Add([pscustomobject]@{ Code = 'empty'; Message = 'empty translation' })
        return [pscustomobject]@{ Ok = $false; Issues = @($issues.ToArray()); Text = $text }
    }
    if ($Direction -eq 'ja_to_en') {
        $ng = Repair-YakuNgTerms -Text $text
        $text = $ng.Text
        foreach ($r in $ng.Remaining) { $issues.Add([pscustomobject]@{ Code = 'ng_term'; Message = "forbidden term '$($r.Match)' (use $($r.Replacement))" }) }
    }
    $integrity = Test-YakuNumericMaskIntegrity -MaskedSource $MaskedSource -Translated $text
    if (-not $integrity.Ok) {
        $parts = @()
        if ($integrity.Missing.Count) { $parts += ('missing placeholder ' + ($integrity.Missing -join ' ')) }
        if ($integrity.Duplicated.Count) { $parts += ('duplicated placeholder ' + ($integrity.Duplicated -join ' ')) }
        if ($integrity.Unexpected.Count) { $parts += ('unexpected placeholder ' + ($integrity.Unexpected -join ' ')) }
        $issues.Add([pscustomobject]@{ Code = 'placeholder'; Message = ($parts -join '; ') })
    } else {
        $sp = Get-YakuSignProfile -Text $MaskedSource
        $tp = Get-YakuSignProfile -Text $text
        foreach ($tok in $sp.Keys) {
            if (-not $tp.ContainsKey($tok)) { continue }
            if ($sp[$tok].Neg -ne $tp[$tok].Neg) { $issues.Add([pscustomobject]@{ Code = 'sign'; Message = "sign of $tok must be $(if ($sp[$tok].Neg) { 'negative (N)' } else { 'not negative' })" }) }
            if ($sp[$tok].Plus -and -not $tp[$tok].Plus -and -not $tp[$tok].Neg) { $issues.Add([pscustomobject]@{ Code = 'sign'; Message = "keep the + sign before $tok" }) }
            if ($sp[$tok].Pct -ne $tp[$tok].Pct) { $issues.Add([pscustomobject]@{ Code = 'percent'; Message = "keep % after $tok" }) }
        }
    }
    if ($Direction -eq 'ja_to_en') {
        $plain = [regex]::Replace($text, '⟪/?s\d+⟫|⟦#[A-Z]{3}⟧', '')
        if (Test-YakuHasJapanese $plain) { $issues.Add([pscustomobject]@{ Code = 'japanese_left'; Message = 'untranslated Japanese characters remain' }) }
    }
    if (-not $SkipStyleCheck) {
        if (-not (Test-YakuStyleTags -Text $text -ExpectedIds $StyleIds)) { $issues.Add([pscustomobject]@{ Code = 'style_tag'; Message = ('style tags must be kept as pairs: ' + (($StyleIds | ForEach-Object { "⟪$_⟫...⟪/$_⟫" }) -join ' ')) }) }
    }
    return [pscustomobject]@{ Ok = ($issues.Count -eq 0); Issues = @($issues.ToArray()); Text = $text }
}

function Test-YakuNumericSafetyOnly {
    # 再試行上限後の最終判定：数値・符号・未訳日本語のみ（タグ崩れはフォールバックで救済できる）。
    param($Audit)
    foreach ($i in @($Audit.Issues)) { if ($i.Code -in @('placeholder','sign','percent','japanese_left','empty','ng_term')) { return $false } }
    return $true
}

function Test-YakuShortenPreservesLogic {
    # 短縮案が数値・否定・条件を落としていないか。
    param([string]$Previous, [string]$Shortened, [string]$MaskedSource, [string]$Direction = 'ja_to_en')
    $integrity = Test-YakuNumericMaskIntegrity -MaskedSource $MaskedSource -Translated $Shortened
    if (-not $integrity.Ok) { return [pscustomobject]@{ Ok = $false; Reason = 'numbers' } }
    if ($Direction -eq 'ja_to_en') { $prev = Get-YakuEnglishLogicCategories $Previous; $now = Get-YakuEnglishLogicCategories $Shortened }
    else { $prev = Get-YakuJapaneseLogicCategories $Previous; $now = Get-YakuJapaneseLogicCategories $Shortened }
    foreach ($c in $prev) { if (-not $now.Contains($c)) { return [pscustomobject]@{ Ok = $false; Reason = "logic:$c" } } }
    $sp = Get-YakuSignProfile -Text $MaskedSource; $tp = Get-YakuSignProfile -Text $Shortened
    foreach ($tok in $sp.Keys) { if ($tp.ContainsKey($tok) -and $sp[$tok].Neg -ne $tp[$tok].Neg) { return [pscustomobject]@{ Ok = $false; Reason = 'sign' } } }
    return [pscustomobject]@{ Ok = $true; Reason = '' }
}

function Test-YakuReviewEditNumbers {
    # S4 直接編集：原文（実値）に含まれる数値・括弧マイナスが新しい訳文に残っているか。
    param([string]$SourceText, [string]$CurrentText, [string]$NewText)
    $tokens = Get-YakuProtectedNumberTokens -Text $CurrentText
    $missing = New-Object System.Collections.Generic.List[string]
    $norm = ConvertTo-YakuMaskNormalizedText $NewText
    foreach ($t in $tokens) { if (-not $norm.Contains((ConvertTo-YakuMaskNormalizedText $t))) { $missing.Add($t) } }
    return [pscustomobject]@{ Ok = ($missing.Count -eq 0); Missing = @($missing.ToArray()) }
}

function Get-YakuProtectedNumberTokens {
    # 保護数値トークン一覧（例 328 / (108)）。日付・期・箇条番号は除く。
    param([AllowNull()][string]$Text)
    $list = New-Object System.Collections.Generic.List[string]
    $s = [string]$Text
    if ([string]::IsNullOrEmpty($s)) { return ,$list }
    $masked = New-YakuNumericMaskMap -Text $s
    foreach ($tok in (Get-YakuNumericMaskTokens -Text $masked.Text)) {
        $val = [string]$masked.Map[$tok]
        $idx = $masked.Text.IndexOf($tok)
        $neg = $idx -gt 0 -and $masked.Text[$idx - 1] -eq '(' -and ($idx + $tok.Length) -lt $masked.Text.Length -and $masked.Text[$idx + $tok.Length] -eq ')'
        $v = if ($neg) { '(' + $val + ')' } else { $val }
        if (-not $list.Contains($v)) { $list.Add($v) }
    }
    return ,$list
}
