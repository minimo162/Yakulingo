# Audit.ps1 — 決定論的監査（⟦#ABC⟧ 1 対 1・符号極性・否定/条件・NG 語・未訳文字・スタイルタグ）。




$script:YakuPhrasalUp='(?<![a-z])(?:mov(?:e[ds]?|ing)|follow(?:s|ed|ing)?|set(?:s|ting)?|catch(?:es|ing)?|caught|sign(?:s|ed|ing)?)\s+up(?=\s+to\b)'
$script:YakuTotalRules=[ordered]@{
    total=@{Source='合計|総計'; Target='(?<![a-z])(?<!sub-)(?:total|sum|amt|amount)(?![a-z])'}
    subtotal=@{Source='小計'; Target='(?<![a-z])sub[-‑]?total(?![a-z])'}
}
$script:YakuTaxRules=[ordered]@{
    taxExcluded=@{Source='税抜き?|税別'; Target='(?<![a-z])(?:(?:excl\.?|exclud(?:ing|es?)|before|without|net of|pre|ex)[\s‑-]+(?:consumption\s+|sales\s+)?tax|tax[\s‑-]+(?:excluded|exclusive))(?![a-z])'}
    taxIncluded=@{Source='税込み?'; Target='(?<![a-z])(?:(?:incl\.?|includ(?:ing|es?)|with)[\s‑-]+(?:consumption\s+|sales\s+)?tax|tax[\s‑-]+(?:included|inclusive))(?![a-z])'}
}

function Get-YakuEnglishLogicCategories {
    # 否定・除外・条件・比較・内訳の各カテゴリが訳文に現れているか。
    param([AllowNull()][string]$Text)
    $t = ' ' + ([string]$Text).ToLowerInvariant() + ' '
    $t=$t -replace $script:YakuPhrasalUp,' '
    $cats = New-Object System.Collections.Generic.List[string]
    $rules = [ordered]@{
        negation   = "(?<![a-z])(not|no|non-|never|without|cannot|can't|isn't|aren't|wasn't|weren't|doesn't|didn't|un[a-z]+ed)(?![a-z])"
        exclusion  = '(?<![a-z])(excl\.?|excluding|except|other than|aside from)(?![a-z])'
        condition  = '(?<![a-z])(if|unless|only|provided|subject to|when|where applicable)(?![a-z])'
        # 「上記の金額（the amounts above are …）」のような位置の above・below は比較に数えない。
        comparison = '(?<![a-z])(less than|more than|fewer than|over|under|(?<!the )(?:below|above)(?!-|\s*(?:[.,;:)]|$|(?:do|does|did|is|are|was|were|has|have|had|includes?|excludes?|appl(?:y|ies)|shall|will|must|may|can)(?![a-z])))|at least|at most|up to|exceed(?:s|ed|ing)?|or more|or less)(?![a-z])'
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

function Get-YakuLogicDropWarnings {
    # 原文にある否定・条件・比較・除外が訳文から落ちていないかを、戻し訳なしで直接比べる（0 ターン）。
    param([AllowNull()][string]$Source,[AllowNull()][string]$Translation,[ValidateSet('ja_to_en','en_to_ja')][string]$Direction)
    $sets=@{
    ja_to_en=@{
        Ignore='なければな(?:らない|りません)|なくてはな(?:らない|りません)|ねばならない|かもしれ(?:ない|ません)|に違いない|少ない|欠かせ(?:ない|ません)|やむを得(?:ない|ず)|せざるを得(?:ない|ません)|申し訳(?:ない|ありません|ございません)|すみません|可能な限り|(?:できる|出来る)限り|必ず|まず|とりあえず|相変わらず|絶えず|少なからず|のみならず|に(?:かか|関)わらず|を問わず'
        Rules=[ordered]@{
            negation=@{
                Source='ない|ません|なかっ|せず|ず(?:に|、|。|$)|不可|未達|未定|未実施|未了|未完了|非該当'
                Target="(?<![a-z])(?:not|no|non|never|without|cannot|neither|nor|none|nothing|unable|fail(?:s|ed|ing|ure)?|lack(?:s|ed|ing)?|miss(?:es|ed|ing)?|short(?:fall)?|pending|absent|absence|prohibit(?:s|ed)?|tbd|to be determined)(?![a-z])|n't|(?<![a-z])un(?!der|til|it|ion|ique|iver|iform)[a-z]{3,}|(?<![a-z])(?:in|im|ir|il|dis)(?:sufficient|adequate|complete|eligible|valid|accurate|applicable|possible|regular|legal|approved|allowed|continued|qualified)"
            }
            condition=@{
                Source='場合|限り|但し|ただし|ならば|であれば|なければ|のみ|に限る'
                Target='(?<![a-z])(?:if|unless|only|provided|providing|subject to|when|whenever|where|in case|in the event|as long as|so long as|except|however|but|contingent|conditional|conditions?|assuming|otherwise|solely|exclusively|limited to|once|should|until|upon|to the extent)(?![a-z])'
            }
            comparison=@{
                Source='[#\d０-９][^、。\n]{0,8}?(?:以上|以下|未満|超)|超え|超過|上回|下回|半数以上|一定以上'
                Target='(?<![a-z])(?:less|more|fewer|greater|higher|lower|over|under|below|above|least|most|up to|exceed(?:s|ed|ing)?|minimum|maximum|min|max|within|beyond|than|surpass(?:es|ed|ing)?|outperform(?:s|ed|ing)?|underperform(?:s|ed|ing)?|majority)(?![a-z])|[<>≤≥≦≧]|#\+'
            }
            exclusion=@{
                Source='除く|除き|除い|以外|除外|対象外'
                Target='(?<![a-z])(?:excl\.?|ex-|exclud(?:e|es|ed|ing)|except|other than|aside from|apart from|outside|without|net of|but not|save for|not includ(?:e|ed|ing))(?![a-z])'
            }
        }
    }
    en_to_ja=@{
        Ignore=$script:YakuPhrasalUp
        Rules=[ordered]@{
            negation=@{
                Source="(?<![a-z])(?:not|never|cannot|without|neither|nor|none)(?![a-z])|n't|(?<![a-z])no(?![a-z.])"
                Target='ない|なく|なし|無|ません|なかっ|ず|ぬ|未|非|不|否|禁|欠|外|ゼロ|までに|以内'
            }
            condition=@{
                Source='(?<![a-z])(?:if|unless|only|provided that|subject to|in case|in the event|as long as)(?![a-z])'
                Target='場合|限|但し|ただし|なら|れば|たら|条件|のみ|だけ|しか|とき|時|際|前提|次第|応じ|もし'
            }
            comparison=@{
                Source='(?<![a-z])(?:less than|more than|fewer than|greater than|higher than|lower than|at least|at most|up to|or more|or less|or above|or below|exceed(?:s|ed|ing)?|below|above)(?![a-z])|(?<![a-z])(?:over|under)\s+[#\d$¥€£]'
                Target='以上|以下|未満|超|上回|下回|より|最大|最小|最低|最高|上限|下限|まで|満た|少なくとも|以内|上記|下記|前述|後述|高|低|多|少|前倒し|後ろ倒し|繰り上げ|繰り下げ|早め|遅らせ|短縮|削減'
            }
            exclusion=@{
                Source='(?<![a-z])(?:excl\.?|exclud(?:e|es|ed|ing)|except|other than|aside from|apart from)(?![a-z])'
                Target='除|以外|外|別|ほか|他|含ま(?:れ)?(?:ない|なかった|ず|ません)|含め(?:ない|なかった|ず|ません)'
            }
        }
    }
}
    $set=$sets[$Direction]
    if($Direction -eq 'ja_to_en'){
        foreach($rules in $script:YakuTaxRules,$script:YakuTotalRules){
            foreach($key in $rules.Keys){$set.Rules[$key]=$rules[$key]}
        }
    }
    $texts=foreach($value in $Source,$Translation){
        ([regex]::Replace([string]$value,'⟪/?s\d+⟫','') -replace '⟦#[A-Z]{3}⟧','#').ToLowerInvariant()
    }
    if($set.Ignore){$texts[0]=[regex]::Replace($texts[0],$set.Ignore,'')}
    foreach($category in $set.Rules.Keys){
        $rule=$set.Rules[$category]
        if([regex]::IsMatch($texts[0],$rule.Source) -and ![regex]::IsMatch($texts[1],$rule.Target)){$category}
    }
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
        # 最初の訳が税区分だけでも、短縮を待たずに通常の再翻訳へ回す。
        if($MaskedSource -match '合計|総計|小計' -and $MaskedSource -match '税抜|税別|税込'){
            foreach($code in Get-YakuLogicDropWarnings $MaskedSource $text $Direction){
                if($code -in 'total','subtotal','taxIncluded','taxExcluded'){
                    $issues.Add([pscustomobject]@{Code=$code;Message="keep $code in the tax label"})
                }
            }
        }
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
    # 伏せ字に数字が接していると、復元したときに別の数になる（1⟦#ABC⟧ → 172）。
    if ([regex]::IsMatch((ConvertTo-YakuMaskNormalizedText $text), $script:YakuPartialMaskPattern)) { $issues.Add([pscustomobject]@{ Code = 'placeholder'; Message = 'digits must not touch a placeholder' }) }
    if ($Direction -eq 'ja_to_en') {
        $plain = [regex]::Replace($text, '⟪/?s\d+⟫|⟦#[A-Z]{3}⟧', '')
        if (Test-YakuHasJapanese $plain) { $issues.Add([pscustomobject]@{ Code = 'japanese_left'; Message = 'untranslated Japanese characters remain' }) }
    }
    if (-not $SkipStyleCheck) {
        if (-not (Test-YakuStyleTags -Text $text -ExpectedIds $StyleIds)) { $issues.Add([pscustomobject]@{ Code = 'style_tag'; Message = ('style tags must be kept as pairs: ' + (($StyleIds | ForEach-Object { "⟪$_⟫...⟪/$_⟫" }) -join ' ')) }) }
    }
    return [pscustomobject]@{ Ok = ($issues.Count -eq 0); Issues = @($issues.ToArray()); Text = $text }
}

function Test-YakuShortenPreservesLogic {
    # 短縮案が数値・否定・条件を落としていないか。
    param([string]$Previous, [string]$Shortened, [string]$MaskedSource, [string]$Direction = 'ja_to_en')
    $integrity = Test-YakuNumericMaskIntegrity -MaskedSource $MaskedSource -Translated $Shortened
    if (-not $integrity.Ok) { return [pscustomobject]@{ Ok = $false; Reason = 'numbers' } }
    if($Direction -eq 'ja_to_en'){
        foreach($key in $script:YakuTotalRules.Keys){
            $rule=$script:YakuTotalRules[$key]
            if($MaskedSource -match $rule.Source -and $Shortened -notmatch $rule.Target){
                return [pscustomobject]@{Ok=$false;Reason="logic:$key"}
            }
        }
        foreach($key in $script:YakuTaxRules.Keys){
            $rule=$script:YakuTaxRules[$key]
            if(($MaskedSource -match $rule.Source -or $Previous -match $rule.Target) -and $Shortened -notmatch $rule.Target){
                return [pscustomobject]@{Ok=$false;Reason="logic:$key"}
            }
            # 同じ税区分の言い換えは一般の除外・内訳表現とは別に比較する。
            $Previous=$Previous -replace $rule.Target,' '
            $Shortened=$Shortened -replace $rule.Target,' '
        }
    }
    if ($Direction -eq 'ja_to_en') { $prev = Get-YakuEnglishLogicCategories $Previous; $now = Get-YakuEnglishLogicCategories $Shortened }
    else { $prev = Get-YakuJapaneseLogicCategories $Previous; $now = Get-YakuJapaneseLogicCategories $Shortened }
    foreach ($c in $prev) { if (-not $now.Contains($c)) { return [pscustomobject]@{ Ok = $false; Reason = "logic:$c" } } }
    $sp = Get-YakuSignProfile -Text $MaskedSource; $tp = Get-YakuSignProfile -Text $Shortened
    foreach ($tok in $sp.Keys) { if ($tp.ContainsKey($tok) -and $sp[$tok].Neg -ne $tp[$tok].Neg) { return [pscustomobject]@{ Ok = $false; Reason = 'sign' } } }
    return [pscustomobject]@{ Ok = $true; Reason = '' }
}

function Test-YakuHeavyShortening($Direction,[int]$SourceWidth,[int]$ResultWidth,[int]$InitialWidth){
    ($Direction -eq 'ja_to_en' -and $SourceWidth -ge 18 -and $ResultWidth -lt $SourceWidth*0.65) -or
    ($Direction -eq 'en_to_ja' -and $SourceWidth -ge 24 -and $ResultWidth -lt $SourceWidth*0.38) -or
    ($SourceWidth -ge 18 -and $ResultWidth -lt $SourceWidth*0.80 -and $ResultWidth -lt $InitialWidth*0.65)
}
