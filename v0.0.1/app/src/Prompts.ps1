function Get-YakuPromptTemplate {
    param([string]$Name)
    return [IO.File]::ReadAllText((Join-Path (Get-YakuAppRoot) ('prompts\' + $Name + '.txt')))
}

function Get-YakuUnitRuleText {
    param([string]$UnitMode)
    switch ($UnitMode) {
        'bn' { return 'Amounts already converted to billions are written as ⟦#ABC⟧bn; keep "bn" attached. Standalone unit labels are written as (100M yen) / Unit: 100M yen and must stay so.' }
        '100M_yen' { return 'Amounts in 100 million yen: in sentences write "⟦#ABC⟧ hundred million yen"; in tables and notes keep "⟦#ABC⟧ (100M yen)". Standalone unit labels stay (100M yen).' }
        default { return 'Amounts in 100 million yen are written as "⟦#ABC⟧ oku"; keep "oku" exactly. Standalone unit labels are (oku) / Unit: oku.' }
    }
}

function Get-YakuLimitRuleText {
    # 有効視覚枠から求めた文字数の目安（文脈欄の max=N）の読み方。
    param([string]$Direction)
    if ($Direction -eq 'en_to_ja') { return '文脈の max=N は、そのセルや図形に入る文字数です（伏せ字 ⟦#ABC⟧ は 6 文字と数えます）。ルール 1〜3 を守れる範囲で N 文字以内の表現を選んでください。語や文を途中で切らないでください。' }
    return 'max=N in the context is how many characters fit the cell or shape, counting a placeholder such as ⟦#ABC⟧ as 6. Choose formal wording that stays within N characters whenever rules 1 to 3 allow it; the glossary abbreviation or a standard business abbreviation (No., Dept., Qty., Amt.) may then replace the full term. Never cut a word or a sentence off to meet the number. Drop unnecessary articles, prepositions and filler before core terms such as aging, renewal, replacement and manual. Never invent Apply. Dept. or Apply Dept. Use Applicant Dept. or Req. Dept. for 申請部署 and Approval or Appr. for 承認. Use excl. tax for 税抜 and incl. tax for 税込. Never omit tax.'
}

function New-YakuTranslatePrompt {
    param([object[]]$Items, [string]$Direction, [string]$UnitMode, [string]$RequestId, [int]$GlossaryLimit = 48, [string[]]$Corrections = @())
    # 文書や字幕は、経理向けでない汎用の指示で訳す（Rule に文体などの枠が入っている）。
    if ($Items[0].Rule -is [hashtable]) { return New-YakuModeTranslatePrompt $Items $Items[0].Rule $Direction $UnitMode $RequestId $Corrections }
    $tplName = if ($Direction -eq 'en_to_ja') { 'translate_en_to_ja' } else { 'translate_ja_to_en' }
    $tpl = Get-YakuPromptTemplate $tplName
    $itemsSb = New-Object System.Text.StringBuilder
    $allText = New-Object System.Text.StringBuilder
    foreach ($it in $Items) {
        $ctxParts = @(('sheet=' + [string]$it.CtxSheet), ('addr=' + [string]$it.Addr), ('role=' + [string]$it.Role))
        if (-not [string]::IsNullOrWhiteSpace([string]$it.CtxText)) { $ctxParts += ('ctx="' + [string]$it.CtxText + '"') }
        if ($it.MaxChars -gt 0) { $ctxParts += ('max=' + [int]$it.MaxChars) }
        [void]$itemsSb.AppendLine(('[[ID:{0}]] [{1}] {2}' -f $it.Id, ($ctxParts -join ' | '), [string]$it.Masked))
        [void]$allText.AppendLine([string]$it.Masked)
    }
    $itemsBlock = $itemsSb.ToString().TrimEnd()
    if ($Corrections.Count -gt 0) { $itemsBlock = $itemsBlock + "`n`nCORRECTIONS REQUIRED (previous attempt failed):`n" + ($Corrections -join "`n") }
    Assert-YakuNumericMaskClean -Text $itemsBlock -Location 'pass1'
    $gl = New-Object System.Text.StringBuilder
    foreach ($m in (Get-YakuPromptGlossaryMatches -Text $allText.ToString() -Direction $Direction -Limit $GlossaryLimit -UnitMode $UnitMode)) { [void]$gl.AppendLine(('・{0} => {1}' -f $m.Source, $m.Target)) }
    if($Items.Count -eq 1 -and $gl.Length -eq 0){
        $exact=Resolve-YakuGlossaryExact $Items[0].Masked $Direction $UnitMode
        if($exact){[void]$gl.AppendLine(('・{0} => {1}' -f $Items[0].Masked,$exact))}
    }
    if ($gl.Length -eq 0) { [void]$gl.AppendLine('・(none)') }
    $rules = @($Items | ForEach-Object { $_.Rule } | Where-Object { $_ } | Select-Object -Unique)
    if (@($Items | Where-Object { $_.MaxChars -gt 0 }).Count) { $rules += Get-YakuLimitRuleText $Direction }
    $number = if ($Direction -eq 'en_to_ja') { 7 } else { 10 }
    $extra = -join @(foreach ($rule in $rules) { "`n$number. $rule"; $number++ })
    return $tpl.Replace('{{EXTRA_RULES}}', $extra).Replace('{{UNIT_RULE}}', (Get-YakuUnitRuleText $UnitMode)).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{GLOSSARY}}', [regex]::Replace($gl.ToString().TrimEnd(),$script:YakuReservedPattern,'_')).Replace('{{ITEMS}}', $itemsBlock)
}

# Pass 2 の 1 ペア＝ 1 行契約のための可逆改行トークン（' / ' は原文中のスラッシュと区別できず復元できない）。
$script:YakuAuditNewlineToken = '⏎'

function ConvertTo-YakuAuditLine {
    param([AllowNull()][string]$Text)
    return ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", $script:YakuAuditNewlineToken)
}

function New-YakuAuditPrompt {
    param([object[]]$Pairs, [string]$RequestId)
    $tpl = Get-YakuPromptTemplate 'audit_completeness'
    $sb = New-Object System.Text.StringBuilder
    $guard = New-Object System.Text.StringBuilder
    foreach ($p in $Pairs) {
        $source = '[[ID:{0}]] SOURCE: {1}' -f $p.Id, (ConvertTo-YakuAuditLine ([string]$p.Masked))
        [void]$sb.AppendLine($source).AppendLine('TRANSLATION: ' + (ConvertTo-YakuAuditLine ([string]$p.Translation)))
        [void]$guard.AppendLine($source).AppendLine('TRANSLATION: ' + (ConvertTo-YakuAuditLine (Get-YakuGuardText $p.Masked $p.Translation)))
    }
    Assert-YakuNumericMaskClean -Text $guard.ToString() -Location 'pass2'
    return $tpl.Replace('{{REQUEST_ID}}', $RequestId).Replace('{{PAIRS}}', $sb.ToString().TrimEnd())
}

function New-YakuShortenPrompt {
    # 英→日は日本語の短縮指示（shorten_formal_ja）、日→英は英語の短縮指示（shorten_formal）。
    # MaxChars を渡すと文字数の上限を書き添える。Items（Masked・Current・Role・MaxChars）を渡すと、上限つきの複数項目版（shorten_fit）を作る。
    param([string]$MaskedSource, [string]$MaskedCurrent, [string]$Role, [string]$RequestId, [string]$Direction = 'ja_to_en', [int]$MaxChars = 0, [object[]]$Items = @())
    $japanese = $Direction -eq 'en_to_ja'
    if ($Items.Count) {
        $n = 0
        $lines = foreach ($it in $Items) { $n++; '[[ID:{0}]] [role={1} | max={2}]' -f $n, $it.Role, [int]$it.MaxChars; '[[SOURCE]] ' + $it.Masked; '[[CURRENT]] ' + $it.Current }
        foreach ($it in $Items) { Assert-YakuNumericMaskClean -Text ($it.Masked + "`n" + (Get-YakuGuardText $it.Masked $it.Current)) -Location 'shorten' }
        return (Get-YakuPromptTemplate $(if ($japanese) { 'shorten_fit_ja' } else { 'shorten_fit' })).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{ITEMS}}', ($lines -join "`n"))
    }
    Assert-YakuNumericMaskClean -Text ($MaskedSource + "`n" + (Get-YakuGuardText $MaskedSource $MaskedCurrent)) -Location 'shorten'
    $limit = if ($MaxChars -le 0) { '' } elseif ($japanese) { "`n6. 全体を $MaxChars 文字以内に収めること（伏せ字は 6 文字と数える）。" } else { "`n6. Use at most $MaxChars characters in total, counting a placeholder as 6." }
    $tpl = Get-YakuPromptTemplate $(if ($japanese) { 'shorten_formal_ja' } else { 'shorten_formal' })
    return $tpl.Replace('{{LIMIT}}', $limit).Replace('{{ROLE}}', $Role).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{SOURCE}}', $MaskedSource).Replace('{{CURRENT}}', $MaskedCurrent)
}

function New-YakuLayoutCheckPrompt {
    # 画像視覚チェック。数字は画像側で 8、この一覧側で # にしてある。
    param([object[]]$Items, [string]$RequestId)
    $n = 0
    $lines = foreach ($it in $Items) { $n++; '[[ID:{0}]] [sheet={1} | addr={2}] {3}' -f $n, $it.CtxSheet, $it.Addr, $it.Text }
    $block = $lines -join "`n"
    Assert-YakuNumericMaskClean -Text $block -Location 'layout_check'
    return (Get-YakuPromptTemplate 'layout_check').Replace('{{REQUEST_ID}}', $RequestId).Replace('{{ITEMS}}', $block)
}

function New-YakuRewritePrompt {
    # 帳票の 1 項目を、別案または利用者の指示で書き直す。
    param($Item, [string]$Instruction, [string]$Direction, [string]$RequestId, [int]$MaxChars = 0)
    Assert-YakuNumericMaskClean -Text (@($Item.Masked, (Get-YakuGuardText $Item.Masked $Item.Current), $Instruction) -join "`n") -Location 'rewrite'
    $names = if ($Direction -eq 'en_to_ja') { '英語', '日本語' } else { '日本語', '英語' }
    $limit = if ($MaxChars -gt 0) { "`n5. 全体を $MaxChars 文字以内に収めてください（伏せ字は 6 文字と数えます）。" } else { '' }
    return (Get-YakuPromptTemplate 'rewrite_cell').Replace('{{SOURCE_LANGUAGE}}', $names[0]).Replace('{{TARGET_LANGUAGE}}', $names[1]).Replace('{{LIMIT}}', $limit).Replace('{{ROLE}}', $Item.Role).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{INSTRUCTION}}', $Instruction).Replace('{{SOURCE}}', $Item.Masked).Replace('{{CURRENT}}', $Item.Current)
}

$script:YakuFitRules = @{
    compact  = '意味を落とさず、自然で簡潔な言い方にしてください。前置き・重複・無くても通じる語を省き、短い同義語を選びます。読み手がすぐ分かる表現を優先し、略語は広く通じるものだけにしてください。'
    tight    = '意味を落とさない範囲で、できるだけ短くしてください。名詞句や体言止めを使い、冠詞と補助的な語を省きます。{0}'
    standard = '無理に縮めず、簡潔で標準的な業務の言い方にしてください。略語に頼らず、必要な語は書いてください。'
}
function New-YakuSnippetPrompt {
    # Excel の一部を短く訳す依頼。Items は Id・Masked・Role・MaxChars、Corrections は前回の訳で直すところ（番号の目印つき）。
    param([object[]]$Items, [string]$Direction, [string]$UnitMode, [string]$FitLevel, $Style, [bool]$UseGlossary, [string]$RequestId, [string[]]$Corrections = @())
    $english = $Direction -eq 'ja_to_en'
    $names = $script:YakuModeLanguages[$Direction]
    $lines = foreach ($it in $Items) { '[[ID:{0}]] [role={1} | max={2}] {3}' -f $it.Id, $it.Role, $it.MaxChars, $it.Masked }
    $short = if ($english) { '定着した業務の略語（Applicant Dept.、Req. Dept.、Appr.、Amt.、Qty、FY、excl. tax、CapEx など）を使って構いません。' } else { '定着した業務の略語（前年比、税抜、営利 など）を使って構いません。' }
    $fixes = if ($Corrections.Count) { "`n前回の訳で直すところ`n" + ($Corrections -join "`n") + "`n" } else { '' }
    # 短くするときは用語集の略語をそのまま使い、標準のときは正式な語で書いてもらう。
    $glossary = Format-YakuGlossaryLines (@($Items | ForEach-Object { $_.Masked }) -join "`n") $Direction $UnitMode $UseGlossary $(if ($FitLevel -eq 'standard') { $Style.id } else { 'brief' })
    New-YakuModePrompt snippet_fit @{ ITEMS = ($lines -join "`n"); CORRECTIONS = $fixes; STYLE_RULE = [string]$Style[$(if ($english) { 'en' } else { 'ja' })] } @{
        SOURCE_LANGUAGE = $names[0]; TARGET_LANGUAGE = $names[1]; FIT_RULE = ($script:YakuFitRules[$FitLevel] -f $short); GLOSSARY = $glossary
        LABEL_RULE = $(if ($english) { '主要語の先頭は大文字にし、標準略語のピリオドを除き、末尾に句点を付けないでください。' } else { '末尾に句点を付けないでください。' })
        UNIT_RULE = (Get-YakuModeUnitRule $Direction $UnitMode)
    } $RequestId
}
