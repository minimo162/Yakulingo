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

function New-YakuTranslatePrompt {
    param([object[]]$Items, [string]$Direction, [string]$UnitMode, [string]$RequestId, [int]$GlossaryLimit = 48, [string[]]$Corrections = @())
    $tplName = if ($Direction -eq 'en_to_ja') { 'translate_en_to_ja' } else { 'translate_ja_to_en' }
    $tpl = Get-YakuPromptTemplate $tplName
    $itemsSb = New-Object System.Text.StringBuilder
    $allText = New-Object System.Text.StringBuilder
    foreach ($it in $Items) {
        $ctxParts = @(('sheet=' + [string]$it.CtxSheet), ('addr=' + [string]$it.Addr), ('role=' + [string]$it.Role))
        if (-not [string]::IsNullOrWhiteSpace([string]$it.CtxText)) { $ctxParts += ('ctx="' + [string]$it.CtxText + '"') }
        [void]$itemsSb.AppendLine(('[[ID:{0}]] [{1}] {2}' -f $it.Id, ($ctxParts -join ' | '), [string]$it.Masked))
        [void]$allText.AppendLine([string]$it.Masked)
    }
    $itemsBlock = $itemsSb.ToString().TrimEnd()
    if ($Corrections.Count -gt 0) { $itemsBlock = $itemsBlock + "`n`nCORRECTIONS REQUIRED (previous attempt failed):`n" + ($Corrections -join "`n") }
    Assert-YakuNumericMaskClean -Text $itemsBlock -Location 'pass1'
    $gl = New-Object System.Text.StringBuilder
    foreach ($m in (Get-YakuPromptGlossaryMatches -Text $allText.ToString() -Direction $Direction -Limit $GlossaryLimit -UnitMode $UnitMode)) { [void]$gl.AppendLine(('- {0} => {1}' -f $m.Source, $m.Target)) }
    if($Items.Count -eq 1 -and $gl.Length -eq 0){
        $exact=Resolve-YakuGlossaryExact $Items[0].Masked $Direction $UnitMode
        if($exact){[void]$gl.AppendLine(('- {0} => {1}' -f $Items[0].Masked,$exact))}
    }
    if ($gl.Length -eq 0) { [void]$gl.AppendLine('- (none)') }
    return $tpl.Replace('{{UNIT_RULE}}', (Get-YakuUnitRuleText $UnitMode)).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{GLOSSARY}}', [regex]::Replace($gl.ToString().TrimEnd(),$script:YakuReservedPattern,'_')).Replace('{{ITEMS}}', $itemsBlock)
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
    foreach ($p in $Pairs) {
        [void]$sb.AppendLine(('[[ID:{0}]] SOURCE: {1}' -f $p.Id, (ConvertTo-YakuAuditLine ([string]$p.Masked))))
        [void]$sb.AppendLine(('TRANSLATION: {0}' -f (ConvertTo-YakuAuditLine ([string]$p.Translation))))
    }
    $block = $sb.ToString().TrimEnd()
    Assert-YakuNumericMaskClean -Text $block -Location 'pass2'
    return $tpl.Replace('{{REQUEST_ID}}', $RequestId).Replace('{{PAIRS}}', $block)
}

function New-YakuShortenPrompt {
    # 英→日は日本語の短縮指示（shorten_formal_ja）、日→英は英語の短縮指示（shorten_formal）。
    param([string]$MaskedSource, [string]$MaskedCurrent, [string]$Role, [string]$RequestId, [string]$Direction = 'ja_to_en')
    Assert-YakuNumericMaskClean -Text ($MaskedSource + "`n" + $MaskedCurrent) -Location 'shorten'
    $tplName = if ($Direction -eq 'en_to_ja') { 'shorten_formal_ja' } else { 'shorten_formal' }
    $tpl = Get-YakuPromptTemplate $tplName
    return $tpl.Replace('{{ROLE}}', $Role).Replace('{{REQUEST_ID}}', $RequestId).Replace('{{SOURCE}}', $MaskedSource).Replace('{{CURRENT}}', $MaskedCurrent)
}
