# TextTsvPipeline.ps1 — テキスト／1 セル改行／複数セル表形式の解析・Tier 判定・コピー整形。

function Remove-YakuTrailingClipboardNewline {
    # Excel がクリップボード末尾に付ける単一の \r\n（または \n）を 1 回だけ除去する。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    if ($t.EndsWith("`r`n")) { return $t.Substring(0, $t.Length - 2) }
    if ($t.EndsWith("`n")) { return $t.Substring(0, $t.Length - 1) }
    return $t
}

function ConvertFrom-YakuTsv {
    # RFC 4180 互換のクォート状態機械（区切り＝タブ）。セル内 "Line1\nLine2" を誤分割しない。
    param([AllowNull()][string]$Text)
    $rows = New-Object System.Collections.Generic.List[object]
    $row = New-Object System.Collections.Generic.List[string]
    $cell = New-Object System.Text.StringBuilder
    $s = [string]$Text
    $i = 0; $inQ = $false; $atCellStart = $true
    while ($i -lt $s.Length) {
        $ch = $s[$i]
        if ($inQ) {
            if ($ch -eq '"') {
                if ($i + 1 -lt $s.Length -and $s[$i + 1] -eq '"') { [void]$cell.Append('"'); $i += 2; continue }
                $inQ = $false; $i++; continue
            }
            if ($ch -eq "`r" -and $i + 1 -lt $s.Length -and $s[$i + 1] -eq "`n") { [void]$cell.Append("`n"); $i += 2; continue }
            [void]$cell.Append($ch); $i++; continue
        }
        if ($ch -eq '"' -and $atCellStart) { $inQ = $true; $atCellStart = $false; $i++; continue }
        if ($ch -eq "`t") { $row.Add($cell.ToString()); [void]$cell.Clear(); $atCellStart = $true; $i++; continue }
        if ($ch -eq "`r" -or $ch -eq "`n") {
            $row.Add($cell.ToString()); [void]$cell.Clear(); $rows.Add($row.ToArray()); $row = New-Object System.Collections.Generic.List[string]; $atCellStart = $true
            if ($ch -eq "`r" -and $i + 1 -lt $s.Length -and $s[$i + 1] -eq "`n") { $i += 2 } else { $i++ }
            continue
        }
        [void]$cell.Append($ch); $atCellStart = $false; $i++
    }
    $row.Add($cell.ToString()); $rows.Add($row.ToArray())
    $cols = 0; foreach ($r in $rows) { if ($r.Count -gt $cols) { $cols = $r.Count } }
    $grid = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) { $arr = New-Object string[] $cols; for ($c = 0; $c -lt $cols; $c++) { $arr[$c] = $(if ($c -lt $r.Count) { $r[$c] } else { '' }) }; $grid.Add($arr) }
    return ,$grid
}

function Get-YakuTextInputKind {
    param([string]$Text)
    if ($Text.Contains("`t")) { return 'tsv' }
    if ($Text.Length -ge 2 -and $Text.StartsWith('"') -and $Text.EndsWith('"') -and $Text.Contains("`n") -and $Text.Substring(1, $Text.Length - 2).Replace('""', '').IndexOf('"') -lt 0) { return 'multiline_quoted' }
    if ($Text.Contains("`n")) { return 'multiline' }
    return 'plain'
}

function Test-YakuPassthroughCell {
    # 空白・純粋数値・％・会計括弧・通貨・日付・四半期コード・記号だけのセルは素通し（1 文字も変えない）。
    param([AllowNull()][string]$Text, [string]$Direction = 'ja_to_en')
    $t = ([string]$Text).Trim()
    if ($t -eq '') { return $true }
    $n = ConvertTo-YakuMaskNormalizedText $t
    if ($n -match '^[\-\+−▲△]?[\(]?[\-\+]?[¥$€£]?\s?\d[\d,]*(\.\d+)?\s?[%]?[\)]?$') { return $true }
    if ($n -match '^\d{2,4}[/\-\.]\d{1,2}([/\-\.]\d{1,2})?$') { return $true }
    if ($n -match '^(FY\s?\d{2,4}(/\d{1,2})?)?\s?(\d[QH]|Q\d|[12]H)?$') { return $true }
    if ($n -match '^[\-–—―ー…・\*\.\s/]+$') { return $true }
    if ($Direction -eq 'ja_to_en' -and -not (Test-YakuHasJapanese $t)) { return $true }
    if ($Direction -eq 'en_to_ja' -and -not ($t -match '[A-Za-z]{2,}')) { return $true }
    return $false
}

function Resolve-YakuTextDirection {
    # 自動判定：かな・漢字比率 < 15% かつ英字主体 → en_to_ja、それ以外は ja_to_en（既定）。
    param([string]$Text, [string]$Direction = 'auto')
    if ($Direction -in @('ja_to_en', 'en_to_ja')) { return $Direction }
    $letters = [regex]::Matches($Text, '[A-Za-z]').Count
    $ja = [regex]::Matches($Text, $script:YakuJaCharPattern).Count
    $total = [Math]::Max(1, $letters + $ja)
    if (($ja / $total) -lt 0.15 -and $letters -gt $ja) { return 'en_to_ja' }
    return 'ja_to_en'
}

function Get-YakuTextRole {
    param([string]$Text, [string]$Register = 'auto')
    if ($Register -eq 'table') { return 'table_label' }
    if ($Register -eq 'body') { return 'body' }
    $t = ([string]$Text).Trim()
    if ($t.Contains("`n") -or $t -match '[。．.!?！？]$' -or $t.Length -ge 30) { return 'body' }
    return 'table_label'
}

function Protect-YakuExcelFormulaStart {
    # 原文が = で始まらないのに訳文が = / + 英字 / - 英字 / @ で始まると Excel が数式と誤認する。先頭に空白を補う。
    param([string]$Source, [string]$Translation)
    $s = [string]$Source; $t = [string]$Translation
    if ($t -match '^(=|@|[+\-][A-Za-z])' -and -not $s.TrimStart().StartsWith($t.Substring(0, 1))) { return (' ' + $t) }
    return $t
}

function ConvertTo-YakuExcelTsv {
    param([object[]]$Grid)
    $lines = foreach ($r in $Grid) {
        (@($r | ForEach-Object {
            $c = ([string]$_).Replace("`r`n", "`n")
            if ($c -match "[`t`n`"]") { '"' + $c.Replace('"', '""') + '"' } else { $c }
        }) -join "`t")
    }
    return (@($lines) -join "`r`n")
}

function ConvertTo-YakuExcelOneCell {
    param([string]$Text)
    $t = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    return ('"' + $t.Replace('"', '""') + '"')
}

function New-YakuMaskedItem {
    # 単位換算 → マスク。戻り値は翻訳エンジン用の項目。
    param([int]$Id, [string]$Text, [string]$Direction, [string]$UnitMode, [string]$Role, [string]$Sheet = '', [string]$Addr = '', [string]$CtxText = '', [string]$GroupKey = 'text', [string[]]$StyleIds = @())
    $converted = if ($Direction -eq 'ja_to_en') { (Convert-YakuUnits -Text $Text -UnitMode $UnitMode -Register $(if ($Role -eq 'body') { 'body' } else { 'table' })).Text } else { $Text }
    $mask = New-YakuNumericMaskMap -Text $converted
    $ctx = ''
    if (-not [string]::IsNullOrWhiteSpace($CtxText)) { $cm = New-YakuNumericMaskMap -Text $CtxText; $ctx = ([regex]::Replace($cm.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('"', "'").Replace('[', '(').Replace(']', ')') }
    $sheetCtx = ''
    if (-not [string]::IsNullOrWhiteSpace($Sheet)) { $sm = New-YakuNumericMaskMap -Text $Sheet; $sheetCtx = ([regex]::Replace($sm.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('[', '(').Replace(']', ')').Replace('|', '/') }
    # セル番地（B18 / R1C1）以外の位置名（図形名「グラフ 1」等）は数字を含み得るため、文脈と同じく伏せる。
    $addrCtx = [string]$Addr
    if ($addrCtx -notmatch '^(?:[A-Z]{1,3}\d{1,7}|R\d+C\d+)$') { $am = New-YakuNumericMaskMap -Text $addrCtx; $addrCtx = ([regex]::Replace($am.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('|', '/').Replace(']', ')').Replace('[', '(').Replace(' ', '_') }
    return [pscustomobject]@{
        Id = $Id; Source = $Text; Converted = $converted; Masked = $mask.Text; Map = $mask.Map; MaskedCount = $mask.MaskedCount
        StyleIds = @($StyleIds); Role = $Role; CtxSheet = $sheetCtx; Addr = $addrCtx; CtxText = $ctx; GroupKey = $GroupKey
    }
}

function Complete-YakuTranslatedText {
    # 復元 → 記号の決定論ルール。
    param([string]$MaskedTranslation, $Map, [string]$Direction)
    $t = Restore-YakuNumericMask -Text $MaskedTranslation -Map $Map
    if ($Direction -eq 'ja_to_en') { $t = ConvertTo-YakuEnglishTypography $t } else { $t = ConvertTo-YakuJapaneseNegatives $t }
    return $t
}

function ConvertTo-YakuMaskedWithMap {
    # 既存訳文（実値）を、原文の伏せ字表へ合わせてマスクし直す（短縮再提案用）。
    param([string]$Text, $Map)
    $t = [string]$Text
    $pairs = @(); foreach ($k in $Map.Keys) { $pairs += [pscustomobject]@{ Token = $k; Value = [string]$Map[$k] } }
    foreach ($p in @($pairs | Sort-Object { $_.Value.Length } -Descending)) {
        $re = '(?<![0-9.,])' + [regex]::Escape($p.Value) + '(?![0-9])'
        $t = [regex]::Replace($t, $re, $p.Token)
    }
    return $t
}

function Invoke-YakuTextTranslation {
    <#
      POST /api/translate/text の本体。戻り値は第 4-3 節 4) の応答オブジェクト（ok 含む）。
    #>
    param($Shared, [string]$Text, [string]$Direction = 'auto', [string]$UnitMode = 'oku', [string]$Register = 'auto', [bool]$Shorten = $false, [AllowNull()][string]$PreviousTranslation = $null)
    $warnings = New-Object System.Collections.Generic.List[string]
    $input0 = Remove-YakuTrailingClipboardNewline -Text ([string]$Text)
    $kind = Get-YakuTextInputKind -Text $input0
    $dir = Resolve-YakuTextDirection -Text $input0 -Direction $Direction
    $grid = $null
    if ($kind -eq 'tsv') { $grid = ConvertFrom-YakuTsv -Text $input0 }
    elseif ($kind -eq 'multiline_quoted') {
        $inner = $input0.Substring(1, $input0.Length - 2).Replace('""', '"').Replace("`r`n", "`n")
        $grid = New-Object System.Collections.Generic.List[object]; $grid.Add([string[]]@($inner)); $kind = 'multiline'
    } else {
        $grid = New-Object System.Collections.Generic.List[object]; $grid.Add([string[]]@($input0.Replace("`r`n", "`n")))
    }
    $rows = $grid.Count; $cols = @($grid[0]).Count
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($r in $grid) { $out.Add([string[]]@($r)) }

    $aiCells = New-Object System.Collections.Generic.List[object]
    $numTotal = 0; $numMatched = 0
    $id = 0
    for ($r = 0; $r -lt $rows; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $cell = [string]$grid[$r][$c]
            if (Test-YakuPassthroughCell -Text $cell -Direction $dir) {
                if ($cell -match '\d') { $numTotal++; $numMatched++ }
                continue
            }
            $role = Get-YakuTextRole -Text $cell -Register $Register
            if (-not $Shorten) {
                $g = Resolve-YakuGlossaryExact -Text $cell.Trim() -Direction $dir -UnitMode $UnitMode
                if ($null -ne $g) { $out[$r][$c] = $g; continue }
            }
            $id++
            $it = New-YakuMaskedItem -Id $id -Text $cell -Direction $dir -UnitMode $UnitMode -Role $role -Addr ('R' + ($r + 1) + 'C' + ($c + 1)) -GroupKey 'text'
            $it | Add-Member -NotePropertyName Row -NotePropertyValue $r
            $it | Add-Member -NotePropertyName Col -NotePropertyValue $c
            $aiCells.Add($it)
        }
    }

    $tier = 'glossary_only'
    if ($aiCells.Count -gt 0) {
        $chars = 0; $masked = 0; $trigger = $false
        foreach ($it in $aiCells) { $chars += ([regex]::Replace($it.Source, '\s', '')).Length; $masked += $it.MaskedCount; if (Test-YakuHasNegationTrigger $it.Source) { $trigger = $true } }
        if ($chars -lt 80 -and $masked -le 1 -and $aiCells.Count -le 3 -and -not $trigger) { $tier = 'pass1_deterministic' } else { $tier = 'pass2_verified' }
    }

    if ($Shorten -and $aiCells.Count -gt 0) {
        # 検証済み訳文の短縮（1 ターン＋監査。数値・否定が落ちたら 1 回再試行、なお落ちれば元訳を維持）。
        $prevGrid = $null
        if (-not [string]::IsNullOrEmpty($PreviousTranslation)) {
            $pk = Get-YakuTextInputKind -Text (Remove-YakuTrailingClipboardNewline $PreviousTranslation)
            if ($kind -eq 'tsv' -and $pk -eq 'tsv') { $prevGrid = ConvertFrom-YakuTsv -Text (Remove-YakuTrailingClipboardNewline $PreviousTranslation) }
            else { $prevGrid = New-Object System.Collections.Generic.List[object]; $prevGrid.Add([string[]]@(([string]$PreviousTranslation).Replace("`r`n", "`n"))) }
        }
        $keptAny = $false
        foreach ($it in $aiCells) {
            $prev = ''
            if ($null -ne $prevGrid -and $it.Row -lt $prevGrid.Count -and $it.Col -lt @($prevGrid[$it.Row]).Count) { $prev = [string]$prevGrid[$it.Row][$it.Col] }
            if ([string]::IsNullOrWhiteSpace($prev)) { $out[$it.Row][$it.Col] = $it.Source; $keptAny = $true; continue }
            $maskedPrev = ConvertTo-YakuMaskedWithMap -Text $prev -Map $it.Map
            $done = $null
            for ($attempt = 1; $attempt -le 2 -and $null -eq $done; $attempt++) {
                $rid = New-YakuRequestId
                $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuShortenPrompt -MaskedSource $it.Masked -MaskedCurrent $maskedPrev -Role $it.Role -RequestId $rid -Direction $dir) -RequestId $rid -Kind 'shorten' -Direction $dir
                $parsed = ConvertFrom-YakuItemResponse -Text $raw -RequestId $rid
                if (-not $parsed.Items.ContainsKey('1')) { continue }
                # 通常訳と同じ決定論的監査（NG 語・未訳・空訳）→ 論理保存判定の順に通す。
                $chk = Test-YakuShortenCandidate -MaskedSource $it.Masked -Previous $maskedPrev -Candidate ([string]$parsed.Items['1']) -Direction $dir
                if ($chk.Ok) { $done = [string]$chk.Text }
            }
            if ($null -eq $done) { $out[$it.Row][$it.Col] = $prev; $keptAny = $true }
            else { $out[$it.Row][$it.Col] = Protect-YakuExcelFormulaStart -Source $it.Source -Translation (Complete-YakuTranslatedText -MaskedTranslation $done -Map $it.Map -Direction $dir) }
            $numTotal += $it.MaskedCount; $numMatched += $it.MaskedCount
        }
        if ($keptAny) { $warnings.Add('これ以上短くすると数値・条件が欠落するため元の訳を保ちました') }
    } elseif ($aiCells.Count -gt 0) {
        $cfg = if ($null -ne $Shared -and $Shared.ContainsKey('Config')) { $Shared.Config } else { $null }
        $maxItems = if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'batchMaxItems' -and [int]$cfg.batchMaxItems -gt 0) { [int]$cfg.batchMaxItems } else { 50 }
        $maxChars = if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'batchMaxChars' -and [int]$cfg.batchMaxChars -gt 0) { [int]$cfg.batchMaxChars } else { 2800 }
        $auditPairs = if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'auditMaxPairs' -and [int]$cfg.auditMaxPairs -gt 0) { [int]$cfg.auditMaxPairs } else { 60 }
        $auditChars = if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'auditMaxChars' -and [int]$cfg.auditMaxChars -gt 0) { [int]$cfg.auditMaxChars } else { 3600 }
        $budget = @{}
        $results = @{}
        foreach ($batch in (Split-YakuBatches -Items $aiCells.ToArray() -MaxItems $maxItems -MaxChars $maxChars)) {
            $res = Invoke-YakuPass1Batch -Shared $Shared -Batch $batch -Direction $dir -UnitMode $UnitMode -SingleRetryBudget $budget
            foreach ($k in $res.Keys) { $results[$k] = $res[$k] }
        }
        if ($tier -eq 'pass2_verified') {
            $pairs = @()
            foreach ($it in $aiCells) { $r = $results[[string]$it.Id]; if ($r.Status -ne 'kept_source' -and (Test-YakuNeedsPass2 $it)) { $pairs += [pscustomobject]@{ Id = $it.Id; Masked = $it.Masked; Translation = $r.Text; StyleIds = @() } } }
            if ($pairs.Count -gt 0) {
                $p2 = Invoke-YakuPass2Audit -Shared $Shared -Pairs $pairs -Direction $dir -MaxPairs $auditPairs -MaxChars $auditChars
                foreach ($k in $p2.Keys) { if ($p2[$k].AutoFixed) { $results[$k].Text = $p2[$k].Text } elseif ($p2[$k].Flagged) { $warnings.Add('別パス監査で確認が必要な箇所があります（' + $k + '）') } }
            }
        }
        foreach ($it in $aiCells) {
            $r = $results[[string]$it.Id]
            $numTotal += $it.MaskedCount
            if ($r.Status -eq 'kept_source') {
                $out[$it.Row][$it.Col] = $it.Source
                $warnings.Add('数値を正しく保てなかったため、一部を原文のまま残しました（' + $(if ($kind -eq 'tsv') { ($it.Row + 1).ToString() + ' 行 ' + ($it.Col + 1).ToString() + ' 列' } else { '本文' }) + '）')
                continue
            }
            $numMatched += $it.MaskedCount
            $out[$it.Row][$it.Col] = Protect-YakuExcelFormulaStart -Source $it.Source -Translation (Complete-YakuTranslatedText -MaskedTranslation $r.Text -Map $it.Map -Direction $dir)
        }
    }

    $display = $null; $plainCopy = $null; $oneCell = $null; $tsvCopy = $null; $preview = @()
    if ($kind -eq 'tsv') {
        $display = (@($out | ForEach-Object { (@($_) -join "`t") }) -join "`n")
        $plainCopy = (@($out | ForEach-Object { (@($_ | ForEach-Object { ([string]$_).Replace("`n", ' ') }) -join "`t") }) -join "`r`n")
        $tsvCopy = ConvertTo-YakuExcelTsv -Grid $out.ToArray()
        $preview = @($out | ForEach-Object { ,@($_) })
    } else {
        $display = [string]$out[0][0]
        $plainCopy = $display.Replace("`n", "`r`n")
        if ($kind -eq 'multiline') { $oneCell = ConvertTo-YakuExcelOneCell -Text $display }
    }
    return [ordered]@{
        ok = $true
        inputKind = $kind
        directionResolved = $dir
        auditTier = $tier
        gridDimensions = [ordered]@{ rows = $rows; cols = $cols }
        displayText = $display
        plainCopyText = $plainCopy
        excelOneCellCopyText = $oneCell
        excelTsvCopyText = $tsvCopy
        previewRows = $preview
        numberCheck = [ordered]@{ matched = $numMatched; total = $numTotal; ok = ($numMatched -eq $numTotal) }
        warnings = @($warnings.ToArray())
    }
}
