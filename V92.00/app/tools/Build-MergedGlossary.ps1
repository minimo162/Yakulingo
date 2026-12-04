<#
.SYNOPSIS
  統合用語集（v31.3 正本優先＋V91.60 補完）と浄化済みデータ資産を生成する。

.DESCRIPTION
  設計書 第5-2節の Step 1 データ生成仕様に従い、次の 4 ファイルを app\data へ出力する。
    glossary_merged.tsv  表ラベル完全一致・パターン辞書（E/L/P/X）
    glossary_ng.txt      禁止旧表記リスト（NG正規表現<TAB>推奨置換<TAB>auto|retry）
    prompt_glossary.csv  文中注入用（旧表記 PY / VP (Veh.) / promo. costs を浄化済み）
    units.json           金額単位モード定義（oku / bn / 100M_yen）
  入力ファイルは読み取りのみ。既存ファイルは一切書き換えない。

.PARAMETER GlossTsv
  v31.3 正本 gloss.tsv（ecm-translation\tools\seeds_src\gloss.tsv）のパス。必須（個人環境のパスを既定値に持たない）。

.EXAMPLE
  .\Build-MergedGlossary.ps1 -GlossTsv '<v31.3 フォルダ>\ecm-translation\tools\seeds_src\gloss.tsv'
#>
[CmdletBinding()]
param(
    [string]$GlossTsv = '',
    [string]$LegacyGlossary = '',
    [string]$LegacyPromptGlossary = '',
    [string]$OutDir = ''
)
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($GlossTsv)) { throw 'GLOSSARY_SOURCE_REQUIRED: -GlossTsv に v31.3 の gloss.tsv のパスを指定してください。' }
$appRoot = Split-Path -Parent $PSScriptRoot
$repoRoot = Split-Path -Parent (Split-Path -Parent $appRoot)
if ([string]::IsNullOrWhiteSpace($LegacyGlossary)) { $LegacyGlossary = Join-Path $repoRoot 'V91.60\app\glossary.csv' }
if ([string]::IsNullOrWhiteSpace($LegacyPromptGlossary)) { $LegacyPromptGlossary = Join-Path $repoRoot 'V91.60\app\prompt_glossary.csv' }
if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $appRoot 'data' }
foreach ($p in @($GlossTsv, $LegacyGlossary, $LegacyPromptGlossary)) {
    if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { throw "GLOSSARY_SOURCE_NOT_FOUND: $p" }
}
if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }

$utf8Bom = New-Object Text.UTF8Encoding($true)
$jaRegex = '[\u3040-\u30FF\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\uFF66-\uFF9F々〆]'

function Get-GlossKey {
    # v31.3 run.py gloss と同じ鍵：NFKC・<u> 除去・空白除去。
    param([string]$Text)
    $t = [regex]::Replace([string]$Text, '</?u>', '')
    $t = $t.Normalize([Text.NormalizationForm]::FormKC)
    return [regex]::Replace($t, '\s+', '')
}

function Split-CsvLine {
    # RFC4180 の簡易分解（クォート内のカンマ・"" を扱う）。
    param([string]$Line)
    $fields = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inQ = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($inQ) {
            if ($ch -eq '"') {
                if ($i + 1 -lt $Line.Length -and $Line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ } else { $inQ = $false }
            } else { [void]$sb.Append($ch) }
        } else {
            if ($ch -eq '"') { $inQ = $true }
            elseif ($ch -eq ',') { $fields.Add($sb.ToString()); [void]$sb.Clear() }
            else { [void]$sb.Append($ch) }
        }
    }
    $fields.Add($sb.ToString())
    return ,$fields.ToArray()
}

function Read-LegacyCsv {
    param([string]$Path)
    $rows = New-Object System.Collections.Generic.List[object]
    $lineNo = 0
    foreach ($line in ([IO.File]::ReadAllText($Path) -split "`r?`n")) {
        $lineNo++
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line.TrimStart([char]0xFEFF).StartsWith('#')) { continue }
        $f = Split-CsvLine -Line $line.TrimStart([char]0xFEFF)
        if ($f.Count -lt 2) { continue }
        $rows.Add([pscustomobject]@{ Line = $lineNo; Source = $f[0].Trim(); Target = $f[1].Trim(); Scope = $(if ($f.Count -ge 3) { $f[2].Trim() } else { '' }) })
    }
    return $rows
}

# ---------------------------------------------------------------- NG 表記
$ngRules = @(
    [pscustomobject]@{ Pattern = '\bPY\b';                  Replacement = 'Prev.';                Mode = 'auto' },
    [pscustomobject]@{ Pattern = 'VP\s*\(Veh\.\)';          Replacement = 'Vehicle Var. Profit';  Mode = 'auto' },
    [pscustomobject]@{ Pattern = '\bWarr\.\s*exp\.';        Replacement = 'Warranty exp.';        Mode = 'auto' },
    [pscustomobject]@{ Pattern = '\bFixed\s+Promo\.';       Replacement = 'Fixed MKT';            Mode = 'auto' },
    [pscustomobject]@{ Pattern = '\bAnnual\s+Trend\b';      Replacement = 'Full-Year ... Trend';  Mode = 'retry' },
    [pscustomobject]@{ Pattern = 'FX\s*/\s*Market\s+price'; Replacement = 'FX / Market etc.';     Mode = 'auto' },
    [pscustomobject]@{ Pattern = '\bSuppl\.';               Replacement = 'Supp.';                Mode = 'auto' },
    [pscustomobject]@{ Pattern = '[↑↓]';                    Replacement = '(記号禁止)';            Mode = 'retry' }
)
function Test-NgText {
    param([string]$Text)
    foreach ($r in $ngRules) { if ([regex]::IsMatch([string]$Text, $r.Pattern)) { return $true } }
    return $false
}

# ---------------------------------------------------------------- v31.3 正本
$primary = New-Object System.Collections.Generic.List[object]
$v31Exact = @{}
$counts = @{ E = 0; L = 0; P = 0; X = 0 }
$lineNo = 0
foreach ($line in ([IO.File]::ReadAllText($GlossTsv) -split "`r?`n")) {
    $lineNo++
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    $parts = $line.TrimStart([char]0xFEFF).Split([char[]]@('|'), 3)
    if ($parts.Count -lt 3) { throw "GLOSS_TSV_BAD_LINE: line $lineNo" }
    $kind = $parts[0]; $key = $parts[1]; $val = $parts[2]
    if ($kind -notin @('E','L','P','X')) { throw "GLOSS_TSV_BAD_KIND: line $lineNo kind=$kind" }
    $counts[$kind]++
    if ($kind -eq 'P' -and $key -match '億円') {
        # 行 253-254：「億円 → oku」の直書きを unitMode 連動のプレースホルダへ。
        $val = [regex]::Replace($val, '(\$\d+\)?)\s+oku\b', '$1 {UNIT_OKU}')
    }
    if ($kind -eq 'E') { $v31Exact[(Get-GlossKey $key)] = $val }
    $primary.Add([pscustomobject]@{ Kind = $kind; Key = $(if ($kind -eq 'P' -or $kind -eq 'X' -and $false) { $key } else { $key }); Value = $val; Source = 'v31.3'; Line = $lineNo })
}

# ---------------------------------------------------------------- V91.60 補完
$legacy = Read-LegacyCsv -Path $LegacyGlossary
$supplement = New-Object System.Collections.Generic.List[object]
$conflicts = New-Object System.Collections.Generic.List[object]
$excluded = New-Object System.Collections.Generic.List[object]
$seenSupplement = @{}
foreach ($row in $legacy) {
    $key = Get-GlossKey $row.Source
    if ([string]::IsNullOrWhiteSpace($key)) { continue }
    if ($v31Exact.ContainsKey($key)) {
        $first = ($row.Target -split '\|')[0].Trim()
        if ($first -ne $v31Exact[$key]) { $conflicts.Add([pscustomobject]@{ Key = $key; V31 = $v31Exact[$key]; Legacy = $first }) }
        continue
    }
    if (-not [regex]::IsMatch($row.Source, $jaRegex) -and $row.Source -match '(?<![A-Za-z0-9])[1-4]Q(?![A-Za-z0-9])') {
        $excluded.Add([pscustomobject]@{ Key = $row.Source; Reason = 'quarter-only rewrite without Japanese' }); continue
    }
    $variants = @(($row.Target -split '\|') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' } | Where-Object { -not (Test-NgText $_) })
    if ($variants.Count -eq 0) { $excluded.Add([pscustomobject]@{ Key = $row.Source; Reason = 'all variants are NG' }); continue }
    $value = $variants[0].Replace('【', '[').Replace('】', ']')
    # 単位ラベルは実行時に unitMode へ連動させる（Convert-YakuGlossaryUnitLabel）。表記揺れ（全角括弧・空白）だけ正規化。
    $value = [regex]::Replace($value, '[\(（]\s*oku\s*[\)）]', '(oku)')
    $value = [regex]::Replace($value, '/\s*oku(?![A-Za-z])', '/oku')
    if ($seenSupplement.ContainsKey($key)) { continue }
    $seenSupplement[$key] = $true
    $supplement.Add([pscustomobject]@{ Kind = 'E'; Key = $key; Value = $value; Source = 'V91.60'; Scope = $row.Scope })
}

# ---------------------------------------------------------------- glossary_merged.tsv
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# Yakulingo V92.00 merged glossary. Generated by tools/Build-MergedGlossary.ps1. Do not edit by hand.')
[void]$sb.AppendLine('# kind<TAB>key<TAB>value<TAB>source<TAB>scope')
[void]$sb.AppendLine('# E=exact(NFKC+whitespace-free key) L=textlink exact P=regex X=context(増減 YoY/QoQ). {UNIT_OKU} follows unitMode.')
[void]$sb.AppendLine('# Unit labels "(oku)" and "/oku" in E/L values are rewritten at runtime to "(100M yen)" / "/100M yen" when unitMode is bn or 100M_yen.')
foreach ($e in $primary) { [void]$sb.AppendLine(('{0}`t{1}`t{2}`t{3}`t' -f $e.Kind, $e.Key, $e.Value, $e.Source).Replace('`t', "`t")) }
foreach ($e in $supplement) { [void]$sb.AppendLine(('{0}`t{1}`t{2}`t{3}`t{4}' -f $e.Kind, $e.Key, $e.Value, $e.Source, $e.Scope).Replace('`t', "`t")) }
[IO.File]::WriteAllText((Join-Path $OutDir 'glossary_merged.tsv'), $sb.ToString(), $utf8Bom)

# ---------------------------------------------------------------- glossary_ng.txt
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# NG regex<TAB>recommended replacement<TAB>auto|retry')
foreach ($r in $ngRules) { [void]$sb.AppendLine(($r.Pattern + "`t" + $r.Replacement + "`t" + $r.Mode)) }
[IO.File]::WriteAllText((Join-Path $OutDir 'glossary_ng.txt'), $sb.ToString(), $utf8Bom)

# ---------------------------------------------------------------- prompt_glossary.csv
function Convert-PromptVariant {
    param([string]$Variant)
    $v = [string]$Variant
    $v = [regex]::Replace($v, 'VP\s*\(Veh\.\)', 'Vehicle Var. Profit')
    $v = [regex]::Replace($v, '(?i)\bfixed\s+promo\.\s*costs?\b', 'Fixed MKT')
    $v = [regex]::Replace($v, '(?i)\bpromo\.\s*costs?\b', 'MKT costs')
    $v = [regex]::Replace($v, '\bWarr\.\s*exp\.', 'Warranty exp.')
    $v = [regex]::Replace($v, '\bFixed\s+Promo\.', 'Fixed MKT')
    $v = [regex]::Replace($v, 'FX\s*/\s*Market\s+price', 'FX / Market etc.')
    $v = $v.Replace('【', '[').Replace('】', ']')
    return $v.Trim()
}
function ConvertTo-CsvField {
    param([string]$Text)
    if ($Text -match '[",\r\n]') { return '"' + $Text.Replace('"', '""') + '"' }
    return $Text
}
$promptRows = Read-LegacyCsv -Path $LegacyPromptGlossary
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('# Yakulingo V92.00 prompt glossary (sanitized). Generated by tools/Build-MergedGlossary.ps1.')
[void]$sb.AppendLine('# Format: source_term,translated_term (variants separated by |),scope(optional)')
$promptCount = 0
$promptExcluded = 0
foreach ($row in $promptRows) {
    # 「億円 → oku」の直書きは unitMode（bn / 100M yen）と衝突するため文中注入しない（単位は Convert-YakuUnits が決定論で換算）。
    if ((Get-GlossKey $row.Source) -eq '億円') { $promptExcluded++; continue }
    $variants = New-Object System.Collections.Generic.List[string]
    foreach ($v in ($row.Target -split '\|')) {
        $t = $v.Trim()
        if ($t -eq '') { continue }
        if ($t -match '^\s*PY\s*$') { if (-not $variants.Contains('Prev.')) { } continue }
        $t = Convert-PromptVariant -Variant $t
        $t = [regex]::Replace($t, '\bPY\b', 'Prev.')
        if ($t -ne '' -and -not $variants.Contains($t)) { $variants.Add($t) }
    }
    $key = Get-GlossKey $row.Source
    if ($v31Exact.ContainsKey($key)) {
        # v31.3 の正本訳を先頭（＝プロンプトへ注入される訳）にし、重複は除く。
        $canon = $v31Exact[$key]
        while ($variants.Contains($canon)) { [void]$variants.Remove($canon) }
        $variants.Insert(0, $canon)
    }
    if ($variants.Count -eq 0) { continue }
    $line = (ConvertTo-CsvField $row.Source) + ',' + (ConvertTo-CsvField ($variants -join '|'))
    if (-not [string]::IsNullOrWhiteSpace($row.Scope)) { $line += ',' + (ConvertTo-CsvField $row.Scope) }
    [void]$sb.AppendLine($line)
    $promptCount++
}
$promptText = $sb.ToString()
foreach ($bad in @('VP (Veh.)', 'promo. costs')) { if ($promptText.Contains($bad)) { throw "PROMPT_GLOSSARY_NOT_SANITIZED: $bad" } }
if ([regex]::IsMatch($promptText, '\bPY\b')) { throw 'PROMPT_GLOSSARY_NOT_SANITIZED: PY' }
if ([regex]::IsMatch($promptText, '(?m)^億円,')) { throw 'PROMPT_GLOSSARY_NOT_SANITIZED: 億円,oku' }
[IO.File]::WriteAllText((Join-Path $OutDir 'prompt_glossary.csv'), $promptText, $utf8Bom)

# ---------------------------------------------------------------- units.json
$units = [ordered]@{
    schemaVersion = 1
    defaultMode = 'oku'
    modes = [ordered]@{
        oku = [ordered]@{ label = '12 oku'; amountSuffix = ' oku'; divisor = 1; bodyFormat = '{0} oku'; tableFormat = '{0} oku'; standaloneParen = '(oku)'; standaloneUnit = 'Unit: oku' }
        bn = [ordered]@{ label = '1.2bn'; amountSuffix = 'bn'; divisor = 10; bodyFormat = '{0}bn'; tableFormat = '{0}bn'; standaloneParen = '(100M yen)'; standaloneUnit = 'Unit: 100M yen'; note = '表本体の数値セルは換算しないため、単独の単位ラベルは必ず 100M yen とする（10 倍ズレ防止）。' }
        '100M_yen' = [ordered]@{ label = '100M yen'; amountSuffix = ' (100M yen)'; divisor = 1; bodyFormat = '{0} hundred million yen'; tableFormat = '{0} (100M yen)'; standaloneParen = '(100M yen)'; standaloneUnit = 'Unit: 100M yen' }
    }
    commonUnits = @(
        [ordered]@{ ja = '千円/台'; en = 'k yen/unit'; factor = 1 },
        [ordered]@{ ja = '万台'; en = 'k units'; factor = 10 },
        [ordered]@{ ja = '千台'; en = 'k units'; factor = 1 },
        [ordered]@{ ja = '万円'; en = 'k yen'; factor = 10; integralOnly = $true },
        [ordered]@{ ja = '千円'; en = 'k yen'; factor = 1 }
    )
    standaloneLabels = @('(億円)', '（億円）', '単位：億円', '単位:億円', '［億円］', '[億円]')
}
[IO.File]::WriteAllText((Join-Path $OutDir 'units.json'), ($units | ConvertTo-Json -Depth 6), $utf8Bom)

$report = [ordered]@{
    v31 = $counts
    legacyRows = $legacy.Count
    legacyConflictsResolvedToV31 = $conflicts.Count
    supplementAdded = $supplement.Count
    legacyExcluded = $excluded.Count
    promptGlossaryRows = $promptCount
    outDir = $OutDir
}
Write-Host ("Merged glossary: v31.3 E={0} L={1} P={2} X={3}; V91.60 supplement={4}; conflicts(v31 wins)={5}; excluded={6}; prompt rows={7}" -f $counts.E, $counts.L, $counts.P, $counts.X, $supplement.Count, $conflicts.Count, $excluded.Count, $promptCount) -ForegroundColor Cyan
return [pscustomobject]$report
