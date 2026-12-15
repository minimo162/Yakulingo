<#
.SYNOPSIS
  実 Excel（COM）で原本と出力を開き、全シートの数式・数値定数・シート構成が不変であることを検証する。

.DESCRIPTION
  翻訳で変わってよいのは「文字列定数セル」だけ。次を差分として数える。
    - シートの名前・順序・表示状態の違い
    - 数式セルの数式文字列（.Formula）の違い、数式の追加・削除
    - 数値・真偽値定数（.Value2）の違い
    - 文字列定数だったセルが数式・数値・空になった／空セルに値が入った
  -AllowedChangesCsv（Sheet,Address 列）に載ったセルは比較しない（V91.60 互換）。
  差分が 1 件でもあれば例外（-PassThru 指定時は結果オブジェクトを返す）。
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$BeforePath,
    [Parameter(Mandatory=$true)][string]$AfterPath,
    [AllowNull()][string]$AllowedChangesCsv = '',
    [AllowNull()][string]$ReportPath = '',
    [int]$MaxDifferences = 1000,
    [switch]$PassThru,
    [scriptblock]$OnExcelCreated
)
$ErrorActionPreference = 'Stop'

function Release-YakuComObject { param($o) if ($null -ne $o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} } }
function ConvertTo-YakuColName { param([int]$c) $s = ''; while ($c -gt 0) { $r = ($c - 1) % 26; $s = [char](65 + $r) + $s; $c = [int][Math]::Floor(($c - 1) / 26) }; return $s }

$allowed = @{}
if (-not [string]::IsNullOrWhiteSpace($AllowedChangesCsv) -and (Test-Path -LiteralPath $AllowedChangesCsv)) {
    foreach ($row in @(Import-Csv -LiteralPath $AllowedChangesCsv)) { $allowed[([string]$row.Sheet) + '!' + ([string]$row.Address).Replace('$', '').ToUpperInvariant()] = $true }
}

$diffs = New-Object System.Collections.Generic.List[object]
$compared = 0
$excel = $null; $before = $null; $after = $null
try {
    $excel = New-Object -ComObject Excel.Application
    if ($OnExcelCreated) { & $OnExcelCreated $excel }
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    try { $excel.ScreenUpdating = $false; $excel.EnableEvents = $false; $excel.AutomationSecurity = 3 } catch {}
    $before = $excel.Workbooks.Open((Resolve-Path -LiteralPath $BeforePath).Path, 0, $true)
    $after = $excel.Workbooks.Open((Resolve-Path -LiteralPath $AfterPath).Path, 0, $true)
    $bNames = @(); foreach ($s in @($before.Sheets)) { $bNames += ('{0}|{1}' -f $s.Name, $s.Visible); Release-YakuComObject $s }
    $aNames = @(); foreach ($s in @($after.Sheets)) { $aNames += ('{0}|{1}' -f $s.Name, $s.Visible); Release-YakuComObject $s }
    if (($bNames -join ';') -ne ($aNames -join ';')) { $diffs.Add([pscustomobject]@{ Sheet = ''; Address = ''; Kind = 'sheet-list'; Before = ($bNames -join ';'); After = ($aNames -join ';') }) }
    $count = [int]$before.Worksheets.Count
    for ($si = 1; $si -le $count -and $diffs.Count -lt $MaxDifferences; $si++) {
        $bw = $before.Worksheets.Item($si); $name = [string]$bw.Name
        $aw = $null; try { $aw = $after.Worksheets.Item($name) } catch {}
        if ($null -eq $aw) { $diffs.Add([pscustomobject]@{ Sheet = $name; Address = ''; Kind = 'missing-sheet'; Before = 'exists'; After = 'missing' }); continue }
        $bu = $bw.UsedRange; $au = $aw.UsedRange
        $r1 = [Math]::Min([int]$bu.Row, [int]$au.Row); $c1 = [Math]::Min([int]$bu.Column, [int]$au.Column)
        $r2 = [Math]::Max([int]$bu.Row + [int]$bu.Rows.Count - 1, [int]$au.Row + [int]$au.Rows.Count - 1)
        $c2 = [Math]::Max([int]$bu.Column + [int]$bu.Columns.Count - 1, [int]$au.Column + [int]$au.Columns.Count - 1)
        $brng = $bw.Range($bw.Cells.Item($r1, $c1), $bw.Cells.Item($r2, $c2))
        $arng = $aw.Range($aw.Cells.Item($r1, $c1), $aw.Cells.Item($r2, $c2))
        $bf = $brng.Formula; $af = $arng.Formula; $bv = $brng.Value2; $av = $arng.Value2
        $isArr = ($bf -is [Array])
        $rows = $r2 - $r1 + 1; $cols = $c2 - $c1 + 1
        for ($ri = 0; $ri -lt $rows -and $diffs.Count -lt $MaxDifferences; $ri++) {
            for ($ci = 0; $ci -lt $cols; $ci++) {
                $addr = (ConvertTo-YakuColName ($c1 + $ci)) + ($r1 + $ri)
                if ($allowed.ContainsKey($name + '!' + $addr)) { continue }
                if ($isArr) { $f0 = [string]$bf.GetValue($ri + 1, $ci + 1); $f1 = [string]$af.GetValue($ri + 1, $ci + 1); $v0 = $bv.GetValue($ri + 1, $ci + 1); $v1 = $av.GetValue($ri + 1, $ci + 1) }
                else { $f0 = [string]$bf; $f1 = [string]$af; $v0 = $bv; $v1 = $av }
                $compared++
                $isF0 = $f0.StartsWith('='); $isF1 = $f1.StartsWith('=')
                if ($isF0 -or $isF1) {
                    if ($f0 -ne $f1) { $diffs.Add([pscustomobject]@{ Sheet = $name; Address = $addr; Kind = 'formula'; Before = $f0; After = $f1 }) }
                    continue
                }
                $num0 = ($v0 -is [double] -or $v0 -is [bool] -or $v0 -is [int])
                $num1 = ($v1 -is [double] -or $v1 -is [bool] -or $v1 -is [int])
                if ($num0 -or $num1) {
                    if ([string]$v0 -ne [string]$v1 -or $num0 -ne $num1) { $diffs.Add([pscustomobject]@{ Sheet = $name; Address = $addr; Kind = 'number'; Before = [string]$v0; After = [string]$v1 }) }
                    continue
                }
                $empty0 = [string]::IsNullOrEmpty([string]$v0); $empty1 = [string]::IsNullOrEmpty([string]$v1)
                if ($empty0 -ne $empty1) { $diffs.Add([pscustomobject]@{ Sheet = $name; Address = $addr; Kind = 'text-presence'; Before = [string]$v0; After = [string]$v1 }) }
            }
        }
        foreach ($o in @($arng, $brng, $au, $bu, $aw, $bw)) { Release-YakuComObject $o }
    }
} finally {
    try { if ($before) { $before.Close($false) } } catch {}
    try { if ($after) { $after.Close($false) } } catch {}
    try { if ($excel) { $excel.Quit() } } catch {}
    foreach ($o in @($after, $before, $excel)) { Release-YakuComObject $o }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
if (-not [string]::IsNullOrWhiteSpace($ReportPath)) { try { $diffs.ToArray() | Export-Csv -LiteralPath $ReportPath -NoTypeInformation -Encoding UTF8 } catch {} }
$result = [pscustomobject]@{ DiffCount = $diffs.Count; ComparedCells = $compared; Differences = @($diffs.ToArray()) }
if ($PassThru) { return $result }
if ($diffs.Count -gt 0) {
    $diffs.ToArray() | Select-Object -First 30 | Format-Table -AutoSize | Out-String | Write-Host
    throw "Formula comparison failed: $($diffs.Count) difference(s)."
}
Write-Host "Formula comparison passed: 0 differences ($compared cells compared)." -ForegroundColor Green
