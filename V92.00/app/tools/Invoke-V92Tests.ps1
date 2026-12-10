<#
.SYNOPSIS
  Yakulingo V92.00 Gate ③ 全自動テストスイート（設計書 第9-2節 T1〜T8）。

.DESCRIPTION
  T1 BOM・構文・C# ビルド / T2 数値マスク・単位・用語集 / T3 テキスト＆Excel 表往復 /
  T4 OpenXML 書戻し＋実機 Excel 開封・数式・VBA / T5 ライフサイクル・F5・中断再開・3 局面ロック /
  T6 CDP /home DOM 耐性（ヘッドレス Edge＋モック DOM） / T7 画面（www があれば）/ T8 配布ビルド・bootstrap 実演。
  実データを汚さないよう、作業はすべて一時フォルダ（YAKULINGO_DATA_DIR 等）で行う。

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\Invoke-V92Tests.ps1
  powershell -ExecutionPolicy Bypass -File .\Invoke-V92Tests.ps1 -Only T1,T2,T3
#>
[CmdletBinding()]
param(
    [string[]]$Only = @('T1', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'T8'),
    [string]$WorkDir = '',
    [switch]$KeepWork
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$Only = @($Only | ForEach-Object { $_ -split '[,\s]+' } | Where-Object { $_ } | ForEach-Object { $_.ToUpperInvariant() })

$AppRoot = Split-Path -Parent $PSScriptRoot
$VersionRoot = Split-Path -Parent $AppRoot
$RepoRoot = Split-Path -Parent $VersionRoot
if ([string]::IsNullOrWhiteSpace($WorkDir)) { $WorkDir = Join-Path ([IO.Path]::GetTempPath()) ('yk92_tests_' + (Get-Date).ToString('yyyyMMdd_HHmmss')) }
New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
$env:YAKULINGO_DATA_DIR = Join-Path $WorkDir 'data'
$env:YAKULINGO_FALLBACK_OUTPUT_DIR = Join-Path $WorkDir 'fallback'
$env:YAKULINGO_NO_SHELL_OPEN = '1'
$env:YAKULINGO_MOCK_LOG = ''
$env:YAKULINGO_MOCK_DELAY_MS = ''

$global:YakuAppRoot = $AppRoot
foreach ($name in @('Paths', 'JobObject', 'Glossary', 'MaskAndUnits', 'Audit', 'CopilotClient', 'TextTsvPipeline', 'XlsxPipeline', 'ExcelJump', 'UiHost')) { . (Join-Path $AppRoot "src\$name.ps1") }
Set-YakuAppRoot $AppRoot

$script:Results = New-Object System.Collections.Generic.List[object]
function Assert-V92 {
    param([string]$Test, [string]$Name, [bool]$Condition, [string]$Detail = '')
    $script:Results.Add([pscustomobject]@{ Test = $Test; Check = $Name; Pass = $Condition; Detail = $Detail })
    $mark = if ($Condition) { 'PASS' } else { 'FAIL' }
    $color = if ($Condition) { 'Green' } else { 'Red' }
    Write-Host ("  [{0}] {1} {2}{3}" -f $mark, $Test, $Name, $(if ($Detail -and -not $Condition) { ' :: ' + $Detail } else { '' })) -ForegroundColor $color
}
function Skip-V92 { param([string]$Test, [string]$Reason) $script:Results.Add([pscustomobject]@{ Test = $Test; Check = 'SKIPPED'; Pass = $null; Detail = $Reason }); Write-Host "  [SKIP] $Test $Reason" -ForegroundColor Yellow }

function Get-V92ZipText {
    param([string]$Path, [string]$Part)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($Path)
    try { $e = $z.GetEntry($Part); if ($null -eq $e) { return $null }; $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { return $sr.ReadToEnd() } finally { $sr.Dispose() } } finally { $z.Dispose() }
}
function Get-V92ZipSha {
    param([string]$Path, [string]$Part)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $e = $z.GetEntry($Part); if ($null -eq $e) { return $null }
        $s = $e.Open(); $sha = [Security.Cryptography.SHA256]::Create()
        try { return (($sha.ComputeHash($s) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $s.Dispose(); $sha.Dispose() }
    } finally { $z.Dispose() }
}
function Format-V92Xml { param([string]$X) return ([string]$X -replace '\s+/>', '/>') }
function Get-V92FreePort { $l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0); $l.Start(); $p = ([Net.IPEndPoint]$l.LocalEndpoint).Port; $l.Stop(); return $p }

# ======================================================================== fixtures

function Set-V92ZipPart {
    param([string]$Path, [string]$Part, [scriptblock]$Transform)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        $e = $z.GetEntry($Part); $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); $x = $sr.ReadToEnd(); $sr.Dispose()
        $x2 = & $Transform $x
        $e.Delete(); $n = $z.CreateEntry($Part); $sw = New-Object IO.StreamWriter($n.Open(), (New-Object Text.UTF8Encoding($false))); $sw.Write($x2); $sw.Dispose()
    } finally { $z.Dispose() }
}

function Stop-V92Excel {
    param($Xl)
    $xlPid = 0
    try { [uint32]$tmp = 0; Initialize-YakuNativeTypes; [void][YakuLingo92.Native.Win32]::GetWindowThreadProcessId([IntPtr]([long]$Xl.Hwnd), [ref]$tmp); $xlPid = [int]$tmp } catch {}
    try { $Xl.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Xl) } catch {}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($xlPid -gt 0) { try { Wait-Process -Id $xlPid -Timeout 30 -ErrorAction SilentlyContinue } catch {} }
}

function New-V92Fixtures {
    param([string]$Dir)
    New-Item -ItemType Directory -Path $Dir -Force | Out-Null
    $f = [pscustomobject]@{ Main = (Join-Path $Dir 'fixture_main.xlsx'); Macro = (Join-Path $Dir 'fixture_macro.xlsm'); English = (Join-Path $Dir 'fixture_en.xlsx'); Big = (Join-Path $Dir 'fixture_big.xlsx'); Reg = (Join-Path $Dir 'fixture_reg.xlsx'); Mix = (Join-Path $Dir 'fixture_mix.xlsx') }
    # VBA プロジェクトへのアクセス信頼は Excel 起動時に読まれ、終了時に書き戻される。
    # 起動前に一時有効化し、Excel プロセスの終了を待ってから必ず元の状態へ戻す。
    $key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
    $prev = $null; try { $prev = (Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction Stop).AccessVBOM } catch { $prev = $null }
    if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
    Set-ItemProperty -Path $key -Name AccessVBOM -Value 1 -Type DWord
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false; $xl.DisplayAlerts = $false
        try {
            $wb = $xl.Workbooks.Add()
            while ($wb.Worksheets.Count -lt 6) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
            $sum = $wb.Worksheets.Item(1); $sum.Name = 'Summary'
            $data = $wb.Worksheets.Item(2); $data.Name = 'Data'
            $tbl = $wb.Worksheets.Item(3); $tbl.Name = 'Tbl'
            $piv = $wb.Worksheets.Item(4); $piv.Name = 'Pivot'
            $notes = $wb.Worksheets.Item(5); $notes.Name = 'Notes'
            $hid = $wb.Worksheets.Item(6); $hid.Name = 'Hidden'
            $data.Range('A1').Value2 = '地域'; $data.Range('B1').Value2 = '売上高'
            $regions = @('日本', '米国', '欧州', '中国'); $vals = @(120, 340, 210, 95)
            for ($i = 0; $i -lt 4; $i++) { $data.Range("A$($i + 2)").Value2 = [string]$regions[$i]; $data.Range("B$($i + 2)").Value2 = [double]$vals[$i] }
            $sum.Range('A1').Value2 = '【仕向地別営業利益通期推移】'
            $sum.Range('A2').Value2 = '営業利益'; $sum.Range('B2').Value2 = 328
            $sum.Range('A3').Value2 = '北米の営業利益は▲45億円となったが、関税影響を除くと12億円の改善となった。'
            $sum.Range('A4').Value2 = '売上高は増加、うち関税影響は大きい'
            $c = $sum.Range('A4').Characters(8, 6); $c.Font.Color = 255; $c.Font.Bold = $true
            $c2 = $sum.Range('A4').Characters(15, 3); $c2.Font.ThemeColor = 5; $c2.Font.Underline = 2
            $sum.Range('A6').Value2 = '日本'
            $sum.Range('A7').Value2 = '米国'
            $sum.Range('A8').Value2 = '欧州'
            $sum.Range('A9').Value2 = "見出し行`n本文行です`n※注記"
            $sum.Range('A9').WrapText = $true
            $sum.Range('A9').Characters(1, 4).Font.Bold = $true
            $sum.Range('A9').Characters(12, 4).Font.Color = 255
            $sum.Range('A10').Value2 = '全車種平均'
            $sum.Range('A11').Value2 = 'MOCKDROP 売上高は300億円'
            $sum.Range('A12').Value2 = '車種別変動利益単価（環境規制費用反映後）の推移について'
            $sum.Range('B12').Value2 = '右隣'
            $sum.Range('C2').Formula = '=VLOOKUP("日本",Data!A2:B5,2,FALSE)'
            $sum.Range('C3').Formula2 = '=XLOOKUP(A7,Data!A2:A5,Data!B2:B5)'
            $sum.Range('C4').Formula = '=MATCH("米国",Data!A:A,0)'
            $sum.Range('C5').Formula = '=COUNTIF(Data!A2:A5,"欧州")'
            $sum.Range('C6').Formula = '=SUMIFS(Data!B2:B5,Data!A2:A5,A8)'
            $sum.Range('C7').Formula = '=A2&"計"'
            $sum.Range('D2:D4').Formula = '=B2*2'
            $sum.Range('E2').Value2 = '日本'
            $dv = $sum.Range('E2').Validation; $dv.Delete(); $dv.Add(3, 1, 1, '=Data!$A$2:$A$5')
            $sum.Columns.Item(1).ColumnWidth = 18
            $sum.PageSetup.CenterHeader = '&P ページ 社外秘'
            $sum.PageSetup.LeftFooter = '&"ＭＳ Ｐゴシック,太字"機密資料 &D'
            [void]$sum.Range('A2').AddComment('数値を確認してください')
            try { [void]$sum.Range('A3').AddCommentThreaded('関税影響の内訳を確認') } catch {}
            $t1 = $sum.Shapes.AddTextbox(1, 300, 20, 160, 40); $t1.Name = 'BoxA'; $t1.TextFrame2.TextRange.Text = '販売奨励金の増加'
            $t2 = $sum.Shapes.AddTextbox(1, 300, 70, 160, 40); $t2.Name = 'BoxB'; $t2.TextFrame2.TextRange.Text = "固定費の削減`r研究開発費は前期並み"
            $t2.TextFrame2.TextRange.Paragraphs(1).Font.Bold = 1
            $grp = $sum.Shapes.Range([object[]]@('BoxA', 'BoxB')).Group(); $grp.Name = 'GroupAB'
            $t3 = $sum.Shapes.AddTextbox(1, 300, 130, 160, 30); $t3.Name = 'LinkBox'; $t3.DrawingObject.Formula = '=$A$10'
            $t4 = $sum.Shapes.AddTextbox(1, 300, 170, 200, 30); $t4.Name = 'RichBox'; $t4.TextFrame2.TextRange.Text = '前期比で大幅に改善した'
            $t4.TextFrame2.TextRange.Characters(4, 4).Font.Fill.ForeColor.RGB = 255
            $co = $data.ChartObjects().Add(250, 20, 300, 200); $ch = $co.Chart; $ch.ChartType = 51
            [void]$ch.SetSourceData($data.Range('A1:B5')); $ch.HasTitle = $true; $ch.ChartTitle.Text = '地域別売上'
            $tbl.Range('A1').Value2 = '区分'; $tbl.Range('B1').Value2 = '金額'
            $tbl.Range('A2').Value2 = '国内'; $tbl.Range('B2').Value2 = 10; $tbl.Range('A3').Value2 = '海外'; $tbl.Range('B3').Value2 = 20
            $lo = $tbl.ListObjects.Add(1, $tbl.Range('A1:B3'), $null, 1); $lo.Name = 'SalesTbl'
            $tbl.Range('D1').Formula = '=COUNTA(SalesTbl[区分])'
            $tbl.Range('D2').Value2 = '注記：テーブル外の文章'
            $pc = $wb.PivotCaches().Create(1, 'Tbl!R1C1:R3C2'); [void]$pc.CreatePivotTable('Pivot!R3C1', 'Pv1')
            $pt = $piv.PivotTables('Pv1'); $pt.PivotFields('区分').Orientation = 1; [void]$pt.AddDataField($pt.PivotFields('金額'))
            $piv.Range('E1').Value2 = 'ピボット外の見出し'
            $notes.Range('A1').Value2 = '保護されたシートの本文です。'; $notes.Range('A2').Value2 = 123.5
            $notes.Range('A3').Value2 = '非表示行の文字'; $notes.Rows.Item(3).Hidden = $true
            $notes.Protect('pw')
            $hid.Range('A1').Value2 = '非表示シートの文字'; $hid.Visible = 0
            $sum.Activate()
            $wb.SaveAs($f.Main, 51); $wb.Close($false)

            $wb2 = $xl.Workbooks.Add(); $s2 = $wb2.Worksheets.Item(1); $s2.Name = 'Macro'
            $s2.Range('A1').Value2 = '連結営業利益'; $s2.Range('B1').Value2 = 100; $s2.Range('C1').Formula = '=B1*1.1'
            $s2.Range('A2').Value2 = '前期比で増益となった。'
            $mod = $wb2.VBProject.VBComponents.Add(1)
            $mod.CodeModule.AddFromString("Public Function YakuTest() As Long`r`n    YakuTest = 42`r`nEnd Function`r`n")
            $wb2.SaveAs($f.Macro, 52); $wb2.Close($false)

            $wb3 = $xl.Workbooks.Add(); $s3 = $wb3.Worksheets.Item(1); $s3.Name = 'EN'
            $s3.Range('A1').Value2 = 'Operating profit increased due to higher volume.'; $s3.Range('A2').Value2 = 'Fixed costs'
            $s3.Range('B2').Value2 = 42; $s3.Range('C2').Formula = '=B2+1'
            $wb3.SaveAs($f.English, 51); $wb3.Close($false)

            $wb4 = $xl.Workbooks.Add(); $s4 = $wb4.Worksheets.Item(1); $s4.Name = 'Big'
            $arr = New-Object 'object[,]' 130, 2
            for ($i = 0; $i -lt 130; $i++) { $arr[$i, 0] = ('項目{0}の説明文です' -f ([char](0x30A2 + ($i % 40)) + [string]$i)); $arr[$i, 1] = [double]($i * 3) }
            $s4.Range('A1:B130').Value2 = $arr
            $s4.Range('C1').Formula = '=SUM(B1:B130)'
            $wb4.SaveAs($f.Big, 51); $wb4.Close($false)

            # ゲート③ 回帰用：数値だけのグラフ（翻訳対象 0 件）と、kept_source になる金額セル。
            $wb5 = $xl.Workbooks.Add()
            while ($wb5.Worksheets.Count -lt 2) { [void]$wb5.Worksheets.Add([Type]::Missing, $wb5.Worksheets.Item($wb5.Worksheets.Count)) }
            $n5 = $wb5.Worksheets.Item(1); $n5.Name = 'Nums'
            for ($i = 1; $i -le 4; $i++) { $n5.Range("A$i").Value2 = [double]$i; $n5.Range("B$i").Value2 = [double]($i * 10) }
            $co5 = $n5.ChartObjects().Add(150, 20, 300, 200); $ch5 = $co5.Chart; $ch5.ChartType = 4
            [void]$ch5.SetSourceData($n5.Range('B1:B4')); $ch5.HasTitle = $false; $ch5.HasLegend = $false
            $k5 = $wb5.Worksheets.Item(2); $k5.Name = 'Kept'
            $k5.Range('A1').Value2 = 'MOCKDROP 売上高は300億円'; $k5.Range('A2').Value2 = '営業利益は▲45億円'
            $wb5.SaveAs($f.Reg, 51); $wb5.Close($false)

            # ゲート③ 回帰用：英語主体（自動判定 en_to_ja）だが日本語セルも 1 件ある表。
            $wb6 = $xl.Workbooks.Add(); $m6 = $wb6.Worksheets.Item(1); $m6.Name = 'Mix'
            $m6.Range('A1').Value2 = '売上高'; $m6.Range('A2').Value2 = 'Operating profit'; $m6.Range('A3').Value2 = 'Fixed costs'
            $wb6.SaveAs($f.Mix, 51); $wb6.Close($false)
        } finally { Stop-V92Excel $xl }
    } finally {
        if ($null -eq $prev) { Remove-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue } else { Set-ItemProperty -Path $key -Name AccessVBOM -Value $prev -Type DWord }
    }
    # Theme＋Tint の部分色（COM では tint を保存できないため XML で付与する。Excel が読める正規の形）。
    Set-V92ZipPart -Path $f.Main -Part 'xl/sharedStrings.xml' -Transform { param($x) [regex]::Replace($x, '(<r><rPr><u/><sz val="11"/>)<color theme="4"/>', '$1<color theme="4" tint="0.39997558519241921"/>') }
    return $f
}

function Test-V92ExcelOpenClean {
    param([string]$Path)
    $tmp = [IO.Path]::GetTempPath()
    $before = @{}; foreach ($x in @(Get-ChildItem -LiteralPath $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue)) { $before[$x.Name] = $true }
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try { $xl.AutomationSecurity = 3 } catch {}
    $caption = ''; $opened = $false; $err = ''
    try {
        $wb = $xl.Workbooks.Open($Path, 0, $true)
        $opened = $true
        try { $caption = [string]$wb.Windows.Item(1).Caption } catch {}
        $wb.Close($false)
    } catch { $err = $_.Exception.Message } finally { Stop-V92Excel $xl }
    $logs = @(Get-ChildItem -LiteralPath $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | Where-Object { -not $before.ContainsKey($_.Name) })
    return [pscustomobject]@{ Opened = $opened; Repaired = (($caption -match 'Repaired|修復') -or $logs.Count -gt 0); Caption = $caption; Error = $err }
}

function Invoke-V92InProcessJob {
    param([string]$Source, [string]$Direction = 'auto', [string]$UnitMode = 'oku', [string[]]$Sheets = @())
    $shared = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $ins = Invoke-YakuInspect -Shared $shared -Sources @([pscustomobject]@{ kind = 'local_path'; path = $Source }) -OutputDirOverride $null
    if ($Sheets.Count -eq 0) { $Sheets = @($ins.files[0].sheets | Where-Object { $_.visible } | ForEach-Object { $_.name }) }
    $req = [pscustomobject]@{ inspectId = $ins.inspectId; selectedSheetsByFile = [pscustomobject]@{ f_01 = $Sheets }; direction = $Direction; unitMode = $UnitMode; overflowMode = 'wrap_and_report'; outputDirOverride = $null }
    $job = New-YakuFileJob -Shared $shared -Request $req
    Invoke-YakuFileJobRun -Shared $shared -JobId $job.jobId
    return [pscustomobject]@{ Inspect = $ins; Job = (ConvertTo-YakuJobView $job); Shared = $shared; JobId = $job.jobId }
}

# ======================================================================== T1
function Invoke-V92T1 {
    Write-Host 'T1 BOM・構文・C# ビルド検査' -ForegroundColor Cyan
    $files = @(Get-ChildItem -LiteralPath $VersionRoot -Recurse -File | Where-Object { $_.FullName -notlike '*\app\www\*' })
    $bomTargets = @($files | Where-Object { $_.Extension -eq '.ps1' -or ($_.Extension -eq '.txt' -and $_.DirectoryName -like '*\app\prompts') -or $_.FullName -like '*\app\config\build.txt' })
    $noBom = @($bomTargets | Where-Object { $b = [IO.File]::ReadAllBytes($_.FullName); -not ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) })
    Assert-V92 'T1' ("UTF-8 BOM（{0} ファイル：.ps1・prompts・build.txt）" -f $bomTargets.Count) ($noBom.Count -eq 0) (($noBom | ForEach-Object { $_.Name }) -join ', ')
    $parseErr = New-Object System.Collections.Generic.List[string]
    foreach ($p in @($files | Where-Object { $_.Extension -eq '.ps1' })) {
        $t = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($p.FullName, [ref]$t, [ref]$e)
        foreach ($x in $e) { $parseErr.Add("$($p.Name): $($x.Message)") }
    }
    Assert-V92 'T1' 'PowerShell 5.1 Parser::ParseFile エラー 0 件' ($parseErr.Count -eq 0) ($parseErr -join '; ')
    foreach ($l in @(Get-ChildItem -LiteralPath $VersionRoot -File | Where-Object { $_.Extension -in '.cmd', '.vbs' })) {
        $b = [IO.File]::ReadAllBytes($l.FullName)
        $ascii = -not ($b | Where-Object { $_ -gt 0x7F } | Select-Object -First 1)
        $lfOnly = $false; for ($i = 0; $i -lt $b.Length; $i++) { if ($b[$i] -eq 10 -and ($i -eq 0 -or $b[$i - 1] -ne 13)) { $lfOnly = $true; break } }
        Assert-V92 'T1' ("{0} が純粋 ASCII＋CRLF" -f $l.Extension) ($ascii -and -not $lfOnly) $l.Name
    }
    $bin = @($files | Where-Object { $_.Extension -in '.dll', '.exe' })
    Assert-V92 'T1' '外部 DLL / EXE の同梱ゼロ' ($bin.Count -eq 0) (($bin | ForEach-Object { $_.Name }) -join ', ')
    $cs = Join-Path $AppRoot 'src\OpenXmlCore.cs'
    $probe = Join-Path $WorkDir 't1_compile.ps1'
    $code = @"
`$src = [IO.File]::ReadAllText('$($cs.Replace("'", "''"))')
Add-Type -TypeDefinition `$src -ReferencedAssemblies @('System.Xml','System.Xml.Linq','System.Core','System.IO.Compression','System.Web.Extensions')
`$asm = [Yaku92.Api].Assembly
`$refs = @(`$asm.GetReferencedAssemblies() | ForEach-Object { `$_.Name })
`$bad = @(`$refs | Where-Object { `$_ -notin @('mscorlib','System','System.Core','System.Xml','System.Xml.Linq','System.IO.Compression','System.Web.Extensions') })
if (`$bad.Count -gt 0) { throw ('non-framework reference: ' + (`$bad -join ',')) }
'COMPILED'
"@
    [IO.File]::WriteAllText($probe, $code, (New-Object Text.UTF8Encoding($true)))
    $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe 2>&1
    Assert-V92 'T1' 'OpenXmlCore.cs が標準アセンブリのみで Add-Type コンパイル成功（別プロセス）' (($out -join '') -match 'COMPILED') (($out | Select-Object -Last 3) -join ' ')
}

# ======================================================================== T2
function Invoke-V92T2 {
    Write-Host 'T2 数値マスク・単位換算・用語集浄化' -ForegroundColor Cyan
    $cases = @(
        @('oku', 'body', '12億円', '12 oku'), @('oku', 'body', '1兆2,000億円', '12,000 oku'), @('bn', 'body', '12億円', '1.2bn'), @('bn', 'body', '1兆2,000億円', '1,200bn'),
        @('100M_yen', 'body', '12億円', '12 hundred million yen'), @('100M_yen', 'table', '12億円', '12 (100M yen)'),
        @('oku', 'table', '(億円)', '(oku)'), @('bn', 'table', '(億円)', '(100M yen)'), @('bn', 'table', '単位：億円', 'Unit: 100M yen'), @('100M_yen', 'table', '（億円）', '(100M yen)'),
        @('oku', 'body', '▲461億円', '(461) oku'), @('bn', 'body', '▲461億円', '(46.1)bn'), @('oku', 'body', '(▲461→328億円)', '((461)→328 oku)'),
        @('oku', 'body', '50千台', '50 k units'), @('oku', 'body', '5万台', '50 k units'), @('oku', 'body', '3千円/台', '3 k yen/unit'), @('oku', 'body', '2万円', '20 k yen'), @('oku', 'body', '▲5%', '(5)%')
    )
    $bad = @()
    foreach ($c in $cases) { $r = (Convert-YakuUnits -Text $c[2] -UnitMode $c[0] -Register $c[1]).Text; if ($r -ne $c[3]) { $bad += "$($c[0]):$($c[2]) => $r (expected $($c[3]))" } }
    Assert-V92 'T2' ("単位換算 12 oku / 1.2bn / 100M yen・▲→(N)・二重括弧・単独ラベル 10 倍ズレ防止（{0} 例）" -f $cases.Count) ($bad.Count -eq 0) ($bad -join '; ')
    Assert-V92 'T2' 'bn モードで表頭 (億円) は (100M yen)（用語集経由）' ((Resolve-YakuGlossaryExact -Text '(億円)' -UnitMode 'bn') -eq '(100M yen)')
    $p = Resolve-YakuGlossaryExact -Text 'FY27/3 1Q営業利益（一過性影響を除く）は222億円とFY26/3 1Qに対して(45)億円の悪化' -UnitMode 'bn'
    Assert-V92 'T2' 'P| パターンの {UNIT_OKU} が unitMode に連動' ($p -eq 'FY27/3 Q1 OP 22.2bn (excl. one-time), down (4.5)bn vs. FY26/3 Q1.') $p

    $m = New-YakuNumericMaskMap -Text '営業利益は328 oku、FY27/3 1Q の2026年3月期、11月9日、証券コード 7261、MTMUS製(CX-50)'
    $vals = @($m.Map.Values)
    Assert-V92 'T2' '⟦#ABC⟧ マスクと非マスク例外（期・年月日・証券コード・用語集スパン）' (($vals -join ',') -eq '328' -and $m.Text -match '⟦#[A-Z]{3}⟧ oku' -and $m.Text.Contains('FY27/3 1Q') -and $m.Text.Contains('CX-50') -and $m.Text.Contains('7261')) ($m.Text)
    $b = New-YakuNumericMaskMap -Text "(1) 売上は5 oku`n1. 前期は(3) oku"
    Assert-V92 'T2' '箇条番号は非マスク・行頭の会計負数 (N) はマスク' ($b.Text.StartsWith('(1) ') -and $b.Text.Contains("`n1. ") -and $b.MaskedCount -eq 2) $b.Text
    $pool = Get-YakuMaskTokenPool
    $v91 = Join-Path $RepoRoot 'V91.60\app\src\Translation.ps1'
    if (Test-Path -LiteralPath $v91) {
        $src = [IO.File]::ReadAllText($v91)
        $mm = [regex]::Match($src, '(?s)function Get-YakuMaskTokenPool \{.*?\n\}')
        $fn = $mm.Value.Replace('function Get-YakuMaskTokenPool', 'function Get-V91MaskTokenPool').Replace('$script:YakuMaskTokenPool', '$script:V91Pool')
        Invoke-Expression $fn
        $script:V91Pool = $null
        $v91pool = Get-V91MaskTokenPool
        Assert-V92 'T2' 'xorshift32 固定シャッフルの伏せ字プールが V91.60 と同一（XXX/YYY 除外）' ((($pool[0..199]) -join '') -eq (($v91pool[0..199]) -join '') -and $pool -notcontains 'XXX' -and $pool -notcontains 'YYY')
    } else { Assert-V92 'T2' '伏せ字プールに XXX/YYY を含まない' ($pool -notcontains 'XXX' -and $pool -notcontains 'YYY') }
    $leak1 = $false; try { Assert-YakuNumericMaskClean -Text '[[ID:1]] 売上は 328 oku' } catch { $leak1 = ((Get-YakuErrorCode $_) -eq 'ERR_NUMERIC_MASK_LEAK') }
    $leak2 = $false; try { Assert-YakuNumericMaskClean -Text '[[ID:2]] 売上は 1⟦#ABC⟧ oku' } catch { $leak2 = ((Get-YakuErrorCode $_) -eq 'ERR_NUMERIC_MASK_LEAK') }
    $clean = $true; try { Assert-YakuNumericMaskClean -Text '[[ID:3]] [sheet=Summary | addr=B18 | role=body] 売上は⟦#ABC⟧ oku（FY27/3 1Q）' } catch { $clean = $false }
    Assert-V92 'T2' '送信直前ガードが未マスク数値・部分マスクを遮断（ERR_NUMERIC_MASK_LEAK）し、マスク済みは通す' ($leak1 -and $leak2 -and $clean)
    $e2e = $false
    try { $null = New-YakuTranslatePrompt -Items @([pscustomobject]@{ Id = 1; Masked = '売上 328'; CtxSheet = 'S'; Addr = 'A1'; Role = 'body'; CtxText = '' }) -Direction 'ja_to_en' -UnitMode 'oku' -RequestId 'r1' } catch { $e2e = ((Get-YakuErrorCode $_) -eq 'ERR_NUMERIC_MASK_LEAK') }
    Assert-V92 'T2' 'プロンプト構築経路でもガードが発火（フェイルクローズ）' $e2e

    # 用語集：v31.3 優先（V91.60 と食い違う語はすべて v31.3 の訳）
    $legacyPath = Join-Path $RepoRoot 'V91.60\app\glossary.csv'
    $merged = [IO.File]::ReadAllLines((Join-Path $AppRoot 'data\glossary_merged.tsv'))
    $v31 = @{}; foreach ($l in $merged) { $c = $l.Split("`t"); if ($c.Count -ge 4 -and $c[0] -eq 'E' -and $c[3] -eq 'v31.3') { $v31[$c[1]] = $c[2] } }
    $checked = 0; $wrong = @()
    if (Test-Path -LiteralPath $legacyPath) {
        foreach ($r in (Read-YakuGlossaryCsv -Path $legacyPath)) {
            $k = Get-YakuGlossKey $r.Source
            if ($v31.ContainsKey($k) -and $r.Variants[0] -ne $v31[$k]) { $checked++; $got = Resolve-YakuGlossaryExact -Text $r.Source; if ($got -ne $v31[$k]) { $wrong += "$($r.Source)=$got" } }
        }
    }
    foreach ($k in @($v31.Keys | Sort-Object | Select-Object -First ([Math]::Max(0, 40 - $checked)))) { $checked++; $got = Resolve-YakuGlossaryExact -Text $k; if ($got -ne $v31[$k] -and $null -eq (Get-YakuStandaloneUnitLabel -Text $k)) { $wrong += "$k=$got" } }
    Assert-V92 'T2' ("v31.3 優先語の完全一致（{0} 語。V91.60 と食い違う語を含む）" -f $checked) ($checked -ge 40 -and $wrong.Count -eq 0) ($wrong -join '; ')
    $known = @{ '固定販促費' = 'Fixed MKT'; '営業利益率' = 'ROS'; '車両変動利益' = 'Vehicle Var. Profit'; '品質費用(対策)' = 'Warranty exp. (meas.)'; '出荷台数(千台)' = 'W/S Vol. (k units)'; '為替/市況他' = 'FX / Market etc.'; '子会社' = 'Subsidiaries' }
    $kb = @(); foreach ($k in $known.Keys) { $g = Resolve-YakuGlossaryExact -Text $k; if ($g -ne $known[$k]) { $kb += "$k=$g" } }
    Assert-V92 'T2' '設計書記載の競合 7 語が v31.3 側（Fixed MKT / ROS / Vehicle Var. Profit 等）' ($kb.Count -eq 0) ($kb -join '; ')
    $pg = [IO.File]::ReadAllText((Join-Path $AppRoot 'data\prompt_glossary.csv'))
    Assert-V92 'T2' 'prompt_glossary.csv から PY / VP (Veh.) / promo. costs を根絶' (-not ($pg -match '\bPY\b') -and -not $pg.Contains('VP (Veh.)') -and -not $pg.Contains('promo. costs'))
    $ng1 = Find-YakuNgTerms -Text 'PY OP was VP (Veh.) and FX / Market price ↑'
    $fix = Repair-YakuNgTerms -Text 'VP (Veh.) total vs. PY'
    Assert-V92 'T2' 'glossary_ng.txt の NG 検出と auto 置換（矢印は retry）' ($ng1.Count -ge 4 -and $fix.Text -eq 'Vehicle Var. Profit total vs. Prev.' -and (Repair-YakuNgTerms -Text 'up ↑').Remaining.Count -eq 1) $fix.Text
    $ud = Get-YakuUserGlossaryDir; New-Item -ItemType Directory -Path $ud -Force | Out-Null
    $fp0 = (Get-YakuGlossary).Fingerprint
    [IO.File]::WriteAllText((Join-Path $ud 'glossary.csv'), "# user`r`n営業利益,Operating Income`r`n独自用語,Custom Term`r`n", (New-Object Text.UTF8Encoding($true)))
    $u1 = Resolve-YakuGlossaryExact -Text '営業利益'; $u2 = Resolve-YakuGlossaryExact -Text '独自用語'; $fp1 = (Get-YakuGlossary).Fingerprint
    Remove-Item -LiteralPath (Join-Path $ud 'glossary.csv') -Force
    $u3 = Resolve-YakuGlossaryExact -Text '営業利益'
    $bundled = [IO.File]::ReadAllText((Join-Path $AppRoot 'data\glossary_merged.tsv'))
    Assert-V92 'T2' 'ユーザー用語集の最優先上書きマージ（同梱版は無変更・指紋に反映）' ($u1 -eq 'Operating Income' -and $u2 -eq 'Custom Term' -and $u3 -eq 'OP' -and $fp0 -ne $fp1 -and -not $bundled.Contains('Operating Income')) "$u1 / $u2 / $u3"
    $ctx = Resolve-YakuGlossaryExact -Text '増減' -SheetTexts @('FY27/3 1Q営利絶対値', 'FY26/3 1Q営利絶対値'); $ctx2 = Resolve-YakuGlossaryExact -Text '増減' -SheetTexts @('FY27/3 1Q営利絶対値', 'FY26/3 4Q営利絶対値')
    Assert-V92 'T2' 'X| 文脈判定（増減 → YoY / QoQ）' ($ctx -eq 'YoY' -and $ctx2 -eq 'QoQ')
}

# ======================================================================== T3
function Invoke-V92T3 {
    Write-Host 'T3 テキスト翻訳＆Excel TSV 往復' -ForegroundColor Cyan
    $mockLog = Join-Path $WorkDir 't3_mock.log'; $env:YAKULINGO_MOCK_LOG = $mockLog
    $sh = @{ UseMock = $true }
    $r = Invoke-YakuTextTranslation -Shared $sh -Text "売上高`t328億円`r`n営業利益`t▲45億円`r`n"
    Assert-V92 'T3' '末尾 \r\n を 1 回だけ除去（余分な行なし）・契約例どおりの出力' ($r.gridDimensions.rows -eq 2 -and $r.displayText -eq "Revenue`t328 oku`nOP`t(45) oku" -and $r.excelTsvCopyText -eq "Revenue`t328 oku`r`nOP`t(45) oku" -and $r.numberCheck.ok) ($r.displayText)
    $pass = @('', '1,234', '(461)', '-12.3%', '$1.20', '2026/03', 'FY27/3 1Q', '-')
    $in = '売上高' + "`t" + ($pass -join "`t") + "`r`n"
    $r2 = Invoke-YakuTextTranslation -Shared $sh -Text $in
    $cells = @($r2.previewRows[0])
    $same = $true; for ($i = 0; $i -lt $pass.Count; $i++) { if ([string]$cells[$i + 1] -ne $pass[$i]) { $same = $false } }
    Assert-V92 'T3' '空セル・純粋数値・会計括弧・%・通貨・日付・四半期・記号を 1 文字も変えず素通し' ($same -and $cells.Count -eq 9 -and $r2.auditTier -eq 'glossary_only') ($cells -join '|')
    $r3 = Invoke-YakuTextTranslation -Shared $sh -Text ("見出し`t" + '"1行目の説明' + "`n" + '2行目の説明"' + "`r`n")
    Assert-V92 'T3' 'セル内改行（Alt+Enter）を誤分割せず、Excel 形式コピーで "..." クォート保持' ($r3.gridDimensions.rows -eq 1 -and $r3.gridDimensions.cols -eq 2 -and $r3.excelTsvCopyText -match "^[^`t`"`n]+`t`"[^`"]*`n[^`"]*`"$") $r3.excelTsvCopyText
    $r4 = Invoke-YakuTextTranslation -Shared $sh -Text ('"本文の1行目' + "`r`n" + '本文の""2行目""です"')
    $one = [string]$r4.excelOneCellCopyText
    Assert-V92 'T3' '1 セル複数行コピー（外側クォート除去→multiline）と excelOneCellCopyText のクォート生成' ($r4.inputKind -eq 'multiline' -and $one.StartsWith('"') -and $one.EndsWith('"') -and $one.Contains("`n") -and -not $one.Contains("`r")) $one
    $t0 = Invoke-YakuTextTranslation -Shared $sh -Text '営業利益'
    $t1 = Invoke-YakuTextTranslation -Shared $sh -Text '新製品の発売'
    if (Test-Path $mockLog) { Remove-Item $mockLog }
    $t2 = Invoke-YakuTextTranslation -Shared $sh -Text '北米の営業利益は▲45億円となったが、関税影響を除くと12億円の改善となった。'
    $audited = (Test-Path $mockLog) -and ([IO.File]::ReadAllText($mockLog) -match '"kind":"audit"')
    Assert-V92 'T3' 'Tier 0 / 1 / 2 自動分岐（Tier 2 は別ターン監査を実行）' ($t0.auditTier -eq 'glossary_only' -and $t1.auditTier -eq 'pass1_deterministic' -and $t2.auditTier -eq 'pass2_verified' -and $audited) "$($t0.auditTier) / $($t1.auditTier) / $($t2.auditTier) audit=$audited"
    $ok = Invoke-YakuTextTranslation -Shared $sh -Text '売上高は300億円に達しなかった。' -Shorten $true -PreviousTranslation 'Revenue excluding the one-time factors did not reach 300 oku as planned.'
    $blocked = Invoke-YakuTextTranslation -Shared $sh -Text '売上高は300億円に達しなかった。' -Shorten $true -PreviousTranslation 'Revenue did not reach 300 oku MOCKCUT'
    Assert-V92 'T3' '[短めの表現にする] 合格案は採用、数値・否定が落ちる案はブロックして元訳を維持' ($ok.displayText -match 'excl\.' -and $ok.displayText.Contains('300') -and $blocked.displayText -eq 'Revenue did not reach 300 oku MOCKCUT' -and @($blocked.warnings) -contains 'これ以上短くすると数値・条件が欠落するため元の訳を保ちました') "$($ok.displayText) | $($blocked.displayText)"
    Assert-V92 'T3' '数式誤爆ガード（訳文先頭の = / +英字 を無害化）' ((Protect-YakuExcelFormulaStart -Source '合計' -Translation '=Total') -eq ' =Total' -and (Protect-YakuExcelFormulaStart -Source '増加' -Translation '+VM up') -eq ' +VM up' -and (Protect-YakuExcelFormulaStart -Source '+5' -Translation '+5 oku') -eq '+5 oku')
    $env:YAKULINGO_MOCK_LOG = ''
}

# ======================================================================== T4
function Invoke-V92T4 {
    Write-Host 'T4 OpenXML 書戻し＆実機 Excel 開封・数式・VBA 完全性' -ForegroundColor Cyan
    $fx = $script:Fixtures
    $work = Join-Path $WorkDir 't4'; New-Item -ItemType Directory -Path $work -Force | Out-Null
    $main = Join-Path $work 'fixture_main.xlsx'; Copy-Item $fx.Main $main -Force
    $macro = Join-Path $work 'fixture_macro.xlsm'; Copy-Item $fx.Macro $macro -Force
    $en = Join-Path $work 'fixture_en.xlsx'; Copy-Item $fx.English $en -Force
    $res = Invoke-V92InProcessJob -Source $main
    $out = [string]$res.Job.outputs[0].outputPath
    Assert-V92 'T4' ("ジョブ完了（{0}）・未完了は _EN_INCOMPLETE 命名" -f $res.Job.status) ($res.Job.status -eq 'completed_incomplete' -and $out -like '*fixture_main_EN_INCOMPLETE.xlsx' -and (Test-Path $out)) $out
    $sstIn = Get-V92ZipText $main 'xl/sharedStrings.xml'; $sstOut = Get-V92ZipText $out 'xl/sharedStrings.xml'
    $siIn = [regex]::Matches($sstIn, '(?s)<si>.*?</si>') | ForEach-Object { $_.Value }
    $siOut = [regex]::Matches($sstOut, '(?s)<si>.*?</si>') | ForEach-Object { $_.Value }
    $prefixSame = $true; for ($i = 0; $i -lt @($siIn).Count; $i++) { if ((Format-V92Xml $siIn[$i]) -ne (Format-V92Xml $siOut[$i])) { $prefixSame = $false; break } }
    $s2 = Get-V92ZipText $out 'xl/worksheets/sheet2.xml'
    $idxNihon = [array]::IndexOf(@($siIn | ForEach-Object { $_ }), '<si><t>日本</t></si>')
    $dataA2 = [regex]::Match($s2, '<c r="A2"[^>]*t="s"[^>]*><v>(\d+)</v>').Groups[1].Value
    Assert-V92 'T4' '① 共有文字列：既存 <si> を 1 件も書き換えず末尾追記・共有元の非翻訳セル（検索キー）は不変' ($prefixSame -and @($siOut).Count -gt @($siIn).Count -and [int]$dataA2 -eq $idxNihon -and $sstOut.Contains('uniqueCount="' + @($siOut).Count + '"')) "prefix=$prefixSame in=$(@($siIn).Count) out=$(@($siOut).Count) dataA2=$dataA2 idx=$idxNihon uc=$($sstOut.Contains('uniqueCount="' + @($siOut).Count + '"'))"
    $siNew = @($siOut)[@($siIn).Count..(@($siOut).Count - 1)]; $rich = ($siNew | Where-Object { $_ -match 'FFFF0000' -and $_ -match 'tint=' }) | Select-Object -First 1
    $richOk = $null -ne $rich -and $rich -match '<b ?/>.*FFFF0000|FFFF0000.*<b ?/>' -and $rich -match 'theme="4" tint="0\.3999' -and $rich -match '<u ?/>' -and $rich -notmatch 'scheme' -and $rich -notmatch 'charset'
    $rPrs = [regex]::Matches([string]$rich, '<rPr>.*?</rPr>') | ForEach-Object { $_.Value }
    $allArial = @($rPrs | Where-Object { $_ -notmatch '<rFont val="Arial"' }).Count -eq 0
    $noJa = -not ([string]$rich -match '[぀-ヿ一-鿿]')
    Assert-V92 'T4' '② 語順逆転の日→英でも部分赤字（RGB）・Theme+Tint・太字・下線の <r> を保持し Arial 適用（scheme/charset 除去）' ($richOk -and $allArial -and $noJa) ([string]$rich)
    $styles = Get-V92ZipText $out 'xl/styles.xml'
    $arialFonts = [regex]::Matches($styles, '<font>(?:(?!</font>).)*Arial(?:(?!</font>).)*</font>') | ForEach-Object { $_.Value }
    $order = @('b','i','strike','condense','extend','outline','shadow','u','vertAlign','sz','color','name','family','charset','scheme')
    $orderOk = $true
    foreach ($fnt in $arialFonts) {
        if ($fnt -match 'scheme|charset') { $orderOk = $false }
        $names = [regex]::Matches($fnt, '<([a-zA-Z]+)[ />]') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -ne 'font' }
        $pos = @($names | ForEach-Object { [array]::IndexOf($order, $_) })
        for ($i = 1; $i -lt $pos.Count; $i++) { if ($pos[$i] -lt $pos[$i - 1]) { $orderOk = $false } }
    }
    Assert-V92 'T4' '③ styles.xml：Arial クローンは scheme/charset 除去・ECMA-376 CT_Font 順' ($arialFonts.Count -ge 1 -and $orderOk) ("fonts=" + $arialFonts.Count)
    $d1 = Get-V92ZipText $out 'xl/drawings/drawing1.xml'
    $grpOk = ([regex]::Match($d1, '(?s)<xdr:grpSp>.*?</xdr:grpSp>').Value -notmatch '[぀-ヿ一-鿿]</a:t>') -and $d1 -match 'BoxA'
    $txOk = $d1 -match 'type="TxLink"><a:rPr[^>]*>(?:(?!</a:rPr>).)*<a:latin typeface="Arial" ?/>(?:(?!</a:rPr>).)*</a:rPr><a:t>All-Model Avg\.</a:t>'
    $richBox = [regex]::Match($d1, '(?s)name="RichBox".*?</xdr:sp>').Value
    $rbOk = $richBox -match 'srgbClr val="FF0000"' -and $richBox -notmatch '[぀-ヿ一-鿿]</a:t>'
    $chart = Get-V92ZipText $out 'xl/charts/chart1.xml'
    $chartOk = $chart -match '<c:tx><c:strRef><c:f>Data!\$B\$1</c:f><c:strCache><c:ptCount val="1" ?/><c:pt idx="0"><c:v>Revenue</c:v>' -and $chart -match '<c:cat><c:strRef><c:f>Data!\$A\$2:\$A\$5</c:f>' -and $chart -match '<c:v>日本</c:v>'
    $cm = Get-V92ZipText $out 'xl/comments1.xml'
    $s1 = Get-V92ZipText $out 'xl/worksheets/sheet1.xml'
    $hf = [regex]::Match($s1, '<headerFooter>.*</headerFooter>').Value
    $hfOk = $hf -match '&amp;P' -and $hf -match '&amp;D' -and $hf -match '&amp;"Arial,Bold"' -and $hf -notmatch '[぀-ヿ一-鿿]'
    $s5in = Get-V92ZipText $main 'xl/worksheets/sheet5.xml'; $s5out = Get-V92ZipText $out 'xl/worksheets/sheet5.xml'
    $protIn = [regex]::Match($s5in, '<sheetProtection[^>]*/>').Value; $protOut = [regex]::Match($s5out, '<sheetProtection[^>]*/>').Value
    Assert-V92 'T4' '③ グループ図形・TxLink キャッシュ・図形内部分色・グラフ <c:strRef> 維持＋<c:strCache> 更新・メモ・ヘッダー/フッター &P 保護' ($grpOk -and $txOk -and $rbOk -and $chartOk -and ($cm -notmatch '数値を確認') -and $hfOk) "grp=$grpOk tx=$txOk richBox=$rbOk chart=$chartOk hf=$hfOk"
    Assert-V92 'T4' '③ <sheetProtection> をバイト単位で維持したまま保護シートの文字を翻訳' ($protIn.Length -gt 0 -and ($protIn -replace '\s/>', '/>') -eq ($protOut -replace '\s/>', '/>') -and $s5out -ne $s5in)
    $codes = @($res.Job.untranslatedItems | ForEach-Object { $_.reasonCode })
    $sumIn = Get-V92ZipText $main 'xl/worksheets/sheet1.xml'
    $sumIn = Format-V92Xml $sumIn; $s1n = Format-V92Xml $s1
    $a7in = [regex]::Match($sumIn, '<c r="A7"[^>]*>.*?</c>').Value; $a7out = [regex]::Match($s1n, '<c r="A7"[^>]*>.*?</c>').Value
    $a8in = [regex]::Match($sumIn, '<c r="A8"[^>]*>.*?</c>').Value; $a8out = [regex]::Match($s1n, '<c r="A8"[^>]*>.*?</c>').Value
    $e2in = [regex]::Match($sumIn, '<c r="E2"[^>]*>.*?</c>').Value; $e2out = [regex]::Match($s1n, '<c r="E2"[^>]*>.*?</c>').Value
    $tblIn = Format-V92Xml (Get-V92ZipText $main 'xl/worksheets/sheet3.xml'); $tblOut = Format-V92Xml (Get-V92ZipText $out 'xl/worksheets/sheet3.xml')
    $hdrSame = [regex]::Match($tblIn, '<row r="1".*?</row>').Value -eq [regex]::Match($tblOut, '<row r="1".*?</row>').Value
    $pivIn = Format-V92Xml (Get-V92ZipText $main 'xl/worksheets/sheet4.xml'); $pivOut = Format-V92Xml (Get-V92ZipText $out 'xl/worksheets/sheet4.xml')
    $pivSame = [regex]::Match($pivIn, '<row r="3".*?<row r="6"').Value -eq [regex]::Match($pivOut, '<row r="3".*?<row r="6"').Value
    $need = @('formula_lookup_key', 'table_header', 'pivot_table', 'data_validation_key', 'formula_string')
    $missing = @($need | Where-Object { $codes -notcontains $_ })
    Assert-V92 'T4' '④ VLOOKUP/XLOOKUP/MATCH/COUNTIF/SUMIFS キー・テーブル見出し・ピボット・入力規則・文字列数式を自動保護' ($a7in -eq $a7out -and $a8in -eq $a8out -and $e2in -eq $e2out -and $hdrSame -and $pivSame -and $missing.Count -eq 0) ("missing=" + ($missing -join ','))
    $open1 = Test-V92ExcelOpenClean -Path $out
    $cmp1 = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -BeforePath $main -AfterPath $out -PassThru
    Assert-V92 'T4' '⑤ 実機 Excel COM で .xlsx が修復警告ゼロで開く' ($open1.Opened -and -not $open1.Repaired) ($open1 | ConvertTo-Json -Compress)
    Assert-V92 'T4' ("⑤ Compare-ExcelFormulaIntegrity 数式差分 0 件（.xlsx・{0} セル比較）" -f $cmp1.ComparedCells) ($cmp1.DiffCount -eq 0) (($cmp1.Differences | Select-Object -First 3 | ConvertTo-Json -Compress))
    $resM = Invoke-V92InProcessJob -Source $macro
    $outM = [string]$resM.Job.outputs[0].outputPath
    $openM = Test-V92ExcelOpenClean -Path $outM
    $cmpM = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -BeforePath $macro -AfterPath $outM -PassThru
    $vbaIn = Get-V92ZipSha $macro 'xl/vbaProject.bin'; $vbaOut = Get-V92ZipSha $outM 'xl/vbaProject.bin'
    Assert-V92 'T4' '⑤ .xlsm：拡張子維持・修復警告ゼロ・数式差分 0・vbaProject.bin SHA-256 完全一致' ($resM.Job.status -eq 'completed' -and $outM -like '*_EN.xlsm' -and $openM.Opened -and -not $openM.Repaired -and $cmpM.DiffCount -eq 0 -and $null -ne $vbaIn -and $vbaIn -eq $vbaOut) "status=$($resM.Job.status) vba=$vbaIn/$vbaOut open=$($openM.Opened)/$($openM.Repaired) diff=$($cmpM.DiffCount)"
    $resE = Invoke-V92InProcessJob -Source $en -Direction 'auto'
    $outE = [string]$resE.Job.outputs[0].outputPath
    $sE = Get-V92ZipText $outE 'xl/styles.xml'; $sstE = Get-V92ZipText $outE 'xl/sharedStrings.xml'
    Assert-V92 'T4' '② 英→日（自動判定）は日本語フォント維持（Arial 化しない）・_JA 命名' ($resE.Job.directionResolved -eq 'en_to_ja' -and $outE -like '*_JA.xlsx' -and $sE -notmatch 'Arial' -and $sstE -match '（訳）') "$($resE.Job.directionResolved) $outE"
    $openE = Test-V92ExcelOpenClean -Path $outE
    Assert-V92 'T4' '⑤ 英→日の出力も修復警告ゼロ' ($openE.Opened -and -not $openE.Repaired)
    # 負の対照：検出器が壊れたブックと数式改変を確実に捕まえること
    $broken = Join-Path $work 'broken.xlsx'; Copy-Item $out $broken -Force
    Set-V92ZipPart -Path $broken -Part 'xl/worksheets/sheet1.xml' -Transform { param($x) $m = [regex]::Match($x, '(?s)<sheetData>.*</sheetData>'); $y = $x.Remove($m.Index, $m.Length); $y.Replace('</worksheet>', $m.Value + '</worksheet>') }
    $openB = Test-V92ExcelOpenClean -Path $broken
    $tamper = Join-Path $work 'tamper.xlsx'; Copy-Item $out $tamper -Force
    Set-V92ZipPart -Path $tamper -Part 'xl/worksheets/sheet1.xml' -Transform { param($x) $x.Replace('VLOOKUP("日本",Data!A2:B5,2,FALSE)', 'VLOOKUP("日本",Data!A2:B5,1,FALSE)') }
    $ver = [Yaku92.Api]::Verify($main, $tamper) | ConvertFrom-Json
    $cmpT = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -BeforePath $main -AfterPath $tamper -PassThru
    Assert-V92 'T4' '負の対照：構造破損は開封失敗として検出・数式改変は Verify と Compare の両方が検出' ((-not $openB.Opened -or $openB.Repaired) -and -not $ver.ok -and $cmpT.DiffCount -ge 1) ("verify=" + ($ver.reasons -join ';'))
}

# ======================================================================== T5（サーバー実プロセス）
function Invoke-V92Raw {
    param([int]$Port, [string]$Method = 'GET', [string]$Path = '/', [hashtable]$Headers = @{}, [byte[]]$Body = $null, [int]$TimeoutMs = 120000)
    $client = New-Object Net.Sockets.TcpClient
    $client.ReceiveTimeout = $TimeoutMs; $client.SendTimeout = $TimeoutMs
    $client.Connect('127.0.0.1', $Port)
    try {
        $s = $client.GetStream()
        $h = New-Object System.Text.StringBuilder
        [void]$h.Append("$Method $Path HTTP/1.1`r`n")
        $hdr = @{ Host = "127.0.0.1:$Port" }; foreach ($k in $Headers.Keys) { $hdr[$k] = $Headers[$k] }
        foreach ($k in $hdr.Keys) { if ($null -ne $hdr[$k]) { [void]$h.Append("${k}: $($hdr[$k])`r`n") } }
        $len = if ($null -ne $Body) { $Body.Length } else { 0 }
        [void]$h.Append("Content-Length: $len`r`nConnection: close`r`n`r`n")
        # ヘッダーと本文は 1 回で書き込む（分けると、本文を読まずに 403 等を返したサーバーの切断が RST になり、応答を読めないことがある）。
        $hb = [Text.Encoding]::UTF8.GetBytes($h.ToString())
        $req = New-Object byte[] ($hb.Length + $len)
        [Array]::Copy($hb, 0, $req, 0, $hb.Length)
        if ($len -gt 0) { [Array]::Copy($Body, 0, $req, $hb.Length, $len) }
        $s.Write($req, 0, $req.Length)
        $ms = New-Object IO.MemoryStream; $buf = New-Object byte[] 65536
        try {
            while (($n = $s.Read($buf, 0, $buf.Length)) -gt 0) { $ms.Write($buf, 0, $n) }
        } catch [IO.IOException] {
            # 応答を受け取り終えた後の接続リセットは許容する（応答ヘッダーが届いていなければ失敗として扱う）。
            if ([Text.Encoding]::UTF8.GetString($ms.ToArray()).IndexOf("`r`n`r`n") -lt 0) { throw }
        }
        $all = $ms.ToArray()
        $text = [Text.Encoding]::UTF8.GetString($all)
        $i = $text.IndexOf("`r`n`r`n")
        $status = [int]([regex]::Match($text, '^HTTP/1\.1 (\d{3})').Groups[1].Value)
        $bodyText = if ($i -ge 0) { $text.Substring($i + 4) } else { '' }
        $json = $null; try { if ($bodyText.TrimStart().StartsWith('{')) { $json = $bodyText | ConvertFrom-Json } } catch {}
        return [pscustomobject]@{ Status = $status; Body = $bodyText; Json = $json; Head = $(if ($i -ge 0) { $text.Substring(0, $i) } else { $text }) }
    } finally { $client.Close() }
}

function Invoke-V92Api {
    param([int]$Port, [string]$Token, [string]$Method, [string]$Path, $Object = $null)
    $h = @{ 'X-Yaku-Session' = $Token; 'Sec-Fetch-Site' = 'same-origin' }
    $body = $null
    if ($Method -eq 'POST') { $h['Origin'] = "http://127.0.0.1:$Port"; $h['Content-Type'] = 'application/json'; $body = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $(if ($null -eq $Object) { @{} } else { $Object }) -Depth 20 -Compress)) }
    return (Invoke-V92Raw -Port $Port -Method $Method -Path $Path -Headers $h -Body $body)
}

function Get-V92Boot {
    param([int]$Port)
    $r = Invoke-V92Raw -Port $Port -Path '/'
    $m = [regex]::Match($r.Body, 'window\.__YAKU_BOOT__ = (\{.*?\});\s*\n')
    if (-not $m.Success) { $m = [regex]::Match($r.Body, 'window\.__YAKU_BOOT__ = (\{.*\});') }
    $obj = $null; if ($m.Success) { $obj = $m.Groups[1].Value.Replace('<\/', '</') | ConvertFrom-Json }
    return [pscustomobject]@{ Status = $r.Status; Boot = $obj; Html = $r.Body }
}

function Wait-V92Job {
    param([int]$Port, [string]$Token, [string]$JobId, [string[]]$Until = @('completed', 'completed_incomplete', 'failed', 'paused', 'cancelled'), [int]$TimeoutSec = 240, [scriptblock]$Condition = $null)
    $dl = (Get-Date).AddSeconds($TimeoutSec)
    while ((Get-Date) -lt $dl) {
        $r = Invoke-V92Api -Port $Port -Token $Token -Method 'GET' -Path "/api/jobs/$JobId"
        if ($r.Status -eq 200) {
            $j = $r.Json.job
            if ($null -ne $Condition) { if (& $Condition $j) { return $j } }
            elseif ($Until -contains [string]$j.status) { return $j }
        }
        Start-Sleep -Milliseconds 300
    }
    throw "timeout waiting job $JobId"
}

function Start-V92Server {
    param([string]$Name, [int]$DelayMs = 0, [string]$MockLog = '')
    $port = Get-V92FreePort
    $data = Join-Path $WorkDir ($Name + '_data')
    $www = Join-Path $WorkDir 'www_fixture'
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = 'powershell.exe'
    $psi.Arguments = ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -NoBrowser -UseMockTranslator -Port {1}' -f (Join-Path $AppRoot 'Start-YakuLingo.ps1'), $port)
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['YAKULINGO_DATA_DIR'] = $data
    $psi.EnvironmentVariables['YAKULINGO_WWW_ROOT'] = $www
    $psi.EnvironmentVariables['YAKULINGO_FALLBACK_OUTPUT_DIR'] = (Join-Path $WorkDir ($Name + '_fallback'))
    $psi.EnvironmentVariables['YAKULINGO_NO_SHELL_OPEN'] = '1'
    $psi.EnvironmentVariables['YAKULINGO_MOCK_DELAY_MS'] = [string]$DelayMs
    $psi.EnvironmentVariables['YAKULINGO_MOCK_LOG'] = $MockLog
    $p = [Diagnostics.Process]::Start($psi)
    $dl = (Get-Date).AddSeconds(90)
    while ((Get-Date) -lt $dl) {
        try { $r = Invoke-V92Raw -Port $port -Path '/api/instance' -TimeoutMs 2000; if ($r.Status -eq 200) { break } } catch {}
        if ($p.HasExited) { throw ('server exited: ' + $p.StandardError.ReadToEnd()) }
        Start-Sleep -Milliseconds 300
    }
    $boot = Get-V92Boot -Port $port
    return [pscustomobject]@{ Port = $port; Process = $p; Token = [string]$boot.Boot.token; Data = $data }
}

function Stop-V92Server {
    param($Srv)
    try { $null = Invoke-V92Api -Port $Srv.Port -Token $Srv.Token -Method 'POST' -Path '/api/shutdown' -Object @{ force = $true } } catch {}
    if (-not $Srv.Process.WaitForExit(15000)) { try { $Srv.Process.Kill() } catch {} }
}

function Open-V92ExcelLock {
    param([string]$Path)
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try { $xl.AutomationSecurity = 3 } catch {}
    $wb = $xl.Workbooks.Open($Path, 0, $false)
    return [pscustomobject]@{ Xl = $xl; Wb = $wb }
}
function Close-V92ExcelLock { param($L) try { $L.Wb.Close($false) } catch {}; Stop-V92Excel $L.Xl }

function Invoke-V92T5 {
    Write-Host 'T5 ライフサイクル・F5・中断再開・3 局面ロック耐性' -ForegroundColor Cyan
    $www = Join-Path $WorkDir 'www_fixture'; New-Item -ItemType Directory -Path $www -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $www 'index.html'), "<!doctype html><html><head><meta charset=`"utf-8`"><title>Yakulingo</title><link rel=`"stylesheet`" href=`"/styles.css`"><script id=`"yaku-boot`">`n/*__YAKU_BOOT_INJECT__*/`n(function(){var b=window.__YAKU_BOOT__||{};document.documentElement.setAttribute('data-stage',b.initialStage||'s1');})();`n</script></head><body>fixture</body></html>", (New-Object Text.UTF8Encoding($false)))
    [IO.File]::WriteAllText((Join-Path $www 'styles.css'), 'body{margin:0}', (New-Object Text.UTF8Encoding($false)))
    $work = Join-Path $WorkDir 't5'; New-Item -ItemType Directory -Path $work -Force | Out-Null
    $src = Join-Path $work 'lock_src.xlsx'; Copy-Item $script:Fixtures.Main $src -Force
    $srv = Start-V92Server -Name 't5a' -DelayMs 200
    try {
        $P = $srv.Port; $T = $srv.Token
        Assert-V92 'T5' 'GET / で __YAKU_BOOT__ を同期注入（token 64 桁 hex・version・initialStage s1）' ($T -match '^[0-9a-f]{64}$' -and (Get-V92Boot -Port $P).Boot.initialStage -eq 's1' -and (Get-V92Boot -Port $P).Boot.version -eq 'V92.00')
        $noTok = Invoke-V92Raw -Port $P -Path '/api/health'
        $badHost = Invoke-V92Raw -Port $P -Path '/api/health' -Headers @{ Host = 'evil.example:80'; 'X-Yaku-Session' = $T }
        $noOrigin = Invoke-V92Raw -Port $P -Method 'POST' -Path '/api/settings' -Headers @{ 'X-Yaku-Session' = $T } -Body ([Text.Encoding]::UTF8.GetBytes('{}'))
        $cross = Invoke-V92Raw -Port $P -Path '/api/health' -Headers @{ 'X-Yaku-Session' = $T; 'Sec-Fetch-Site' = 'cross-site' }
        $inst = Invoke-V92Raw -Port $P -Path '/api/instance'
        Assert-V92 'T5' '認証：token 不一致・Host 不正・Origin 欠落・cross-site はすべて 403 ERR_AUTH_FORBIDDEN、/api/instance のみ認証不要' ($noTok.Status -eq 403 -and $noTok.Json.error.code -eq 'ERR_AUTH_FORBIDDEN' -and $badHost.Status -eq 403 -and $noOrigin.Status -eq 403 -and $cross.Status -eq 403 -and $inst.Status -eq 200 -and $inst.Json.buildId -eq 'V92.00')
        $bad = Join-Path $work 'x.xls'; [IO.File]::WriteAllBytes($bad, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0))
        $enc = Join-Path $work 'enc.xlsx'; [IO.File]::WriteAllBytes($enc, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0))
        $r1 = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $bad }) }
        $r2 = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $enc }) }
        $r3 = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = (Join-Path $work 'nothing.xlsx') }) }
        Assert-V92 'T5' 'エラー契約：.xls→400 UNSUPPORTED / OLE2 の .xlsx→400 PASSWORD_PROTECTED / 不存在→404 NOT_FOUND' ($r1.Status -eq 400 -and $r1.Json.error.code -eq 'ERR_FILE_UNSUPPORTED_FORMAT' -and $r2.Status -eq 400 -and $r2.Json.error.code -eq 'ERR_FILE_PASSWORD_PROTECTED' -and $r3.Status -eq 404 -and $r3.Json.ok -eq $false)

        # ① 原本ロック中の inspect / 翻訳
        $lock = Open-V92ExcelLock -Path $src
        try {
            $ins = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $src }); outputDirOverride = $null }
            $boot2 = Get-V92Boot -Port $P
            $f = $ins.Json.files[0]
            $sheets = @($f.sheets | Where-Object { $_.defaultSelected } | ForEach-Object { $_.name })
            $job = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/jobs/file' -Object @{ inspectId = $ins.Json.inspectId; selectedSheetsByFile = @{ f_01 = $sheets }; direction = 'auto'; unitMode = 'oku'; overflowMode = 'wrap_and_report'; outputDirOverride = $null }
            $j3 = Wait-V92Job -Port $P -Token $T -JobId $job.Json.jobId -Condition { param($j) $j.status -in @('translating_pass1', 'auditing_pass2', 'writing_openxml', 'verifying_openxml', 'completed', 'completed_incomplete') }
            $boot3 = Get-V92Boot -Port $P
            $j1 = Wait-V92Job -Port $P -Token $T -JobId $job.Json.jobId
        } finally { Close-V92ExcelLock $lock }
        $boot4 = Get-V92Boot -Port $P
        $h4 = Invoke-V92Api -Port $P -Token $boot4.Boot.token -Method 'GET' -Path '/api/health'
        Assert-V92 'T5' '① 原本を Excel で開いたまま inspect（openInExcel・OPEN_IN_EXCEL 通知）と翻訳が成功' ($ins.Status -eq 200 -and $f.openInExcel -eq $true -and (@($f.notices | ForEach-Object { $_.code }) -contains 'OPEN_IN_EXCEL') -and $j1.status -in @('completed', 'completed_incomplete')) "status=$($j1.status)"
        Assert-V92 'T5' '④ F5 復元：S2→s2(activeInspect) / S3→s3 / S4→s4(activeJob)・同一 token で 403 ゼロ' ($boot2.Boot.initialStage -eq 's2' -and $null -ne $boot2.Boot.activeInspect -and ($boot3.Boot.initialStage -in @('s3', 's4')) -and $boot4.Boot.initialStage -eq 's4' -and $boot4.Boot.activeJob.jobId -eq $job.Json.jobId -and $boot4.Boot.token -eq $T -and $h4.Status -eq 200) "s2=$($boot2.Boot.initialStage) s3=$($boot3.Boot.initialStage) s4=$($boot4.Boot.initialStage)"
        $out1 = [string]$j1.outputs[0].outputPath

        # ② 出力先ロック中の _EN (2) 自動回避
        $lock = Open-V92ExcelLock -Path $out1
        try {
            $ins2 = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $src }) }
            $job2 = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/jobs/file' -Object @{ inspectId = $ins2.Json.inspectId; selectedSheetsByFile = @{ f_01 = $sheets }; direction = 'auto'; unitMode = 'oku'; overflowMode = 'wrap_and_report' }
            $j2 = Wait-V92Job -Port $P -Token $T -JobId $job2.Json.jobId
        } finally { Close-V92ExcelLock $lock }
        $out2 = [string]$j2.outputs[0].outputPath
        Assert-V92 'T5' '② 出力先が Excel で開かれていても失敗せず「_EN… (2).xlsx」へ連番出力' ($out2 -like '* (2).xlsx' -and [bool]$j2.outputs[0].renamedDueToLock -and (Test-Path $out2)) $out2

        # ③ S4 再書込時の Excel ロック → 409 保留 → overwrite / save_as_new
        $item = @($j2.reviewItems | Where-Object { $_.targetKind -eq 'cell' -and $_.canWrap }) | Select-Object -First 1
        $kept = @($j2.reviewItems | Where-Object { $_.reasonCode -eq 'numeric_mismatch_kept_source' }) | Select-Object -First 1
        $miss = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/review-action" -Object @{ itemId = $kept.itemId; action = 'apply_text'; newText = 'Revenue was oku' }
        Assert-V92 'T5' 'S4 直接編集で保護数値が欠落 → 400 ERR_REVIEW_NUMBER_MISSING' ($miss.Status -eq 400 -and $miss.Json.error.code -eq 'ERR_REVIEW_NUMBER_MISSING') ($miss.Body)
        $lock = Open-V92ExcelLock -Path $out2
        try {
            $wrap = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/review-action" -Object @{ itemId = $item.itemId; action = 'apply_wrap' }
            $pend = (Invoke-V92Api -Port $P -Token $T -Method 'GET' -Path "/api/jobs/$($job2.Json.jobId)").Json.job.outputs[0]
            $still = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/publish-pending" -Object @{ fileKey = 'f_01'; mode = 'overwrite' }
        } finally { Close-V92ExcelLock $lock }
        $ow = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/publish-pending" -Object @{ fileKey = 'f_01'; mode = 'overwrite' }
        $addr = [string]$item.address
        $sheetXml = Get-V92ZipText $out2 'xl/worksheets/sheet1.xml'
        $sIdx = [int]([regex]::Match($sheetXml, ('<c r="' + $addr + '"[^>]*\ss="(\d+)"')).Groups[1].Value)
        $stylesXml = Get-V92ZipText $out2 'xl/styles.xml'
        $xf = @([regex]::Matches([regex]::Match($stylesXml, '(?s)<cellXfs.*?</cellXfs>').Value, '<xf .*?(?:/>|</xf>)') | ForEach-Object { $_.Value })[$sIdx]
        Assert-V92 'T5' '③ S4 調整時に出力ブックがロック中 → 409 ERR_OUTPUT_LOCKED_BY_EXCEL（meta: lockedPath / suggestedCopyPath / pendingSavedInSession）・解除前の上書きも 409' ($wrap.Status -eq 409 -and $wrap.Json.error.code -eq 'ERR_OUTPUT_LOCKED_BY_EXCEL' -and $wrap.Json.error.meta.lockedPath -eq $out2 -and $wrap.Json.error.meta.pendingSavedInSession -eq $true -and [string]$wrap.Json.error.meta.suggestedCopyPath -like '*_調整済*' -and [bool]$pend.pendingUnpublishedChanges -and $still.Status -eq 409) ($wrap.Body)
        Assert-V92 'T5' '③ ロック解除後の overwrite が成功し、保留していた折り返し調整が反映（データ消失ゼロ）' ($ow.Status -eq 200 -and -not [bool]$ow.Json.outputs[0].pendingUnpublishedChanges -and $xf -match 'wrapText="1"') ("xf=$xf")
        $lock = Open-V92ExcelLock -Path $out2
        try {
            $newText = 'Edited ' + [string]$kept.currentText.Replace('MOCKDROP ', '')
            $txt = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/review-action" -Object @{ itemId = $kept.itemId; action = 'apply_text'; newText = ('Revenue reached 300 oku (edited)') }
            $saveNew = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$($job2.Json.jobId)/publish-pending" -Object @{ fileKey = 'f_01'; mode = 'save_as_new'; openInExcel = $false }
        } finally { Close-V92ExcelLock $lock }
        $newPath = [string]$saveNew.Json.outputs[0].outputPath
        $sstNew = if (Test-Path $newPath) { Get-V92ZipText $newPath 'xl/sharedStrings.xml' } else { '' }
        $openNew = if (Test-Path $newPath) { Test-V92ExcelOpenClean -Path $newPath } else { $null }
        Assert-V92 'T5' '③ ロック中の訳文編集 → 409 保留 → save_as_new で「_調整済」別ファイルに編集内容ごと保存（修復警告ゼロ）' ($txt.Status -eq 409 -and $saveNew.Status -eq 200 -and $newPath -like '*_調整済*.xlsx' -and $sstNew.Contains('Revenue reached 300 oku (edited)') -and $openNew.Opened -and -not $openNew.Repaired) $newPath
    } finally { Stop-V92Server $srv }

    # ⑤ 中断 → 再開（完了済みバッチを再翻訳しない）・同一出力
    $big1 = Join-Path $work 'big_a.xlsx'; Copy-Item $script:Fixtures.Big $big1 -Force
    $big2Dir = Join-Path $work 'ref'; New-Item -ItemType Directory -Path $big2Dir -Force | Out-Null
    $big2 = Join-Path $big2Dir 'big_a.xlsx'; Copy-Item $script:Fixtures.Big $big2 -Force
    $log = Join-Path $work 'mock_resume.log'
    $srv = Start-V92Server -Name 't5b' -DelayMs 1500 -MockLog $log
    try {
        $P = $srv.Port; $T = $srv.Token
        $ins = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $big1 }) }
        $job = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/jobs/file' -Object @{ inspectId = $ins.Json.inspectId; selectedSheetsByFile = @{ f_01 = @('Big') }; direction = 'auto'; unitMode = 'oku' }
        $jid = $job.Json.jobId
        $mid = Wait-V92Job -Port $P -Token $T -JobId $jid -Condition { param($j) ($j.sheetsProgress | Measure-Object -Property doneItems -Sum).Sum -ge 50 }
        $bootS3 = Get-V92Boot -Port $P
        $cancel = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path "/api/jobs/$jid/cancel"
        $paused = Wait-V92Job -Port $P -Token $T -JobId $jid -Until @('paused')
        $doneAtPause = ($paused.sheetsProgress | Measure-Object -Property doneItems -Sum).Sum
        $bootPaused = Get-V92Boot -Port $P
        $linesBefore = @([IO.File]::ReadAllLines($log)).Count
        $resume = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/jobs/file' -Object @{ resumeJobId = $jid }
        $final = Wait-V92Job -Port $P -Token $T -JobId $jid -Until @('completed', 'completed_incomplete', 'failed')
        $ids = @{}; $dups = 0
        foreach ($l in [IO.File]::ReadAllLines($log)) { $o = $l | ConvertFrom-Json; if ($o.kind -ne 'translate') { continue }; foreach ($i in @($o.ids)) { if ($ids.ContainsKey([string]$i)) { $dups++ } else { $ids[[string]$i] = $true } } }
        Assert-V92 'T5' '④ S3 で F5 → initialStage s3（翻訳中）' ($bootS3.Boot.initialStage -eq 's3' -and $bootS3.Boot.activeJob.jobId -eq $jid) $bootS3.Boot.initialStage
        Assert-V92 'T5' '⑤ バッチ途中キャンセル → paused・resumable（S1 に再開バナー情報）' ($cancel.Status -eq 200 -and $cancel.Json.status -eq 'paused' -and $cancel.Json.resumable -eq $true -and $doneAtPause -ge 50 -and $doneAtPause -lt 130 -and $bootPaused.Boot.resumableJob.jobId -eq $jid) "done=$doneAtPause"
        Assert-V92 'T5' '⑤ resumeJobId で再開し完了・完了済みバッチの再翻訳ゼロ（全 130 項目が各 1 回だけ翻訳）' ($resume.Status -eq 200 -and $final.status -eq 'completed' -and $ids.Count -eq 130 -and $dups -eq 0) "status=$($final.status) ids=$($ids.Count) dups=$dups"
        $insR = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $big2 }) }
        $jobR = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/jobs/file' -Object @{ inspectId = $insR.Json.inspectId; selectedSheetsByFile = @{ f_01 = @('Big') }; direction = 'auto'; unitMode = 'oku' }
        $finalR = Wait-V92Job -Port $P -Token $T -JobId $jobR.Json.jobId
        $a = [string]$final.outputs[0].outputPath; $b = [string]$finalR.outputs[0].outputPath
        $same = ((Get-V92ZipText $a 'xl/sharedStrings.xml') -eq (Get-V92ZipText $b 'xl/sharedStrings.xml')) -and ((Get-V92ZipText $a 'xl/worksheets/sheet1.xml') -eq (Get-V92ZipText $b 'xl/worksheets/sheet1.xml'))
        Assert-V92 'T5' '⑤ 中断再開した出力が、中断なしの出力と同一内容に到達' $same "$a vs $b"
        $sd = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/shutdown'
        $exited = $srv.Process.WaitForExit(15000)
        Assert-V92 'T5' 'POST /api/shutdown でサーバーが正常終了' ($sd.Status -eq 200 -and $exited)
    } finally { if (-not $srv.Process.HasExited) { Stop-V92Server $srv } }
}

# ======================================================================== T6（ヘッドレス Edge＋モック DOM）
function Start-V92HeadlessEdge {
    $port = Get-V92FreePort
    $prof = Join-Path $WorkDir ('edge_' + [guid]::NewGuid().ToString('N').Substring(0, 6))
    $p = Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList @('--headless=new', "--remote-debugging-port=$port", '--remote-debugging-address=127.0.0.1', "--user-data-dir=`"$prof`"", '--no-first-run', '--disable-extensions', '--window-size=1120,760', 'about:blank') -PassThru
    $dl = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $dl) { if (Test-YakuCdpAlive -Port $port) { break }; Start-Sleep -Milliseconds 200 }
    # 専用タブを 1 枚作って使う（ヘッドレス起動直後の edge:// 内部ページには触れない）。
    $tab = $null
    try { $tab = Invoke-YakuCdpHttp -Port $port -Path '/json/new?about:blank' -Method 'PUT' | ConvertFrom-Json } catch { $tab = Invoke-YakuCdpHttp -Port $port -Path '/json/new?about:blank' | ConvertFrom-Json }
    return [pscustomobject]@{ Port = $port; Process = $p; Profile = $prof; Ws = [string]$tab.webSocketDebuggerUrl }
}
function Get-V92EdgePage {
    param($Edge, [string]$Url)
    $ws = [string]$Edge.Ws
    $null = Invoke-YakuCdp -WsUrl $ws -Method 'Page.navigate' -Params @{ url = $Url }
    $dl = (Get-Date).AddSeconds(15)
    while ((Get-Date) -lt $dl) { try { if ((Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.readyState') -eq 'complete') { break } } catch {}; Start-Sleep -Milliseconds 150 }
    return $ws
}
function Stop-V92HeadlessEdge { param($Edge) try { Stop-YakuCopilotEdge -Port $Edge.Port } catch {}; Start-Sleep -Milliseconds 500; try { if (-not $Edge.Process.HasExited) { $Edge.Process.Kill() } } catch {} }

function Invoke-V92T6 {
    Write-Host 'T6 CDP /home DOM 耐性検査（モック DOM スナップショット）' -ForegroundColor Cyan
    $sel = Get-YakuSelectors
    $u = @{
        'https://copilot.cloud.microsoft/home?auth=2' = $true; 'https://m365.cloud.microsoft/chat/?auth=2' = $true; 'https://m365.cloud.microsoft/home' = $true
        'https://m365.cloud.microsoft/' = $false; 'https://evil.example.com/home' = $false; 'http://m365.cloud.microsoft/chat' = $false; 'https://m365.cloud.microsoft.evil.com/chat' = $false
    }
    $bad = @(); foreach ($k in $u.Keys) { if ((Test-YakuCopilotUrl -Url $k -Selectors $sel) -ne $u[$k]) { $bad += $k } }
    Assert-V92 'T6' 'copilot.cloud.microsoft/home?auth=2 を許可（許可ホスト・/home|/chat・クエリ許容、他は拒否）' ($bad.Count -eq 0) ($bad -join ', ')
    Assert-V92 'T6' 'サインイン判定はホスト（login.microsoftonline.com 等）で行い ?auth=2 では判定しない' ((Test-YakuAuthUrl -Url 'https://login.microsoftonline.com/common/oauth2' -Selectors $sel) -and -not (Test-YakuAuthUrl -Url 'https://copilot.cloud.microsoft/home?auth=2' -Selectors $sel))
    $dom = Join-Path $WorkDir 't6'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $rec = '<script>window.__clicks=[];document.addEventListener("click",function(e){var b=e.target.closest("button,a,[role=button]");if(b){window.__clicks.push(b.getAttribute("aria-label")||b.textContent.trim());}},true);</script>'
    $pages = @{
        'home_empty.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<nav><button aria-label=`"一時的なチャット`">一時的</button><button aria-label=`"新しいチャット`">＋</button></nav><main><div class=`"feed`">$('おすすめ ' * 1200)</div><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`"></div><button aria-label=`"送信`">→</button></main></body></html>"
        'chat_history.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<nav><button aria-label=`"一時的なチャット`">t</button><button>Temporary chat</button><button aria-label=`"チャット履歴`">h</button><button aria-label=`"新しいチャット`">＋</button></nav><main><div data-testid=`"user-message`">質問</div><div data-testid=`"copilot-message-reply`">回答</div><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`"></div></main></body></html>"
        'chat_ambiguous.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<nav><button aria-label=`"一時的なチャットを開始`">t</button><button>チャット</button><button aria-label=`"New chat (Temporary)`">x</button></nav><main><div data-testid=`"copilot-message-reply`">回答</div><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`"></div></main></body></html>"
        'send.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<main><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`">本文</div><button aria-label=`"フィードバックを送信`">f</button><button aria-label=`"Send feedback`">g</button><button aria-label=`"送信`">→</button></main></body></html>"
        'reply_done.html' = "<html><head><meta charset=`"utf-8`"></head><body><main><div data-testid=`"copilot-message-reply`">古い回答</div><div data-testid=`"copilot-message-reply`">[[ID:1]] Revenue&#8203; \[Ref.\] up\_to<br>[[ID:2]] OP (⟦#ABC⟧) oku<br>YAKULINGO_END:req123</div></main></body></html>"
        'reply_streaming.html' = "<html><head><meta charset=`"utf-8`"></head><body><main><div data-testid=`"copilot-message-reply`">[[ID:1]] Rev</div><button aria-label=`"Stop responding`">■</button></main></body></html>"
        'signin.html' = "<html><head><meta charset=`"utf-8`"></head><body><form><input type=`"email`" id=`"i0116`"><input type=`"password`"></form></body></html>"
    }
    foreach ($k in $pages.Keys) { [IO.File]::WriteAllText((Join-Path $dom $k), $pages[$k], (New-Object Text.UTF8Encoding($false))) }
    $edge = Start-V92HeadlessEdge
    try {
        $url = { param($n) ([Uri](Join-Path $dom $n)).AbsoluteUri }
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'home_empty.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(false)' -Selectors $sel
        $clicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' '空の /home（会話 0・入力欄空、フィード大量文字あり）で already_fresh 即通過・クリック 0 回' ($r.action -eq 'already_fresh' -and $clicks -eq '[]') "$($r.action) $clicks"
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'chat_history.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(false)' -Selectors $sel
        $clicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' '会話ありでは厳密一致「新しいチャット」のみクリック・「一時的なチャット」/Temporary/履歴は非クリック' ($r.action -eq 'clicked' -and $clicks -eq '["新しいチャット"]') "$($r.action) $clicks"
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'chat_ambiguous.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(false)' -Selectors $sel
        $clicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' '厳密一致が無ければ曖昧一致（/チャット|chat/）を使わず navigate を選ぶ（クリック 0 回）' ($r.action -eq 'navigate' -and $clicks -eq '[]') "$($r.action) $clicks"
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'send.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.send(false)' -Selectors $sel
        $clicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' '送信ボタンは「送信」厳密一致・「フィードバックを送信」「Send feedback」を除外' ($r.ok -and $r.label -eq '送信' -and $clicks -eq '["送信"]') $clicks
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'reply_done.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $body = Get-YakuReplyBody -Text ([string]$r.text) -RequestId 'req123'
        $parsed = ConvertFrom-YakuItemResponse -Text ([string]$r.text) -RequestId 'req123'
        Assert-V92 'T6' '終端マーカー抽出・ゼロ幅文字と Markdown エスケープの除去・[[ID:n]] 分解（最後の応答のみ）' (-not $r.stop -and $null -ne $body -and $parsed.Items['1'] -eq 'Revenue [Ref.] up_to' -and $parsed.Items['2'] -eq 'OP (⟦#ABC⟧) oku' -and $body -notmatch '古い回答' -and $body -notmatch '​') ("1=[" + $parsed.Items['1'] + "] 2=[" + $parsed.Items['2'] + "]")
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'reply_streaming.html')
        $r = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        Assert-V92 'T6' '生成中（停止ボタンあり・終端マーカー未着）は完了と判定しない' ($r.stop -and $null -eq (Get-YakuReplyBody -Text ([string]$r.text) -RequestId 'req123'))
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'signin.html')
        $st = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
        Assert-V92 'T6' 'パスワード入力欄・アカウント選択の DOM で signin_required を判定' ([bool]$st.signinRequired -and -not [bool]$st.composer)
    } finally { Stop-V92HeadlessEdge $edge }
    Invoke-V92T6CopilotCompat
}

function Invoke-V92T6CopilotCompat {
    Write-Host 'T6+ 2026-12 Copilot 互換・監査回帰検査（オフラインヘッドレス Edge＋単体）' -ForegroundColor Cyan
    $sel = Get-YakuSelectors

    # ---- C92-04 / C92-18：入力検証（短文+末尾改行OK・長文末尾欠落NG・NBSP/ゼロ幅正規化）
    $zw = ([char]0x200B) + ([char]0x200D) + ([char]0x2060) + ([char]0xFEFF)
    $nbsp = [char]0x00A0
    $mShort = Test-YakuPromptMatch -Expected '1234567890' -Actual ("1234567890`n`n")
    $longBase = ('A' * 2950) + "`nYAKULINGO_END:r1234567890"
    $longCut = 'A' * 2950
    $mLongCut = Test-YakuPromptMatch -Expected $longBase -Actual $longCut
    $mNbspZw = Test-YakuPromptMatch -Expected 'Hello World' -Actual ("Hello${nbsp}${zw}World`n")
    $normReply = ConvertFrom-YakuCopilotReplyText ("A${zw}${nbsp}B")
    $normCompact = Get-YakuCompactText ("A${zw}${nbsp} B`r`n")
    Assert-V92 'T6' 'C92-04/C92-18：入力検証は短文+改行OK・末尾欠落は10%差以内でもNG・NBSP/U+2060/ゼロ幅を正規化' ($mShort -and -not $mLongCut -and $mNbspZw -and $normReply -eq 'A B' -and $normCompact -eq 'AB') "short=$mShort cut=$mLongCut nbsp=$mNbspZw norm=[$normReply] compact=[$normCompact]"

    # ---- C92-02：終端マーカー単独行境界・プロンプトエコー除外
    $inlineMarker = Get-YakuReplyBody -Text 'Output YAKULINGO_END:r1 after translation' -RequestId 'r1'
    $echoPrompt = "ABSOLUTE RULES`n1. rule`nOUTPUT FORMAT`n[[ID:1]] <text>`nAfter the last item, output this line exactly:`nYAKULINGO_END:r1"
    $echoRes = Get-YakuReplyBody -Text $echoPrompt -RequestId 'r1'
    $validRes = Get-YakuReplyBody -Text "[[ID:1]] Good`nYAKULINGO_END:r1" -RequestId 'r1'
    Assert-V92 'T6' 'C92-02：終端マーカーは単独行境界のみ受理し、文中の埋め込みとプロンプトエコーを拒否' ($null -eq $inlineMarker -and $null -eq $echoRes -and $validRes -eq '[[ID:1]] Good') "inline=[$inlineMarker] echo=[$echoRes] valid=[$validRes]"

    # ---- C92-07 / C92-10 / C92-11 / C92-12 / C92-14 / C92-17：単体防御
    $freshHost = Get-YakuFreshChatUrl -CurrentUrl 'https://copilot.cloud.microsoft/home?auth=2' -Selectors $sel
    $authExtra = (Test-YakuAuthUrl -Url 'https://login.microsoft.com/oauth2' -Selectors $sel) -and (Test-YakuAuthUrl -Url 'https://account.microsoft.com/profile' -Selectors $sel) -and (Test-YakuAuthUrl -Url 'https://account.live.com/proofs' -Selectors $sel) -and (Test-YakuAuthUrl -Url 'https://aadcdn.msauth.net/app' -Selectors $sel)
    $saveShared = $env:YAKULINGO_SHARED_ROOT
    $unmountedOk = $false
    try {
        $env:YAKULINGO_SHARED_ROOT = 'Q:\nonexistent-drive\yakulingo'
        $s2 = Get-YakuSelectors
        $unmountedOk = ($null -ne $s2 -and @($s2.allowedHosts).Count -ge 2)
    } catch { $unmountedOk = $false } finally { $env:YAKULINGO_SHARED_ROOT = $saveShared }
    $savePort = $env:YAKULINGO_CDP_PORT
    $portOk = $false
    try {
        $env:YAKULINGO_CDP_PORT = 'abc'
        $pFallback = Get-YakuCdpPort
        $env:YAKULINGO_CDP_PORT = ''
        $pCfg = Get-YakuCdpPort -Config ([pscustomobject]@{ cdpPort = 9555 })
        $portOk = ($pFallback -eq 9433 -and $pCfg -eq 9555)
    } finally { $env:YAKULINGO_CDP_PORT = $savePort }
    $cmdOk = (Test-YakuEdgeCommandLineMatchesProfile -CommandLine 'msedge.exe --remote-debugging-port=9433 --user-data-dir="D:\work\v92\edge-profile"' -ProfileDir 'D:\work\v92\edge-profile' -Port 9433) -and -not (Test-YakuEdgeCommandLineMatchesProfile -CommandLine 'msedge.exe --remote-debugging-port=9433 --user-data-dir="D:\other\edge-profile"' -ProfileDir 'D:\work\v92\edge-profile' -Port 9433)
    $ccSrc = [IO.File]::ReadAllText((Join-Path $AppRoot 'src\CopilotClient.ps1'))
    $proxyBypassOk = $ccSrc.Contains('$ws.Options.Proxy = $null')
    Assert-V92 'T6' 'C92-07/10/11/12/14/17：信頼ホスト維持・追加認証ホスト・未マウントドライブ耐性・不正ポート耐性・厳密プロファイル照合・WSプロキシ無効化' ($freshHost -eq 'https://copilot.cloud.microsoft/chat/' -and $authExtra -and $unmountedOk -and $portOk -and $cmdOk -and $proxyBypassOk) "host=$freshHost auth=$authExtra drv=$unmountedOk port=$portOk cmd=$cmdOk proxy=$proxyBypassOk"

    # ---- C92-16：Pass 2 監査の FramingOk=$false は半分割リトライ後に audit_unverified で全件要確認化
    $script:c16Calls = 0
    $p2Res = & {
        function Invoke-YakuTranslatorTurn {
            param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
            $script:c16Calls++
            return 'Sorry, I could not follow the requested format.'
        }
        $pairs = @(
            [pscustomobject]@{ Id = 1; Masked = '売上高は⟦#AAA⟧ oku'; Translation = 'Revenue is ⟦#AAA⟧ oku'; StyleIds = @() },
            [pscustomobject]@{ Id = 2; Masked = '営業利益は⟦#BBB⟧ oku'; Translation = 'OP is ⟦#BBB⟧ oku'; StyleIds = @() }
        )
        Invoke-YakuPass2Audit -Shared @{ UseMock = $false } -Pairs $pairs -Direction 'ja_to_en'
    }
    $noteUnv = Format-YakuAuditNote -FixType 'audit_unverified' -Note '別パス監査の応答形式を確認できなかったため手動確認が必要です'
    Assert-V92 'T6' 'C92-16：Pass 2 監査の形式破損時は半分割リトライ（計 3 回）後に全項目を Flagged / audit_unverified にする' ($script:c16Calls -eq 3 -and $p2Res.ContainsKey('1') -and $p2Res.ContainsKey('2') -and [bool]$p2Res['1'].Flagged -and [string]$p2Res['1'].FixType -eq 'audit_unverified' -and [bool]$p2Res['2'].Flagged -and $noteUnv -eq '別パス監査の応答形式を確認できなかったため手動確認が必要です') "calls=$($script:c16Calls) keys=$($p2Res.Keys -join ',') note=$noteUnv"

    # ---- 実ヘッドレス Edge によるオフライン DOM / CDP 結合テスト
    $dom = Join-Path $WorkDir 't6_compat'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $rec = '<script>window.__clicks=[];document.addEventListener("click",function(e){var b=e.target.closest("button,a,[role=button]");if(b){window.__clicks.push(b.getAttribute("aria-label")||b.textContent.trim());}},true);</script>'
    $pages = @{
        'wait_item.html' = '<html><head><meta charset="utf-8"></head><body><main><div data-testid="markdown-reply">[[ID:1]] Path A\\B \[note\]<br>[[ID:2]] Profit (⟦#ABC⟧) oku<br>YAKULINGO_END:reqW1</div><div data-testid="markdown-reply">   </div></main></body></html>'
        'wait_audit.html' = '<html><head><meta charset="utf-8"></head><body><main><div data-content="ai-message"><div id="cot-1-activity-panel">12s 間の推論</div><div data-testid="markdown-reply">[[FIX:1]] type=omission || Revised text<br>YAKULINGO_END:reqA1</div><div role="toolbar"><button>コピー</button><button>高評価</button></div></div></main></body></html>'
        'echo_only.html' = '<html><head><meta charset="utf-8"></head><body><main><article><div data-content="user-message">ABSOLUTE RULES<br>OUTPUT FORMAT<br>YAKULINGO_END:reqE1</div></article></main></body></html>'
        'echo_and_ai.html' = '<html><head><meta charset="utf-8"></head><body><main><article><div data-content="user-message">[[ID:1]] 売上<br>YAKULINGO_END:reqE2</div><div data-content="ai-message"><div id="cot-2-activity-panel">コーディングと実行</div>[[ID:1]] Revenue<br>YAKULINGO_END:reqE2<div role="toolbar"><button>コピー</button></div></div></article></main></body></html>'
        'beforeunload_src.html' = '<html><head><meta charset="utf-8"></head><body><button id="act">act</button><script>window.__acted=false;document.getElementById("act").addEventListener("click",function(){window.__acted=true;});window.addEventListener("beforeunload",function(e){e.preventDefault();e.returnValue="";});</script></body></html>'
        'beforeunload_dst.html' = '<html><head><meta charset="utf-8"></head><body><main id="dst">ARRIVED</main></body></html>'
        'hidden_ancestors.html' = '<html><head><meta charset="utf-8"></head><body><script>Object.defineProperty(document,"visibilityState",{get:function(){return "hidden";},configurable:true});</script><div style="display:none"><input type="password"><button aria-label="停止">■</button></div><div hidden><button aria-label="送信">→</button></div><div aria-hidden="true"><button aria-label="応答を停止">■</button></div><div inert><button aria-label="Send">→</button></div><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></main></body></html>'
        'send_en_dialog.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<div role=`"dialog`"><button>送信</button><button>Send</button></div><main><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`">body</div><button aria-label=`"Send message to Copilot`" class=`"fai-SendButton`">→</button></main></body></html>"
        'send_retry_confirm.html' = '<html><head><meta charset="utf-8"></head><body><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox">prompt body</div><button id="sb" aria-label="送信">→</button></main><script>window.__sendClicks=0;document.getElementById("sb").addEventListener("click",function(){window.__sendClicks++;if(window.__sendClicks>=2){document.getElementById("m365-chat-editor-target-element").textContent="";}});</script></body></html>'
        'temp_chat_on.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<nav><button aria-label=`"一時的なチャット`" aria-pressed=`"true`">一時的</button></nav><main><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`"></div></main></body></html>"
        'new_chat_traps.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<nav><button aria-label=`"新規`" aria-haspopup=`"menu`">新規</button><div role=`"listitem`"><button>新規</button></div><a href=`"/chats/abc1234567`">新規</a></nav><main><div data-content=`"user-message`">Q</div><div data-testid=`"markdown-reply`">A</div><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`"></div></main></body></html>"
        'lexical_paste_block.html' = '<html><head><meta charset="utf-8"></head><body><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox">古い残骸テキスト</div></main><script>document.getElementById("m365-chat-editor-target-element").addEventListener("paste",function(e){e.preventDefault();});</script></body></html>'
        'shadow_dom.html' = '<html><head><meta charset="utf-8"></head><body><div id="host"></div><script>window.__shadowSent=false;var sr=document.getElementById("host").attachShadow({mode:"open"});sr.innerHTML="<div id=\"m365-chat-editor-target-element\" contenteditable=\"true\" role=\"textbox\">hi</div><button aria-label=\"Send message to Copilot\">Send</button><div data-testid=\"markdown-reply\">[[ID:1]] Shadow OK<br>YAKULINGO_END:reqS1</div>";sr.querySelector("button").addEventListener("click",function(){window.__shadowSent=true;});</script></body></html>'
        'progress_and_stop.html' = '<html><head><meta charset="utf-8"></head><body><main><div id="cot-1-activity-panel">12s 間の推論</div><button id="stp" aria-label="応答を停止">■</button></main><script>window.__stopped=0;document.getElementById("stp").addEventListener("click",function(){window.__stopped++;});</script></body></html>'
        'notice_limit.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert">メッセージの利用上限に達しました。しばらくしてからお試しください。</div></body></html>'
        'notice_error.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert">問題が発生しました。もう一度お試しください。</div></body></html>'
        'notice_captcha.html' = "<html><head><meta charset=`"utf-8`"></head><body>$rec<div role=`"dialog`">セキュリティ確認：人間であることを確認してください。<button>Verify</button></div></body></html>"
        'no_start.html' = '<html><head><meta charset="utf-8"></head><body><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></main></body></html>'
    }
    foreach ($k in $pages.Keys) { [IO.File]::WriteAllText((Join-Path $dom $k), $pages[$k], (New-Object Text.UTF8Encoding($false))) }

    $edge = Start-V92HeadlessEdge
    try {
        $url = { param($n) ([Uri](Join-Path $dom $n)).AbsoluteUri }

        # C92-01 + C92-02：Wait-YakuCopilotReply → ConvertFrom-YakuItemResponse（末尾空ノード回避＋\\二重アンエスケープ防止）
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'wait_item.html')
        $rawW = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqW1' -Selectors $sel -TimeoutSeconds 10 -PollMs 150
        $parsedW = ConvertFrom-YakuItemResponse -Text $rawW -RequestId 'reqW1'
        Assert-V92 'T6' 'C92-01/C92-02：Wait-YakuCopilotReply→ConvertFrom-YakuItemResponse 結合・末尾空ノード回避・\\ 二重アンエスケープ防止' ($parsedW.FramingOk -and $parsedW.Items['1'] -eq 'Path A\B [note]' -and $parsedW.Items['2'] -eq 'Profit (⟦#ABC⟧) oku') "framing=$($parsedW.FramingOk) 1=[$($parsedW.Items['1'])] 2=[$($parsedW.Items['2'])]"

        # C92-01 + C92-02：Wait-YakuCopilotReply → ConvertFrom-YakuAuditResponse ＋ 推論パネル/ツールバー除外
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'wait_audit.html')
        $rawA = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqA1' -Selectors $sel -TimeoutSeconds 10 -PollMs 150
        $parsedA = ConvertFrom-YakuAuditResponse -Text $rawA -RequestId 'reqA1'
        Assert-V92 'T6' 'C92-01/C92-02：Wait-YakuCopilotReply→ConvertFrom-YakuAuditResponse 結合・推論パネル/ツールバー除外' ($parsedA.FramingOk -and $parsedA.Fixes.ContainsKey('1') -and $parsedA.Fixes['1'].Text -eq 'Revised text' -and $rawA -notmatch '間の推論|コピー|高評価') "framing=$($parsedA.FramingOk) raw=[$rawA]"

        # C92-02：プロンプトエコー（user-message のみ／user-message+ai-message 共存・直接コンテナ除外）
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'echo_only.html')
        $reOnly = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'echo_and_ai.html')
        $reBoth = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $parsedE = ConvertFrom-YakuItemResponse -Text ([string]$reBoth.text) -RequestId 'reqE2'
        Assert-V92 'T6' 'C92-02：article 内 user-message のプロンプトエコーを誤一致せず、ai-message 本文のみ抽出（推論・ツールバー除外）' ((-not [bool]$reOnly.found) -and [bool]$reBoth.found -and $parsedE.FramingOk -and $parsedE.Items['1'] -eq 'Revenue' -and ([string]$reBoth.text) -notmatch 'コーディングと実行|コピー|売上') "only=$($reOnly.found) both=$($reBoth.text)"

        # C92-03：beforeunload 付きページを Invoke-YakuCdpNavigate で 5 秒以内に遷移
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'beforeunload_src.html')
        $null = Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.getElementById("act").click(); true'
        $swNav = [Diagnostics.Stopwatch]::StartNew()
        $null = Invoke-YakuCdpNavigate -WsUrl $ws -Url (& $url 'beforeunload_dst.html') -TimeoutSeconds 10
        $dlNav = (Get-Date).AddSeconds(5)
        $arrived = $false
        while ((Get-Date) -lt $dlNav) {
            try { if ((Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.getElementById("dst") ? document.getElementById("dst").textContent : ""') -eq 'ARRIVED') { $arrived = $true; break } } catch {}
            Start-Sleep -Milliseconds 150
        }
        $swNav.Stop()
        Assert-V92 'T6' 'C92-03：beforeunload ダイアログ発火ページを Page.enable＋自動承認で 5 秒以内に遷移完了' ($arrived -and $swNav.Elapsed.TotalSeconds -lt 5.5) "arrived=$arrived sec=$($swNav.Elapsed.TotalSeconds)"

        # C92-05：最小化相当（visibilityState=hidden）でも非表示祖先配下の password/停止/送信を可視扱いしない
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'hidden_ancestors.html')
        $stHid = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        Assert-V92 'T6' 'C92-05：visibilityState=hidden でも display:none/hidden/aria-hidden/inert 祖先配下を不可視判定（通常入力欄のみ検出）' ([string]::IsNullOrEmpty([string]$stHid.signinDom) -and -not [bool]$stHid.stop -and -not [bool]$stHid.send -and [bool]$stHid.composer) ("signin=$($stHid.signinDom) stop=$($stHid.stop) send=$($stHid.send) comp=$($stHid.composer)")

        # C92-06：英語 UI 送信ボタン＋ダイアログ内「送信」除外＋送信成立確認と 1 回再試行
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'send_en_dialog.html')
        $seEn = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.send(false)' -Selectors $sel
        $clEn = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'send_retry_confirm.html')
        $seRetry = Send-YakuCopilotPrompt -WsUrl $ws -Selectors $sel -VerifySend -ConfirmWaitMs 800
        $retryCnt = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__sendClicks')
        Assert-V92 'T6' 'C92-06：英語 UI 送信ボタン検出・dialog 内送信除外・1回目空振り時に 1 回再試行して送信成立確認' ([bool]$seEn.ok -and $clEn -eq '["Send message to Copilot"]' -and [bool]$seRetry.ok -and [bool]$seRetry.confirmed -and [bool]$seRetry.retried -and $retryCnt -eq 2) "en=$($seEn.label)/$clEn retry=$($seRetry.ok)/$($seRetry.confirmed)/$retryCnt"

        # C92-07：一時チャット ON 非通過＋aria-haspopup / listitem / 会話リンクの「新規」除外
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'temp_chat_on.html')
        $stTc = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $frTc = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(true)' -Selectors $sel
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'new_chat_traps.html')
        $frTrap = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(false)' -Selectors $sel
        $clTrap = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' 'C92-07：一時チャット ON は already_fresh にせず、aria-haspopup/listitem/会話リンクの「新規」を除外して navigate を選択' ([bool]$stTc.tempChatActive -and [string]$frTc.action -ne 'already_fresh' -and [string]$frTrap.action -eq 'navigate' -and $clTrap -eq '[]') "tc=$($stTc.tempChatActive)/$($frTc.action) trap=$($frTrap.action)/$clTrap"

        # C92-04：paste 拒否 Lexical 相当で残骸クリア＋サロゲートペア境界跨ぎ 6100 字チャンク投入
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'lexical_paste_block.html')
        $emoji = [char]::ConvertFromUtf32(0x1F600)
        $bigPrompt = ('X' * 2999) + $emoji + ('Y' * 3099) + "`nYAKULINGO_END:reqBig1"
        $setOk = Set-YakuCopilotPrompt -WsUrl $ws -Prompt $bigPrompt -Selectors $sel
        $gotText = [string](Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readText()' -Selectors $sel)
        Assert-V92 'T6' 'C92-04：paste 拒否 contenteditable で既存残骸をクリアしサロゲート境界跨ぎ 6,100 字チャンク投入が完全一致' ($setOk -and (Test-YakuPromptMatch -Expected $bigPrompt -Actual $gotText) -and -not $gotText.Contains('古い残骸')) "setOk=$setOk gotLen=$($gotText.Length)"

        # C92-09：open Shadow DOM 内の composer / 送信ボタン / markdown-reply 検出
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'shadow_dom.html')
        $stSh = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $snSh = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.send(false)' -Selectors $sel
        $rpSh = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $shSent = [bool](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__shadowSent')
        Assert-V92 'T6' 'C92-09：open Shadow DOM 内の入力欄・送信ボタン・応答ノードを検出・操作' ([bool]$stSh.composer -and [bool]$snSh.ok -and $shSent -and [bool]$rpSh.found -and ([string]$rpSh.text).Contains('Shadow OK')) "comp=$($stSh.composer) send=$($snSh.ok)/$shSent reply=$($rpSh.text)"

        # C92-08：進捗パネル＋応答を停止検知（早期無応答誤打ち切りなし）・キャンセル時 Stop 押下・上限/エラー/CAPTCHA 分類
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'progress_and_stop.html')
        $rpPr = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $cancelCode = ''
        try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqP1' -Selectors $sel -TimeoutSeconds 5 -NoStartSeconds 1 -PollMs 150 -ShouldCancel { $true } } catch { $cancelCode = Get-YakuErrorCode $_ }
        $stoppedCnt = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__stopped')
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_limit.html')
        $limCode = ''; try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqL1' -Selectors $sel -TimeoutSeconds 5 -PollMs 150 } catch { $limCode = Get-YakuErrorCode $_ }
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_error.html')
        $errCode = ''; try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqEr1' -Selectors $sel -TimeoutSeconds 5 -PollMs 150 } catch { $errCode = Get-YakuErrorCode $_ }
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_captcha.html')
        $capCode = ''; try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqC1' -Selectors $sel -TimeoutSeconds 5 -PollMs 150 } catch { $capCode = Get-YakuErrorCode $_ }
        $capClicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        Assert-V92 'T6' 'C92-08：進捗パネル/応答を停止検知・キャンセル時 Stop 押下・上限/エラー/CAPTCHA 即時分類（CAPTCHA 非操作）' ([bool]$rpPr.generating -and [bool]$rpPr.progress -and $cancelCode -eq 'ERR_JOB_CANCELLED' -and $stoppedCnt -eq 1 -and $limCode -eq 'ERR_COPILOT_LIMIT' -and $errCode -eq 'ERR_COPILOT_ERROR' -and $capCode -eq 'ERR_COPILOT_CAPTCHA' -and $capClicks -eq '[]') "gen=$($rpPr.generating) prog=$($rpPr.progress) cancel=$cancelCode stop=$stoppedCnt lim=$limCode err=$errCode cap=$capCode clicks=$capClicks"

        # C92-08（続）：進捗中は初動無応答で誤打ち切りせずタイムアウト時 Stop 押下／完全無応答のみ初動打ち切り／一時 CDP 失敗耐性
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'progress_and_stop.html')
        $progToMsg = ''; try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqP2' -Selectors $sel -TimeoutSeconds 2 -NoStartSeconds 1 -PollMs 150 } catch { $progToMsg = $_.Exception.Message }
        $progStopCnt = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__stopped')
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'no_start.html')
        $swNs = [Diagnostics.Stopwatch]::StartNew()
        $nsMsg = ''; try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqNS' -Selectors $sel -TimeoutSeconds 10 -NoStartSeconds 1 -PollMs 150 } catch { $nsMsg = $_.Exception.Message }
        $swNs.Stop()
        $script:flakyN = 0
        $flakyOut = & {
            function Invoke-YakuCopilotDom {
                param([string]$WsUrl, [string]$Call, $Selectors = $null, [int]$TimeoutSeconds = 20)
                $script:flakyN++
                if ($script:flakyN -le 2) { throw 'transient cdp glitch' }
                return [pscustomobject]@{ found = $true; text = "[[ID:1]] OK`nYAKULINGO_END:reqF1"; stop = $false; generating = $false; progress = $false; notice = [pscustomobject]@{ kind = ''; text = '' }; url = 'https://m365.cloud.microsoft/home'; signinDom = '' }
            }
            Wait-YakuCopilotReply -WsUrl 'ws://x' -RequestId 'reqF1' -Selectors $sel -TimeoutSeconds 10 -PollMs 50 -MaxEvalErrors 5
        }
        $legacySel = [pscustomobject]@{
            allowedHosts = @('m365.cloud.microsoft'); allowedPathRegex = '^/(home|chat)(/.*)?$'; authHosts = @('login.microsoftonline.com')
            composerSelectors = @('#m365-chat-editor-target-element'); newChatExactLabels = @('新しいチャット'); newChatExcludeRegex = '一時的'
            sendButtonExactLabels = @('送信'); sendButtonExcludeRegex = 'フィードバック'; stopGeneratingLabels = @('停止')
            assistantMessageSelectors = @("[data-content='ai-message']", "[data-testid='markdown-reply']"); userMessageSelectors = @("[data-testid='user-message']")
            signinDomSelectors = @("input[type='password']")
        }
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'wait_audit.html')
        $legReply = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $legacySel
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_limit.html')
        $legLim = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $legacySel
        Assert-V92 'T6' 'C92-08/互換：進捗中は初動誤打ち切りせずタイムアウト時 Stop・無応答のみ早期打ち切り・一時 CDP 失敗耐性・旧 selectors.json 互換' ($progToMsg -notmatch '初動無応答' -and $progStopCnt -ge 1 -and $nsMsg -match '初動無応答' -and $swNs.Elapsed.TotalSeconds -lt 4.5 -and $flakyOut.Contains('YAKULINGO_END:reqF1') -and ([string]$legReply.text) -notmatch '間の推論|コピー' -and [string]$legLim.notice.kind -eq 'limit') "progMsg=$progToMsg stop=$progStopCnt nsMsg=$nsMsg sec=$($swNs.Elapsed.TotalSeconds) legLim=$($legLim.notice.kind)"
    } finally { Stop-V92HeadlessEdge $edge }
    Invoke-V92T6XReview
}

function Invoke-V92T6XReview {
    Write-Host 'T6+ クロスレビュー（X92-01〜13）回帰検査（オフラインヘッドレス Edge＋単体）' -ForegroundColor Cyan
    $sel = Get-YakuSelectors

    # ---- X92-04：終端マーカーの軽い装飾許容・文中埋め込み拒否・別ID接頭辞拒否
    $mDot = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4." -RequestId 'r4'
    $mJpDot = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4。" -RequestId 'r4'
    $mFoot1 = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4 [1]" -RequestId 'r4'
    $mFoot2 = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4¹" -RequestId 'r4'
    $mQuote = Get-YakuReplyBody -Text "[[ID:1]] OK`n> 「YAKULINGO_END:r4」" -RequestId 'r4'
    $mInline = Get-YakuReplyBody -Text 'Please output YAKULINGO_END:r4 at the end.' -RequestId 'r4'
    $mPrefix = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r42" -RequestId 'r4'
    Assert-V92 'T6' 'X92-04：終端マーカーは句点・注番号・引用括弧の軽い装飾を許容し、文中埋め込み・別ID接頭辞は拒否' ($mDot -eq '[[ID:1]] OK' -and $mJpDot -eq '[[ID:1]] OK' -and $mFoot1 -eq '[[ID:1]] OK' -and $mFoot2 -eq '[[ID:1]] OK' -and $mQuote -eq '[[ID:1]] OK' -and $null -eq $mInline -and $null -eq $mPrefix) "dot=[$mDot] jp=[$mJpDot] f1=[$mFoot1] f2=[$mFoot2] q=[$mQuote] inl=[$mInline] pfx=[$mPrefix]"

    # ---- X92-05（単体）：送信できたが状態を読めないときは再試行しない
    $script:xrSendCount = 0
    $unreadableSend = & {
        function Invoke-YakuCopilotDom {
            param([string]$WsUrl, [string]$Call, $Selectors = $null, [int]$TimeoutSeconds = 20)
            if ($Call -eq 'L.send(false)') {
                $script:xrSendCount++
                return [pscustomobject]@{ ok = $true; label = '送信'; x = 100; y = 100; inTop = $true; hitOk = $true }
            }
            if ($Call -eq 'L.state()') { throw 'execution context destroyed' }
            return $null
        }
        Send-YakuCopilotPrompt -WsUrl 'ws://x' -Selectors $sel -VerifySend -ConfirmWaitMs 400 -ExpectedPrompt 'hello'
    }
    Assert-V92 'T6' 'X92-05：送信後に L.state() を読めないときは再試行せずクリック 1 回で止める' (-not [bool]$unreadableSend.ok -and -not [bool]$unreadableSend.retried -and $script:xrSendCount -eq 1) "ok=$($unreadableSend.ok) retried=$($unreadableSend.retried) calls=$($script:xrSendCount)"

    # ---- X92-13：settings.default.json に noStartTimeoutSeconds・responseStableAcceptSeconds が定義されている
    $defCfg = [IO.File]::ReadAllText((Join-Path $AppRoot 'config\settings.default.json')) | ConvertFrom-Json
    Assert-V92 'T6' 'X92-13/02：settings.default.json に noStartTimeoutSeconds・responseStableAcceptSeconds を保持' ([int]$defCfg.noStartTimeoutSeconds -eq 60 -and [int]$defCfg.responseStableAcceptSeconds -eq 30) "noStart=$($defCfg.noStartTimeoutSeconds) stable=$($defCfg.responseStableAcceptSeconds)"

    # ---- 実ヘッドレス Edge 結合テスト
    $dom = Join-Path $WorkDir 't6_xreview'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $pages = @{
        'gen_false_pos.html' = '<html><head><meta charset="utf-8"></head><body><script>Object.defineProperty(document,"visibilityState",{get:function(){return "hidden";},configurable:true});</script><aside class="sidebar" aria-busy="true">loading</aside><div data-state="streaming" style="opacity:0;width:40px;height:20px">hidden</div><div data-testid="loading-message" style="width:0;height:0;overflow:hidden">zero</div><main><div data-testid="markdown-reply">[[ID:1]] Revenue OK<br>YAKULINGO_END:reqG1</div><button aria-label="送信"><span class="fai-SendButton__stopBackground"></span>→</button></main></body></html>'
        'gen_stuck_stable.html' = '<html><head><meta charset="utf-8"></head><body><main><div class="turn" aria-busy="true"><div data-testid="markdown-reply">[[ID:1]] Stable Reply<br>YAKULINGO_END:reqG2</div></div><button id="stp" aria-label="応答を停止"><span class="fai-SendButton__stopBackground"></span>■</button></main><script>window.__stpClicks=0;document.getElementById("stp").addEventListener("click",function(){window.__stpClicks++;});</script></body></html>'
        'notice_in_reply_status.html' = '<html><head><meta charset="utf-8"></head><body><div role="status">[[ID:1]] 予算の上限に達したため調整が必要です。</div><main><div data-testid="user-message"><div role="alert">エラーが発生しました</div></div><div data-testid="markdown-reply"><div role="status">[[ID:1]] 予算の上限に達したため調整が必要です。エラーが発生しました。</div><br>YAKULINGO_END:reqN1</div><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"><span class="ErrorBox">問題が発生しました</span></div></main></body></html>'
        'notice_completed_with_banner.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert">メッセージの利用上限に達しました。しばらくしてからお試しください。</div><main><div data-testid="markdown-reply">[[ID:1]] Completed OK<br>YAKULINGO_END:reqN2</div></main></body></html>'
        'notice_baseline.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert" id="oldErr">問題が発生しました。</div><main id="m"></main><script>setTimeout(function(){var d=document.createElement("div");d.setAttribute("data-testid","markdown-reply");d.innerHTML="[[ID:1]] After Baseline<br>YAKULINGO_END:reqN3";document.getElementById("m").appendChild(d);},350);</script></body></html>'
        'send_no_stop_click.html' = '<html><head><meta charset="utf-8"></head><body><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox">different text</div><button id="actBtn" aria-label="送信">→</button></main><script>window.__sendHits=0;window.__stopHits=0;var b=document.getElementById("actBtn");b.addEventListener("click",function(){if(b.getAttribute("aria-label")==="送信"){window.__sendHits++;b.setAttribute("aria-label","応答を停止");b.textContent="■";}else{window.__stopHits++;}});</script></body></html>'
        'focus_blocked_overlay.html' = '<html><head><meta charset="utf-8"></head><body><input id="other" type="text" value="KEEP_ME"><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:80px;">OLD</div></main><div id="overlay" style="position:fixed;inset:0;z-index:9999;background:rgba(0,0,0,0.1);">overlay</div><script>window.__overlayClicks=0;var ov=document.getElementById("overlay");ov.addEventListener("mousedown",function(){window.__overlayClicks++;});ov.addEventListener("click",function(){window.__overlayClicks++;});var other=document.getElementById("other");other.focus();var comp=document.getElementById("m365-chat-editor-target-element");comp.focus=function(){other.focus();};comp.addEventListener("focus",function(){other.focus();});</script></body></html>'
        'temp_chat_off_banner.html' = '<html><head><meta charset="utf-8"></head><body><nav><button aria-label="一時的なチャット" aria-pressed="false">一時的</button></nav><div role="note">一時的なチャットを使うと履歴が残りません</div><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></main></body></html>'
        'temp_chat_stuck.html' = '<html><head><meta charset="utf-8"></head><body><nav><button aria-label="一時的なチャット" aria-pressed="true" disabled>一時的</button></nav><main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></main></body></html>'
        'pre_limit_banner.html' = '<html><head><meta charset="utf-8"></head><body><script>window.__clicks=0;window.__inputs=0;window.__sendClicks=0;document.addEventListener("click",function(){window.__clicks++;},true);document.addEventListener("input",function(){window.__inputs++;},true);document.addEventListener("keydown",function(){window.__inputs++;},true);</script><nav><button aria-label="新規" onclick="var u=document.querySelector(''[data-testid=user-message]'');if(u){u.parentNode.removeChild(u);}">新規</button></nav><div role="alert">メッセージの利用上限に達しました。しばらく時間を空けてください。</div><main><div data-testid="user-message">前の質問</div><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:60px;"></div><button aria-label="送信" onclick="window.__sendClicks++;">→</button></main></body></html>'
        'pre_captcha.html' = '<html><head><meta charset="utf-8"></head><body><script>window.__clicks=0;window.__inputs=0;document.addEventListener("click",function(){window.__clicks++;},true);document.addEventListener("input",function(){window.__inputs++;},true);document.addEventListener("keydown",function(){window.__inputs++;},true);</script><nav><button aria-label="新規">新規</button></nav><iframe src="about:blank#captcha" style="width:240px;height:120px;"></iframe><main><div data-testid="user-message">前の質問</div><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:60px;"></div><button aria-label="送信">→</button></main></body></html>'
        'baseline_toast_reply_limit.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert">前の通信で問題が発生しました。</div><main><div data-content="ai-message"><div data-testid="markdown-reply">利用の上限に達しました。時間を空けてから再度お試しください。</div></div></main></body></html>'
        'baseline_toast_reply_error.html' = '<html><head><meta charset="utf-8"></head><body><div role="alert">前の通信で問題が発生しました。</div><main><div data-content="ai-message"><div data-testid="markdown-reply">申し訳ありません。エラーが発生しました。</div></div></main></body></html>'
        'hidden_zero_stop_second.html' = '<html><head><meta charset="utf-8"></head><body><script>Object.defineProperty(document,"visibilityState",{get:function(){return "hidden";},configurable:true});</script><main><button style="width:0;height:0;padding:0;border:0">ダミー1</button><button aria-label="応答を停止" style="width:0;height:0;padding:0;border:0">■</button></main></body></html>'
        'turn_alert_outside_body.html' = '<html><head><meta charset="utf-8"></head><body><main><div data-content="ai-message"><div data-testid="markdown-reply">[[ID:1]] 途中までの訳文です</div><div role="alert">問題が発生しました。もう一度お試しください。</div></div></main></body></html>'
        'incomplete_stopped.html' = '<html><head><meta charset="utf-8"></head><body><main><div data-content="ai-message"><div data-testid="markdown-reply">[[ID:1]] 終端マーカーなしで止まった本文</div></div></main></body></html>'
    }
    foreach ($k in $pages.Keys) { [IO.File]::WriteAllText((Join-Path $dom $k), $pages[$k], (New-Object Text.UTF8Encoding($false))) }

    $edge = Start-V92HeadlessEdge
    try {
        $url = { param($n) ([Uri](Join-Path $dom $n)).AbsoluteUri }

        # X92-01：3 秒を超える CDP 応答（遅延 127.0.0.1 HTTP への Page.navigate ＋ 3.6 秒 awaitPromise）とタイムアウト時のコード付き例外＋実 WS Proxy=$null
        $slowPort = Get-V92FreePort
        $slowListener = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, $slowPort)
        $slowListener.Start()
        $slowPs = [PowerShell]::Create()
        [void]$slowPs.AddScript({
            param($l)
            $clients = New-Object System.Collections.Generic.List[object]
            try {
                $dl = (Get-Date).AddSeconds(20)
                $served = $false
                while ((Get-Date) -lt $dl -and -not $served) {
                    while ($l.Pending()) {
                        $clients.Add($l.AcceptTcpClient())
                    }
                    for ($ci = $clients.Count - 1; $ci -ge 0; $ci--) {
                        $c = $clients[$ci]
                        if (-not $c.Connected) {
                            try { $c.Close() } catch {}
                            $clients.RemoveAt($ci)
                            continue
                        }
                        if ($c.Available -le 0) { continue }
                        $s = $c.GetStream(); $buf = New-Object byte[] 4096
                        $n = $s.Read($buf, 0, $buf.Length)
                        if ($n -le 0) {
                            try { $c.Close() } catch {}
                            $clients.RemoveAt($ci)
                            continue
                        }
                        $reqText = [Text.Encoding]::ASCII.GetString($buf, 0, $n)
                        if ($reqText -match '^GET\s+/favicon\.ico') {
                            $nf = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 404 Not Found`r`nContent-Length: 0`r`nConnection: close`r`n`r`n")
                            try { $s.Write($nf, 0, $nf.Length); $s.Flush() } catch {}
                            try { $c.Close() } catch {}
                            $clients.RemoveAt($ci)
                            continue
                        }
                        Start-Sleep -Milliseconds 3600
                        $body = '<html><head><meta charset="utf-8"></head><body><main id="slow">SLOW_NAV_OK</main></body></html>'
                        $bb = [Text.Encoding]::UTF8.GetBytes($body)
                        $hdr = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($bb.Length)`r`nConnection: close`r`n`r`n")
                        $s.Write($hdr, 0, $hdr.Length); $s.Write($bb, 0, $bb.Length); $s.Flush()
                        try { $c.Close() } catch {}
                        $clients.RemoveAt($ci)
                        $served = $true
                        break
                    }
                    if (-not $served) { Start-Sleep -Milliseconds 20 }
                }
            } finally {
                foreach ($c in $clients) { try { $c.Close() } catch {} }
                try { $l.Stop() } catch {}
            }
        }).AddArgument($slowListener)
        $slowHandle = $slowPs.BeginInvoke()
        $ws = [string]$edge.Ws
        $navSlowOk = $false; $navSlowVal = ''
        try {
            $null = Invoke-YakuCdpNavigate -WsUrl $ws -Url ("http://127.0.0.1:$slowPort/") -TimeoutSeconds 15
            $dlSlow = (Get-Date).AddSeconds(8)
            while ((Get-Date) -lt $dlSlow) {
                try { $navSlowVal = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.getElementById("slow") ? document.getElementById("slow").textContent : ""') } catch {}
                if ($navSlowVal -eq 'SLOW_NAV_OK') { $navSlowOk = $true; break }
                Start-Sleep -Milliseconds 150
            }
        } finally { try { $slowPs.EndInvoke($slowHandle) | Out-Null } catch {}; $slowPs.Dispose(); try { $slowListener.Stop() } catch {} }
        $eval4s = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression 'new Promise(function(r){ setTimeout(function(){ r("PROMISE_4S_OK"); }, 3600); })' -TimeoutSeconds 15)
        $toCode = ''
        try { $null = Invoke-YakuCdpEval -WsUrl $ws -Expression 'new Promise(function(r){ setTimeout(function(){ r("LATE"); }, 8000); })' -TimeoutSeconds 2 } catch { $toCode = Get-YakuErrorCode $_ }
        $wsProxyNull = $false
        $cws = Connect-YakuWebSocket -Url $ws -TimeoutSeconds 5
        try { $wsProxyNull = ($null -eq $cws.Options.Proxy) } finally { try { $cws.Dispose() } catch {} }
        Assert-V92 'T6' 'X92-01：3 秒超の Page.navigate・awaitPromise が Aborted せず完了し、タイムアウト時は ERR_COPILOT_UNREACHABLE・WS Proxy=$null' ($navSlowOk -and $eval4s -eq 'PROMISE_4S_OK' -and $toCode -eq 'ERR_COPILOT_UNREACHABLE' -and $wsProxyNull) "nav=$navSlowOk($navSlowVal) eval4s=$eval4s toCode=$toCode proxyNull=$wsProxyNull"

        # X92-02：待機中 stopBackground・外部 aria-busy・opacity:0・実寸 0 で誤検知しない／生成中固着でも安定 N 秒で受理
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'gen_false_pos.html')
        $rpFp = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $rawFp = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqG1' -Selectors $sel -TimeoutSeconds 10 -PollMs 150
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'gen_stuck_stable.html')
        $rpStuck = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $swSt = [Diagnostics.Stopwatch]::StartNew()
        $rawStuck = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqG2' -Selectors $sel -TimeoutSeconds 12 -StableAcceptSeconds 2 -PollMs 200
        $swSt.Stop()
        Assert-V92 'T6' 'X92-02：待機中 stopBackground・無関係 aria-busy・opacity:0・実寸 0 を生成中誤検知せず、生成中固着でも本文安定で受理' ((-not [bool]$rpFp.generating) -and $rawFp.Contains('Revenue OK') -and [bool]$rpStuck.generating -and $rawStuck.Contains('Stable Reply') -and $swSt.Elapsed.TotalSeconds -lt 8) "fpGen=$($rpFp.generating) stuckGen=$($rpStuck.generating) sec=$($swSt.Elapsed.TotalSeconds)"

        # X92-03：role=status/本文/入力欄内の「上限に達し」「エラーが発生しました」を誤検知しない・完了済みなら外部バナーより優先・送信前 baseline notice を無視
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_in_reply_status.html')
        $rpN1 = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $rawN1 = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqN1' -Selectors $sel -TimeoutSeconds 10 -PollMs 150
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_completed_with_banner.html')
        $rawN2 = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqN2' -Selectors $sel -TimeoutSeconds 10 -PollMs 150
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'notice_baseline.html')
        $rawN3 = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'reqN3' -Selectors $sel -TimeoutSeconds 10 -PollMs 150 -BaselineNotices @('error|問題が発生しました。')
        Assert-V92 'T6' 'X92-03：role=status・応答/ユーザー/入力欄内の異常語句を無視し、完了済み応答は外部バナーに優先・送信前既存 notice を無視' ([string]$rpN1.notice.kind -eq '' -and $rawN1.Contains('予算の上限に達したため') -and $rawN2.Contains('Completed OK') -and $rawN3.Contains('After Baseline')) "n1Kind=$($rpN1.notice.kind) n1Ok=$($rawN1.Contains('予算の上限')) n2Ok=$($rawN2.Contains('Completed OK')) n3Ok=$($rawN3.Contains('After Baseline'))"

        # X92-05（実 Edge）：入力欄不一致かつ送信→停止へ切替済みなら再試行せず停止ボタンを押さない
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'send_no_stop_click.html')
        $seSafe = Send-YakuCopilotPrompt -WsUrl $ws -Selectors $sel -VerifySend -ConfirmWaitMs 500 -ExpectedPrompt 'expected prompt'
        $stopHits = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__stopHits')
        $sendHits = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__sendHits')
        Assert-V92 'T6' 'X92-05：送信ボタンが停止へ変化・入力欄不一致時は再試行せず停止ボタンを誤クリックしない' (-not [bool]$seSafe.retried -and $sendHits -eq 1 -and $stopHits -eq 0) "ok=$($seSafe.ok) retried=$($seSafe.retried) send=$sendHits stop=$stopHits"

        # X92-06：フォーカス獲得不能＋オーバーレイ被覆時は座標クリック・消去キー・insertText を一切送らず失敗を返す
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'focus_blocked_overlay.html')
        $setBlocked = Set-YakuCopilotPrompt -WsUrl $ws -Prompt 'SHOULD_NOT_LEAK' -Selectors $sel
        $otherVal = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.getElementById("other").value')
        $ovClicks = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__overlayClicks')
        Assert-V92 'T6' 'X92-06：フォーカス未確立・オーバーレイ重畳時は座標クリック・消去キー・insertText を送らず失敗を返す' (-not $setBlocked -and $otherVal -eq 'KEEP_ME' -and $ovClicks -eq 0) "set=$setBlocked other=[$otherVal] ovClicks=$ovClicks"

        # X92-08：一時チャットトグル未押下なら説明バナーを無視／遷移後も ON のままなら専用メッセージで停止
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'temp_chat_off_banner.html')
        $stTcOff = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $frTcOff = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.fresh(true)' -Selectors $sel
        $stuckUrl = & $url 'temp_chat_stuck.html'
        $ws = Get-V92EdgePage -Edge $edge -Url $stuckUrl
        $selStuck = $sel | ConvertTo-Json -Depth 6 | ConvertFrom-Json
        $selStuck.entryUrl = $stuckUrl
        $tcErrMsg = ''; $tcErrCode = ''
        try { $null = Invoke-YakuCopilotFreshChat -WsUrl $ws -Selectors $selStuck -NavWaitSeconds 2 } catch { $tcErrCode = Get-YakuErrorCode $_; $tcErrMsg = $_.Exception.Message }
        Assert-V92 'T6' 'X92-08：未押下トグルがあれば説明バナーを無視して already_fresh／遷移後も一時チャット ON 維持時は専用メッセージ' ((-not [bool]$stTcOff.tempChatActive) -and [string]$frTcOff.action -eq 'already_fresh' -and $tcErrCode -eq 'ERR_COPILOT_UNREACHABLE' -and $tcErrMsg -match '一時的なチャット' -and $tcErrMsg -match 'オフ') "off=$($stTcOff.tempChatActive)/$($frTcOff.action) code=$tcErrCode msg=$tcErrMsg"

        # X92-09：DOM ライブラリキャッシュキーに JS 本体ハッシュを含み、旧 JS キャッシュを上書き更新する
        $libSrc = Get-YakuCopilotDomLibrary -Selectors $sel
        $mVer = [regex]::Match($libSrc, '"__v":"(v3:[0-9a-f]{16}:[0-9a-f]{16})"')
        $selHashOnly = if ($mVer.Success) { $mVer.Groups[1].Value.Split(':')[2] } else { '' }
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'temp_chat_off_banner.html')
        $null = Invoke-YakuCdpEval -WsUrl $ws -Expression ("window.__yakuDom={v:'v3:0000000000000000:" + $selHashOnly + "',state:function(){return {stale:true};}}; true")
        $stFreshLib = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $notStale = -not ($stFreshLib.PSObject.Properties.Name -contains 'stale') -and [bool]$stFreshLib.composer
        Assert-V92 'T6' 'X92-09：DOM ライブラリ __v に JS 本体ハッシュを含み、同一 selectors でも旧 JS キャッシュを無効化する' ($mVer.Success -and $notStale) "ver=$($mVer.Groups[1].Value) notStale=$notStale"

        # X92-10：TargetId 固定再接続は元タブ消失時に新タブを作らず即 ERR_COPILOT_UNREACHABLE で終了
        $beforeTabs = @(Get-YakuCdpTargets -Port $edge.Port | Where-Object { Test-YakuUserPageTarget -Target $_ }).Count
        $goneCode = ''; $goneDetail = ''
        try {
            $null = Wait-YakuCopilotReply -WsUrl 'ws://127.0.0.1:1/bad' -RequestId 'rT10' -Selectors $sel -TimeoutSeconds 10 -PollMs 100 -MaxEvalErrors 5 -Port $edge.Port -TargetId 'NONEXISTENT_TARGET_ID'
        } catch {
            $goneCode = Get-YakuErrorCode $_
            $goneDetail = [string]$_.Exception.Data['YakuDetail']
        }
        $afterTabs = @(Get-YakuCdpTargets -Port $edge.Port | Where-Object { Test-YakuUserPageTarget -Target $_ }).Count
        Assert-V92 'T6' 'X92-10：TargetId 指定時は元タブ消失を即 ERR_COPILOT_UNREACHABLE にし新規タブを作らない' ($goneCode -eq 'ERR_COPILOT_UNREACHABLE' -and $goneDetail -like 'target gone:*' -and $afterTabs -eq $beforeTabs) "code=$goneCode detail=$goneDetail tabs=$beforeTabs->$afterTabs"

        # R2-01/R2-06(a)＋R3-01：会話の外に上限バナー → 新しいチャットを開いた後（会話 0 件）の確認で、入力・送信せず ERR_COPILOT_LIMIT
        # （R3-01 の設計変更により、新規チャット確立前は上限を判定しない。「新規」クリック 1 回のみ許容）
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'pre_limit_banner.html')
        $preLimCode = ''
        $wsForTurn = $ws
        $selTurnLocal = $sel | ConvertTo-Json -Depth 6 | ConvertFrom-Json
        $selTurnLocal.entryUrl = (& $url 'temp_chat_off_banner.html')
        try {
            & {
                function Get-YakuSelectors { return $selTurnLocal }
                function Start-YakuCopilotEdge { param($Port, $Selectors) return $true }
                function Select-YakuCopilotTarget { param($Port, $Selectors) return [pscustomobject]@{ id = 'pre-lim'; webSocketDebuggerUrl = $wsForTurn; url = 'https://m365.cloud.microsoft/home' } }
                function Test-YakuCopilotUrl { param($Url, $Selectors) return $true }
                $null = Invoke-YakuCopilotTurn -Prompt 'DO_NOT_TYPE_LIMIT' -RequestId 'rPreLim' -TimeoutSeconds 10 -Port $edge.Port
            }
        } catch { $preLimCode = Get-YakuErrorCode $_ }
        $preLimClicks = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__clicks')
        $preLimSends = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__sendClicks')
        $preLimInputs = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__inputs')
        $preLimText = [string](Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readText()' -Selectors $sel)
        Assert-V92 'T6' 'R2-01/06(a)・R3-01(2)：新しいチャット確立後の空画面に上限バナー → 入力・送信 0 回で ERR_COPILOT_LIMIT（クリックは「新規」1 回のみ）' ($preLimCode -eq 'ERR_COPILOT_LIMIT' -and $preLimClicks -eq 1 -and $preLimSends -eq 0 -and $preLimInputs -eq 0 -and [string]::IsNullOrWhiteSpace($preLimText)) "code=$preLimCode clicks=$preLimClicks sends=$preLimSends inputs=$preLimInputs text=[$preLimText]"

        # R2-01/R2-06(b)：CAPTCHA が送信前から見えている → クリック/入力 0 回で ERR_COPILOT_CAPTCHA
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'pre_captcha.html')
        $preCapCode = ''
        $wsForTurn = $ws
        try {
            & {
                function Start-YakuCopilotEdge { param($Port, $Selectors) return $true }
                function Select-YakuCopilotTarget { param($Port, $Selectors) return [pscustomobject]@{ id = 'pre-cap'; webSocketDebuggerUrl = $wsForTurn; url = 'https://m365.cloud.microsoft/home' } }
                function Test-YakuCopilotUrl { param($Url, $Selectors) return $true }
                $null = Invoke-YakuCopilotTurn -Prompt 'DO_NOT_TYPE_CAPTCHA' -RequestId 'rPreCap' -TimeoutSeconds 10 -Port $edge.Port
            }
        } catch { $preCapCode = Get-YakuErrorCode $_ }
        $preCapClicks = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__clicks')
        $preCapInputs = [int](Invoke-YakuCdpEval -WsUrl $ws -Expression 'window.__inputs')
        $preCapText = [string](Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readText()' -Selectors $sel)
        Assert-V92 'T6' 'R2-01/06(b)：送信前から CAPTCHA が見えているときはクリック/入力 0 回で即 ERR_COPILOT_CAPTCHA' ($preCapCode -eq 'ERR_COPILOT_CAPTCHA' -and $preCapClicks -eq 0 -and $preCapInputs -eq 0 -and [string]::IsNullOrWhiteSpace($preCapText)) "code=$preCapCode clicks=$preCapClicks inputs=$preCapInputs text=[$preCapText]"

        # R2-01/R2-06(c)：基準に無関係なエラートーストがある状態で応答本文が上限/エラー文言 → 5 秒以内に LIMIT/ERROR
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'baseline_toast_reply_limit.html')
        $swBlLim = [Diagnostics.Stopwatch]::StartNew()
        $blLimCode = ''
        try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'rBlLim' -Selectors $sel -TimeoutSeconds 12 -PollMs 150 -BaselineNotices @('error|前の通信で問題が発生しました。') } catch { $blLimCode = Get-YakuErrorCode $_ }
        $swBlLim.Stop()
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'baseline_toast_reply_error.html')
        $swBlErr = [Diagnostics.Stopwatch]::StartNew()
        $blErrCode = ''
        try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'rBlErr' -Selectors $sel -TimeoutSeconds 12 -PollMs 150 -BaselineNotices @('error|前の通信で問題が発生しました。') } catch { $blErrCode = Get-YakuErrorCode $_ }
        $swBlErr.Stop()
        Assert-V92 'T6' 'R2-01/06(c)：基準トースト残存時でも応答本文の上限/エラー文言を 5 秒以内に ERR_COPILOT_LIMIT/ERROR で検知' ($blLimCode -eq 'ERR_COPILOT_LIMIT' -and $swBlLim.Elapsed.TotalSeconds -lt 5 -and $blErrCode -eq 'ERR_COPILOT_ERROR' -and $swBlErr.Elapsed.TotalSeconds -lt 5) "lim=$blLimCode($([Math]::Round($swBlLim.Elapsed.TotalSeconds,2))s) err=$blErrCode($([Math]::Round($swBlErr.Elapsed.TotalSeconds,2))s)"

        # R2-03/R2-06(d)：visibilityState=hidden・実寸 0・停止ボタンが 2 番目以降でも stopBtn を検出
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'hidden_zero_stop_second.html')
        $stHid = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $rpHid = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        Assert-V92 'T6' 'R2-03/06(d)：visibilityState=hidden・実寸 0・2 番目以降の停止ボタンでも stop/generating を検出' ([bool]$stHid.stop -and [bool]$stHid.generating -and [bool]$rpHid.stop -and [bool]$rpHid.generating) "stStop=$($stHid.stop) stGen=$($stHid.generating) rpStop=$($rpHid.stop) rpGen=$($rpHid.generating)"

        # R2-06(e)：同一ソケットでタイムアウト後に続けて要求を出しても応答を取り違えない
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'temp_chat_off_banner.html')
        $reuseWs = Connect-YakuWebSocket -Url $ws -TimeoutSeconds 5
        $r1Code = ''; $r2Val = ''; $r3Val = ''
        try {
            try { $null = Invoke-YakuCdpEvalOnSocket -WebSocket $reuseWs -Expression 'new Promise(function(r){ setTimeout(function(){ r("STALE_FIRST"); }, 1400); })' -TimeoutSeconds 1 } catch { $r1Code = Get-YakuErrorCode $_ }
            Start-Sleep -Milliseconds 1600
            $r2Val = [string](Invoke-YakuCdpEvalOnSocket -WebSocket $reuseWs -Expression '"FRESH_SECOND"' -TimeoutSeconds 5)
            $r3Val = [string](Invoke-YakuCdpEvalOnSocket -WebSocket $reuseWs -Expression '"THIRD_OK"' -TimeoutSeconds 5)
        } finally { try { $reuseWs.Dispose() } catch {} }
        Assert-V92 'T6' 'R2-06(e)：同一ソケットでタイムアウト後に続けて要求を出しても遅延応答を取り違えない' ($r1Code -eq 'ERR_COPILOT_UNREACHABLE' -and $r2Val -eq 'FRESH_SECOND' -and $r3Val -eq 'THIRD_OK') "r1=$r1Code r2=[$r2Val] r3=[$r3Val]"

        # R2-02/R2-06(f)：ターン内・本文外の role=alert を検知＆終端マーカー無し途中停止を早期打ち切り
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'turn_alert_outside_body.html')
        $rpTurnAlert = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $swTa = [Diagnostics.Stopwatch]::StartNew()
        $taCode = ''
        try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'rTa1' -Selectors $sel -TimeoutSeconds 12 -PollMs 150 } catch { $taCode = Get-YakuErrorCode $_ }
        $swTa.Stop()
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'incomplete_stopped.html')
        $swInc = [Diagnostics.Stopwatch]::StartNew()
        $incCode = ''; $incDetail = ''
        try { $null = Wait-YakuCopilotReply -WsUrl $ws -RequestId 'rInc1' -Selectors $sel -TimeoutSeconds 12 -IncompleteStopSeconds 2 -PollMs 150 } catch { $incCode = Get-YakuErrorCode $_; $incDetail = [string]$_.Exception.Data['YakuDetail'] }
        $swInc.Stop()
        Assert-V92 'T6' 'R2-02/06(f)：ターン内・本文外の role=alert を検知し、終端マーカー無し途中停止を設定秒で早期打ち切り' ([string]$rpTurnAlert.notice.kind -eq 'error' -and $taCode -eq 'ERR_COPILOT_ERROR' -and $swTa.Elapsed.TotalSeconds -lt 5 -and $incCode -eq 'ERR_COPILOT_UNREACHABLE' -and $incDetail -eq 'incomplete_output_stopped' -and $swInc.Elapsed.TotalSeconds -lt 6) "taKind=$($rpTurnAlert.notice.kind) taCode=$taCode incCode=$incCode detail=$incDetail incSec=$([Math]::Round($swInc.Elapsed.TotalSeconds,2))"
    } finally { Stop-V92HeadlessEdge $edge }
    Invoke-V92T6Round3
}

function Invoke-V92T6Round3 {
    Write-Host 'T6+ R3 回帰：送信前ゲートの順序・上限の正規表現・推論パネル除外（R3-01/03/06）' -ForegroundColor Cyan
    $sel = Get-YakuSelectors

    # ---- B：上限の正規表現は「達した」意味だけに一致し、selectors.json と JS 既定値（旧 selectors.json 互換）を揃える
    $libSrc = Get-YakuCopilotDomLibrary -Selectors $sel
    $mDef = [regex]::Match($libSrc, 'limitNoticeRegex:"([^"]+)"')
    $defRe = if ($mDef.Success) { $mDef.Groups[1].Value } else { '' }
    $jsonRe = [string]$sel.limitNoticeRegex
    $hitTexts = @('メッセージの利用上限に達しました。', '本日のチャットの上限に達しています。', '週次の上限に達しました', "You've reached your daily limit.", 'Usage limit reached.', 'Message limit exceeded.', 'You have exceeded your weekly quota.', 'Too many requests')
    $missTexts = @('週次の上限に近づいています', 'メッセージの上限に近づいています。残り 5 件です', 'もうすぐ上限に達しそうです', '利用の上限について', 'You are approaching your weekly limit', "You've almost reached your limit", 'usage cap: 5 remaining', '残り 3 件')
    $netBad = @()
    foreach ($t in $hitTexts) { if (-not [regex]::IsMatch($t, $jsonRe, [Text.RegularExpressions.RegexOptions]::IgnoreCase)) { $netBad += "miss:$t" } }
    foreach ($t in $missTexts) { if ([regex]::IsMatch($t, $jsonRe, [Text.RegularExpressions.RegexOptions]::IgnoreCase)) { $netBad += "hit:$t" } }
    Assert-V92 'T6' 'R3-B：上限の正規表現は「達した」文言だけに一致し「近づいています」「残り N 件」「approaching」等の警告に一致しない（JS 既定値と selectors.json が同一）' ($mDef.Success -and $defRe -eq $jsonRe -and $netBad.Count -eq 0) ("same=$($defRe -eq $jsonRe) bad=" + ($netBad -join ' / '))

    # ---- R3-06：settings.default.json に incompleteStopTimeoutSeconds を明示
    $defCfg = [IO.File]::ReadAllText((Join-Path $AppRoot 'config\settings.default.json')) | ConvertFrom-Json
    Assert-V92 'T6' 'R3-06：settings.default.json に incompleteStopTimeoutSeconds=45 を保持' ([int]$defCfg.incompleteStopTimeoutSeconds -eq 45) "value=$($defCfg.incompleteStopTimeoutSeconds)"

    # ---- 実ヘッドレス Edge：Invoke-YakuCopilotTurn を通しで実行するモック Copilot 画面
    $dom = Join-Path $WorkDir 't6_round3'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $mkJobPage = {
        param([string]$Banner, [string]$OldConv, [string]$Panel)
        $panelJson = ConvertTo-Json -InputObject ([string]$Panel) -Compress
        return ('<html><head><meta charset="utf-8"></head><body><script>window.__clicks=0;window.__inputs=0;window.__newClicks=0;window.__sendClicks=0;window.__navMarker=1;document.addEventListener("click",function(){window.__clicks++;},true);document.addEventListener("input",function(){window.__inputs++;},true);document.addEventListener("keydown",function(){window.__inputs++;},true);</script>' +
            '<nav><button id="nb" aria-label="新規">新規</button></nav>' + $Banner +
            '<main id="conv">' + $OldConv + '</main>' +
            '<textarea id="m365-chat-editor-target-element" placeholder="メッセージ" style="width:400px;height:60px"></textarea><button id="sb" aria-label="送信">→</button>' +
            '<script>var PANEL=' + $panelJson + ';' +
            'document.getElementById("nb").addEventListener("click",function(){window.__newClicks++;document.getElementById("conv").innerHTML="";});' +
            'document.getElementById("sb").addEventListener("click",function(){window.__sendClicks++;var ta=document.getElementById("m365-chat-editor-target-element");var p=ta.value;ta.value="";' +
            'var m=/REQ=([A-Za-z0-9]+)/.exec(p);var rid=m?m[1]:"none";var conv=document.getElementById("conv");' +
            'var u=document.createElement("div");u.setAttribute("data-testid","user-message");u.textContent=p;conv.appendChild(u);' +
            'var a=document.createElement("div");a.setAttribute("data-content","ai-message");if(PANEL){a.innerHTML=PANEL+''<div data-testid="markdown-reply">[[ID:1]] 途中まで</div>'';}conv.appendChild(a);' +
            'setTimeout(function(){var b=a.querySelector("[data-testid=markdown-reply]");if(!b){b=document.createElement("div");b.setAttribute("data-testid","markdown-reply");a.appendChild(b);}b.innerHTML="[[ID:1]] OK "+rid+"<br>YAKULINGO_END:"+rid;},(PANEL?2600:700));});' +
            '</script></body></html>')
    }
    $staleConv = '<div data-testid="user-message">前の質問</div><div data-content="ai-message"><div data-testid="markdown-reply">前の回答です</div><div role="alert">メッセージの利用上限に達しました。しばらくしてからお試しください。</div><div role="status">セキュリティ確認が完了しました</div></div>'
    $plainConv = '<div data-testid="user-message">前の質問</div><div data-content="ai-message"><div data-testid="markdown-reply">前の回答です</div></div>'
    $limitBanner = '<div role="alert">メッセージの利用上限に達しました。しばらくしてからお試しください。</div>'
    $warnBanner = '<div role="alert" class="UsageBanner">週次の上限に近づいています。残り 5 件です。</div><div role="status" data-testid="usage-banner">You are approaching your weekly limit. You&#39;ve almost reached your limit.</div>'
    $captchaModal = '<div role="dialog" aria-modal="true">セキュリティ確認：人間であることを確認してください。<button>確認する</button></div>'
    $panelQuote = '<div id="cot-7-activity-panel" role="status">「メッセージの利用上限に達しました」を英訳しています。<div role="alert">セキュリティ確認が必要です</div><span aria-live="assertive">You have reached your daily limit</span></div>'
    $pages = @{
        'r3_stale_limit_in_turn.html' = (& $mkJobPage '' $staleConv '')
        'r3_empty_limit.html' = (& $mkJobPage $limitBanner '' '')
        'r3_warning_banner.html' = (& $mkJobPage $warnBanner $plainConv '')
        'r3_panel_quote.html' = (& $mkJobPage '' $plainConv $panelQuote)
        'r3_pre_captcha_modal.html' = (& $mkJobPage $captchaModal $plainConv '')
        'r3_panel_static.html' = '<html><head><meta charset="utf-8"></head><body><main><div data-content="ai-message"><div id="cot-3-activity-panel" role="status">「メッセージの利用上限に達しました」を英訳する。セキュリティ確認の語も含む</div></div></main><div data-testid="chain-of-thought-x" role="status">上限に達しました を訳す（captcha）</div><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></body></html>'
        'r3_blank.html' = '<html><head><meta charset="utf-8"></head><body><main></main><div id="m365-chat-editor-target-element" contenteditable="true" role="textbox"></div></body></html>'
    }
    foreach ($k in $pages.Keys) { [IO.File]::WriteAllText((Join-Path $dom $k), $pages[$k], (New-Object Text.UTF8Encoding($false))) }

    $edge = Start-V92HeadlessEdge
    try {
        $url = { param($n) ([Uri](Join-Path $dom $n)).AbsoluteUri }
        # 新しいチャットを開けなかった場合の遷移先もローカルの空ページにして、実 Copilot へ接続しない。
        $selLocal = $sel | ConvertTo-Json -Depth 6 | ConvertFrom-Json
        $selLocal.entryUrl = (& $url 'r3_blank.html')
        $runTurn = {
            param([string]$TurnWs, [string]$Prompt, [string]$Rid)
            $wsForTurn = $TurnWs
            & {
                function Get-YakuSelectors { return $selLocal }
                function Start-YakuCopilotEdge { param($Port, $Selectors) return $true }
                function Select-YakuCopilotTarget { param($Port, $Selectors) return [pscustomobject]@{ id = 'r3-turn'; webSocketDebuggerUrl = $wsForTurn; url = 'https://m365.cloud.microsoft/chat/' } }
                function Test-YakuCopilotUrl { param($Url, $Selectors) return $true }
                Invoke-YakuCopilotTurn -Prompt $Prompt -RequestId $Rid -TimeoutSeconds 20 -Port $edge.Port -NoStartSeconds 10
            }
        }
        $runSafe = {
            param([string]$TurnWs, [string]$Prompt, [string]$Rid)
            $o = [pscustomobject]@{ Text = ''; Code = ''; Msg = '' }
            try { $o.Text = ((& $runTurn $TurnWs $Prompt $Rid) | ForEach-Object { [string]$_ }) -join "`n" } catch { $o.Code = Get-YakuErrorCode $_; $o.Msg = $_.Exception.Message }
            return $o
        }
        $evalInt = { param([string]$W, [string]$Expr) return [int](Invoke-YakuCdpEval -WsUrl $W -Expression $Expr) }

        # (1) R3-01：前の会話の吹き出し内に上限通知が残っていても停止せず、新しいチャットを開いて翻訳が完了する（連続 2 ジョブ）
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'r3_stale_limit_in_turn.html')
        $stStale = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.state()' -Selectors $sel
        $staleNotices = @($stStale.notices | Where-Object { $null -ne $_ }).Count
        $j1 = & $runSafe $ws 'Translate this. REQ=rR3a' 'rR3a'
        # ジョブ 1 の吹き出しに上限通知（本文の外）が残った状態を再現してからジョブ 2 を流す
        $null = Invoke-YakuCdpEval -WsUrl $ws -Expression '(function(){var as=document.querySelectorAll("[data-content=ai-message]");var a=as[as.length-1];var d=document.createElement("div");d.setAttribute("role","alert");d.textContent="メッセージの利用上限に達しました。しばらくしてからお試しください。";a.appendChild(d);return as.length;})()'
        $j2 = & $runSafe $ws 'Translate this. REQ=rR3b' 'rR3b'
        $s1New = & $evalInt $ws 'window.__newClicks'
        $s1Send = & $evalInt $ws 'window.__sendClicks'
        Assert-V92 'T6' 'R3-01(1)：前の会話の吹き出し内に上限通知が残っていても停止せず新しいチャットを開き、連続 2 ジョブとも翻訳が完了する' ($staleNotices -eq 0 -and $j1.Text.Contains('YAKULINGO_END:rR3a') -and $j2.Text.Contains('YAKULINGO_END:rR3b') -and $s1New -eq 2 -and $s1Send -eq 2) "stateNotices=$staleNotices j1=[$($j1.Code) $($j1.Msg)] j2=[$($j2.Code) $($j2.Msg)] new=$s1New send=$s1Send"

        # (2) R3-01：新しいチャット確立後の空画面（会話 0 件）に本物の上限バナー → 入力・送信 0 回で ERR_COPILOT_LIMIT
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'r3_empty_limit.html')
        $j3 = & $runSafe $ws 'Translate this. REQ=rR3c' 'rR3c'
        $s2Clicks = & $evalInt $ws 'window.__clicks'
        $s2Inputs = & $evalInt $ws 'window.__inputs'
        $s2Send = & $evalInt $ws 'window.__sendClicks'
        $s2Val = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression 'document.getElementById("m365-chat-editor-target-element").value')
        Assert-V92 'T6' 'R3-01(2)：会話 0 件の画面に上限バナー → クリック・入力・送信 0 回で ERR_COPILOT_LIMIT' ($j3.Code -eq 'ERR_COPILOT_LIMIT' -and $s2Clicks -eq 0 -and $s2Inputs -eq 0 -and $s2Send -eq 0 -and [string]::IsNullOrEmpty($s2Val)) "code=$($j3.Code) clicks=$s2Clicks inputs=$s2Inputs send=$s2Send val=[$s2Val]"

        # (3) R3-B：「週次の上限に近づいています」等の常設警告バナーがあっても翻訳が完了する
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'r3_warning_banner.html')
        $j4 = & $runSafe $ws 'Translate this. REQ=rR3d' 'rR3d'
        Assert-V92 'T6' 'R3-B(3)：「週次の上限に近づいています」「approaching your weekly limit」等の常設警告バナーがあっても翻訳が完了する' ($j4.Text.Contains('YAKULINGO_END:rR3d') -and [string]::IsNullOrEmpty($j4.Code)) "code=$($j4.Code) msg=$($j4.Msg)"

        # (4) R3-03：推論パネル内に「上限に達しました」「セキュリティ確認」の引用があっても誤停止しない
        #     （モックはパネル＋途中本文（終端マーカー無し）の状態を約 2.6 秒続けてから完成本文を出すので、待機中のポーリングがその画面を必ず評価する）
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'r3_panel_static.html')
        $rpPanel = Invoke-YakuCopilotDom -WsUrl $ws -Call 'L.readReply()' -Selectors $sel
        $panelNotices = @($rpPanel.notices | Where-Object { $null -ne $_ }).Count
        $ws = Get-V92EdgePage -Edge $edge -Url (& $url 'r3_panel_quote.html')
        $j5 = & $runSafe $ws 'Translate this. REQ=rR3e' 'rR3e'
        Assert-V92 'T6' 'R3-03(4)：推論パネル内の「上限に達しました」「セキュリティ確認」引用（role=status/alert/aria-live）で誤停止せず翻訳が完了する' ($panelNotices -eq 0 -and $j5.Text.Contains('YAKULINGO_END:rR3e') -and [string]::IsNullOrEmpty($j5.Code)) "panelNotices=$panelNotices code=$($j5.Code) msg=$($j5.Msg)"

        # (5) R3-01：新しいチャット確立前に CAPTCHA モーダル → クリック・遷移・入力 0 回で ERR_COPILOT_CAPTCHA
        $capUrl = & $url 'r3_pre_captcha_modal.html'
        $ws = Get-V92EdgePage -Edge $edge -Url $capUrl
        $j6 = & $runSafe $ws 'Translate this. REQ=rR3f' 'rR3f'
        $s5Clicks = & $evalInt $ws 'window.__clicks'
        $s5Inputs = & $evalInt $ws 'window.__inputs'
        $s5Nav = & $evalInt $ws '(window.__navMarker===1&&document.querySelectorAll("[data-testid=user-message]").length===1)?1:0'
        $s5Href = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression 'location.href')
        Assert-V92 'T6' 'R3-01(5)：新しいチャット確立前の CAPTCHA モーダル → クリック・遷移・入力 0 回で ERR_COPILOT_CAPTCHA' ($j6.Code -eq 'ERR_COPILOT_CAPTCHA' -and $s5Clicks -eq 0 -and $s5Inputs -eq 0 -and $s5Nav -eq 1 -and $s5Href -eq $capUrl) "code=$($j6.Code) clicks=$s5Clicks inputs=$s5Inputs same=$s5Nav href=$s5Href"

        # R3-B（JS 実行系）：既定値の正規表現を Edge 上でも評価し、.NET と同じ一致結果になる
        $jsBad = [string](Invoke-YakuCdpEval -WsUrl $ws -Expression ('(function(){var re=new RegExp(' + (ConvertTo-Json -InputObject $defRe -Compress) + ',"i");var h=' + (ConvertTo-Json -InputObject $hitTexts -Compress) + ';var m=' + (ConvertTo-Json -InputObject $missTexts -Compress) + ';var bad=[];h.forEach(function(t){if(!re.test(t))bad.push("miss:"+t);});m.forEach(function(t){if(re.test(t))bad.push("hit:"+t);});return JSON.stringify(bad);})()'))
        Assert-V92 'T6' 'R3-B（JS）：Edge 上の JS 正規表現でも「達した」文言のみ一致し警告文に一致しない' ($jsBad -eq '[]') "bad=$jsBad"
    } finally { Stop-V92HeadlessEdge $edge }
}

# ======================================================================== T7（画面：www があれば）
function Invoke-V92T7 {
    Write-Host 'T7 視覚レンダリング・CLS 検査' -ForegroundColor Cyan
    $index = Join-Path $AppRoot 'www\index.html'
    if (-not (Test-Path -LiteralPath $index)) { Skip-V92 'T7' 'app\www\index.html がまだ無いため（UI スライス B 未結合）'; return }
    $html = [IO.File]::ReadAllText($index)
    Assert-V92 'T7' 'index.html に /*__YAKU_BOOT_INJECT__*/ 同期注入枠がある' ($html.Contains('/*__YAKU_BOOT_INJECT__*/'))
    $saveWww = $env:YAKULINGO_WWW_ROOT; $env:YAKULINGO_WWW_ROOT = ''
    $port = Get-V92FreePort
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = 'powershell.exe'; $psi.Arguments = ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -NoBrowser -UseMockTranslator -Port {1}' -f (Join-Path $AppRoot 'Start-YakuLingo.ps1'), $port)
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables['YAKULINGO_DATA_DIR'] = (Join-Path $WorkDir 't7_data')
    $proc = [Diagnostics.Process]::Start($psi)
    $edge = $null
    try {
        $dl = (Get-Date).AddSeconds(60); while ((Get-Date) -lt $dl) { try { if ((Invoke-V92Raw -Port $port -Path '/api/instance' -TimeoutMs 2000).Status -eq 200) { break } } catch {}; Start-Sleep -Milliseconds 300 }
        $edge = Start-V92HeadlessEdge
        foreach ($size in @(@(1120, 760), @(880, 600))) {
            $ws = [string]$edge.Ws
            $null = Invoke-YakuCdp -WsUrl $ws -Method 'Emulation.setDeviceMetricsOverride' -Params @{ width = $size[0]; height = $size[1]; deviceScaleFactor = 1; mobile = $false }
            $null = Invoke-YakuCdp -WsUrl $ws -Method 'Page.addScriptToEvaluateOnNewDocument' -Params @{ source = 'window.__cls=0;try{new PerformanceObserver(function(l){l.getEntries().forEach(function(e){if(!e.hadRecentInput)window.__cls+=e.value;});}).observe({type:"layout-shift",buffered:true});}catch(e){}' }
            $null = Invoke-YakuCdp -WsUrl $ws -Method 'Page.navigate' -Params @{ url = "http://127.0.0.1:$port/" }
            Start-Sleep -Seconds 4
            $m = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify({cls:window.__cls,sw:document.documentElement.scrollWidth,cw:document.documentElement.clientWidth,text:document.body.innerText})' | ConvertFrom-Json
            Assert-V92 'T7' ("{0}x{1}：CLS = 0.0000" -f $size[0], $size[1]) ([double]$m.cls -lt 0.00005) ("cls=" + $m.cls)
            Assert-V92 'T7' ("{0}x{1}：横スクロールはみ出しゼロ" -f $size[0], $size[1]) ([int]$m.sw -le [int]$m.cw) "sw=$($m.sw) cw=$($m.cw)"
            $terms = [regex]::Matches([string]$m.text, 'TSV|OpenXML|CDP|Pass ?2|⟦#|SHA-256') | ForEach-Object { $_.Value }
            Assert-V92 'T7' ("{0}x{1}：画面文言に内部技術用語の露出ゼロ" -f $size[0], $size[1]) (@($terms).Count -eq 0) (@($terms) -join ',')
        }
    } finally {
        if ($null -ne $edge) { Stop-V92HeadlessEdge $edge }
        try { if (-not $proc.HasExited) { $proc.Kill() } } catch {}
        $env:YAKULINGO_WWW_ROOT = $saveWww
    }
}

# ======================================================================== T8
function Invoke-V92T8 {
    Write-Host 'T8 一発配布ビルド・bootstrap.ps1 実演・機密ドメイン検査' -ForegroundColor Cyan
    $t8 = Join-Path $WorkDir 't8'; New-Item -ItemType Directory -Path $t8 -Force | Out-Null
    $repo = Join-Path $t8 'repo'; New-Item -ItemType Directory -Path $repo -Force | Out-Null
    $robo = Start-Process -FilePath 'robocopy.exe' -ArgumentList @("`"$VersionRoot`"", "`"$(Join-Path $repo 'V92.00')`"", '/E', '/NFL', '/NDL', '/NJH', '/NJS', '/NP', '/XF', 'manifest.json') -Wait -PassThru -WindowStyle Hidden
    foreach ($n in @('bootstrap.ps1', 'New-YakuUploadFolder.ps1', 'YakuLingo起動.cmd', 'YakuLingo起動.vbs', '共有フォルダ配置手順.md')) { $p = Join-Path $RepoRoot $n; if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination (Join-Path $repo $n) } }
    [IO.File]::WriteAllText((Join-Path $repo 'current.txt'), "V92.00`r`n", (New-Object Text.UTF8Encoding($true)))
    $zip = Join-Path $t8 'V92.00.zip'
    $pkg = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'V92.00\app\tools\New-YakuPackage.ps1') -SourceRoot (Join-Path $repo 'V92.00') -BuildId 'V92.00' -OutputPath $zip 2>&1
    Assert-V92 'T8' 'New-YakuPackage.ps1 → Test-YakuPackage.ps1（BOM・ASCII・SHA-256・未記載 0・機密ドメイン 0）が PASS' (($pkg -join "`n") -match 'PASS: build=V92\.00') (($pkg | Select-Object -Last 2) -join ' ')
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
    $uploadTemp = [IO.Path]::GetFullPath((Join-Path $tempRoot ('verify-run-' + [guid]::NewGuid().ToString('N'))))
    if ([IO.Path]::GetDirectoryName($uploadTemp) -ne $tempRoot.TrimEnd('\','/')) {
        throw 'T8 verification output must be under TEMP.'
    }
    try {
        $upload = Join-Path $uploadTemp 'upload'
        $up = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'New-YakuUploadFolder.ps1') -SourceRoot $repo -Destination $upload -Versions 'V92.00' -SkipEvidenceGate 2>&1
        $manifest = Join-Path $upload 'V92.00\manifest.json'
        Assert-V92 'T8' 'New-YakuUploadFolder.ps1がアップロード用フォルダと manifest.json を生成' ((Test-Path $manifest) -and (Test-Path (Join-Path $upload 'current.txt'))) (($up | Select-Object -Last 3) -join ' ')
        $local = Join-Path $t8 'local'
        $bs = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $upload 'bootstrap.ps1') -SharedRoot $upload -LocalRoot $local -NoLaunch 2>&1
        $installed = @(Get-ChildItem -LiteralPath (Join-Path $local 'versions') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'V92.00-*' })
        $marker = if ($installed.Count -gt 0) { Read-YakuJsonFile -Path (Join-Path $installed[0].FullName '.installed') } else { $null }
        Assert-V92 'T8' 'bootstrap.ps1 -NoLaunch（無改修）が manifest 全件 SHA-256 検証を通過してローカル導入' ($installed.Count -eq 1 -and $null -ne $marker -and [string]$marker.build_id -eq 'V92.00' -and (Test-Path (Join-Path $installed[0].FullName 'app\Start-YakuLingo.ps1'))) (($bs | Select-Object -Last 3) -join ' ')
        $m = Read-YakuJsonFile -Path $manifest
        $listed = @{}; foreach ($x in @($m.files)) { $listed[[string]$x.path] = $true }
        $base = (Resolve-Path (Join-Path $upload 'V92.00')).Path
        $unlisted = @(Get-ChildItem -LiteralPath $base -Recurse -File | ForEach-Object { $_.FullName.Substring($base.Length + 1).Replace('\', '/') } | Where-Object { $_ -ne 'manifest.json' -and -not $listed.ContainsKey($_) })
        Assert-V92 'T8' 'manifest.json 未記載ファイル 0 件・build_id=V92.00' ($unlisted.Count -eq 0 -and [string]$m.build_id -eq 'V92.00') ($unlisted -join ', ')
        $leaks = @(Get-ChildItem -LiteralPath $base -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.json', '.txt', '.cs', '.cmd', '.vbs', '.html', '.js', '.css', '.csv', '.tsv' -and $_.Name -notin @('Invoke-V92Tests.ps1', 'Test-YakuPackage.ps1') } | Where-Object { [IO.File]::ReadAllText($_.FullName) -match '(?i)[a-z0-9-]+\.sharepoint\.com|client_secret|AccountKey=|password\s*[:=]\s*[''"][^''"]{4,}|C:\\Users\\[A-Za-z0-9._-]+\\' })
        Assert-V92 'T8' '実テナント URL（*.sharepoint.com 等）・認証情報・個人フォルダ（C:\Users\<名前>\）の直書き 0 件' ($leaks.Count -eq 0) (($leaks | ForEach-Object { $_.Name }) -join ', ')
    } finally {
        if (Test-Path -LiteralPath $uploadTemp) {
            Remove-Item -LiteralPath $uploadTemp -Recurse -Force
        }
    }
}

# ======================================================================== ゲート③（Carbon high 監査）回帰テスト
# 各 Invoke-V92Tn の直後に Invoke-V92TnGate3 があれば実行する（main ループ参照）。

function Import-V92LauncherFunctions {
    # Start-YakuLingo.ps1 の関数定義だけを取り出して読み込む（本体の起動処理は実行しない）。
    param([string[]]$Names)
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $AppRoot 'Start-YakuLingo.ps1'), [ref]$tokens, [ref]$errors)
    $defs = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) | Where-Object { $Names -contains $_.Name })
    return (($defs | ForEach-Object { $_.Extent.Text }) -join "`n")
}

function Start-V92FakeLegacyServer {
    # V91.60 相当の偽サーバー：POST /api/shutdown に $ApiStatus を返し、それ以外は 200。受信した要求ヘッダーを記録する。
    param([int]$Port, [string]$ApiStatus = '404 Not Found', [int]$MaxConnections = 2, [int]$TimeoutSec = 8)
    $rec = [hashtable]::Synchronized(@{ Requests = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList)) })
    $ps = [PowerShell]::Create()
    [void]$ps.AddScript({
        param($port, $apiStatus, $max, $timeoutSec, $rec)
        $l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, $port); $l.Start()
        try {
            $dl = (Get-Date).AddSeconds($timeoutSec); $k = 0
            while ($k -lt $max -and (Get-Date) -lt $dl) {
                if (-not $l.Pending()) { Start-Sleep -Milliseconds 20; continue }
                $c = $l.AcceptTcpClient(); $k++
                try {
                    $c.ReceiveTimeout = 3000
                    $s = $c.GetStream(); $buf = New-Object byte[] 8192; $acc = ''
                    while ($acc.IndexOf("`r`n`r`n") -lt 0) { $n = $s.Read($buf, 0, $buf.Length); if ($n -le 0) { break }; $acc += [Text.Encoding]::ASCII.GetString($buf, 0, $n) }
                    $head = $acc; $i = $acc.IndexOf("`r`n`r`n"); if ($i -ge 0) { $head = $acc.Substring(0, $i) }
                    $len = 0; $mm = [regex]::Match($head, '(?im)^Content-Length:\s*(\d+)'); if ($mm.Success) { $len = [int]$mm.Groups[1].Value }
                    $have = if ($i -ge 0) { $acc.Length - ($i + 4) } else { 0 }
                    while ($have -lt $len) { $n = $s.Read($buf, 0, $buf.Length); if ($n -le 0) { break }; $have += $n }
                    [void]$rec.Requests.Add($head)
                    $first = ($head -split "`r`n")[0]
                    $status = if ($first -like 'POST /api/shutdown *') { $apiStatus } else { '200 OK' }
                    $resp = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 $status`r`nContent-Type: text/plain`r`nContent-Length: 2`r`nConnection: close`r`n`r`nok")
                    $s.Write($resp, 0, $resp.Length); $s.Flush()
                } finally { $c.Close() }
            }
        } finally { $l.Stop() }
    }).AddArgument($Port).AddArgument($ApiStatus).AddArgument($MaxConnections).AddArgument($TimeoutSec).AddArgument($rec)
    $h = $ps.BeginInvoke()
    Start-Sleep -Milliseconds 300
    return [pscustomobject]@{ PS = $ps; Handle = $h; Rec = $rec }
}

function Invoke-V92T2Gate3 {
    Write-Host 'T2+ ゲート③ 回帰：単位ラベル・符号・用語集・監査改行・短縮監査・起動注入' -ForegroundColor Cyan
    # ---- CRITICAL-1 (100M yen) を伏せない／保護数値にしない／送信直前ガードで止めない
    $m1 = New-YakuNumericMaskMap -Text 'Revenue 12 (100M yen) / Unit: 100M yen'
    $guard = $true; try { Assert-YakuNumericMaskClean -Text '[[ID:1]] Revenue ⟦#ABC⟧ (100M yen), Unit: 100M yen' -Location 'gate3' } catch { $guard = $false }
    $conv = (Convert-YakuUnits -Text '売上高12億円（単位：億円）' -UnitMode '100M_yen' -Register 'table').Text
    $m2 = New-YakuNumericMaskMap -Text $conv
    $tok = @((Get-YakuProtectedNumberTokens -Text 'Sales 12 (100M yen) and (461) oku') | ForEach-Object { [string]$_ })
    Assert-V92 'T2' 'ゲート③ CRITICAL-1：(100M yen) の「100」をマスク・保護数値・送信直前ガードの対象にしない' ($m1.MaskedCount -eq 1 -and [string](@($m1.Map.Values)[0]) -eq '12' -and $m1.Text.Contains('(100M yen)') -and $m1.Text.Contains('Unit: 100M yen') -and $guard -and $m2.MaskedCount -eq 1 -and (($tok -join ',') -eq '12,(461)')) "m1=$($m1.Text) conv=$conv m2=$($m2.Text) tok=$($tok -join ',')"

    # ---- CRITICAL-1 単位ごと括弧に入った注記は負数ではない（(N) unit だけが負数）
    $sp = Get-YakuSignProfile -Text 'A (⟦#AAB⟧ oku) B (⟦#AAC⟧) oku C (⟦#AAD⟧)bn D (⟦#AAE⟧ k units) E (⟦#AAF⟧ k yen) F (⟦#AAG⟧M yen) G (⟦#AAH⟧ (100M yen))'
    $signOk = (-not $sp['⟦#AAB⟧'].Neg) -and $sp['⟦#AAC⟧'].Neg -and $sp['⟦#AAD⟧'].Neg -and (-not $sp['⟦#AAE⟧'].Neg) -and (-not $sp['⟦#AAF⟧'].Neg) -and (-not $sp['⟦#AAG⟧'].Neg) -and (-not $sp['⟦#AAH⟧'].Neg)
    $aud1 = Test-YakuTranslationAudit -MaskedSource '売上高（⟦#AAB⟧ oku）' -Translation 'Revenue (⟦#AAB⟧ oku)'
    $aud2 = Test-YakuTranslationAudit -MaskedSource '営業利益は(⟦#AAC⟧) oku' -Translation 'OP was ⟦#AAC⟧ oku'
    $aud3 = Test-YakuTranslationAudit -MaskedSource '売上高（⟦#AAB⟧ (100M yen)）' -Translation 'Revenue (⟦#AAB⟧ (100M yen))'
    Assert-V92 'T2' 'ゲート③ CRITICAL-1：(N oku)・(N k units)・(N (100M yen)) を負数と誤判定せず、(N) oku の符号落ちは検出' ($signOk -and $aud1.Ok -and $aud3.Ok -and -not $aud2.Ok -and (@($aud2.Issues | ForEach-Object { $_.Code }) -contains 'sign')) ("aud1=" + (($aud1.Issues | ForEach-Object { $_.Message }) -join ';') + " aud3=" + (($aud3.Issues | ForEach-Object { $_.Message }) -join ';'))

    # ---- CRITICAL-1 用語集の (oku) / /oku を unitMode に連動
    $gb = Resolve-YakuGlossaryExact -Text '売上高(億円)' -UnitMode 'bn'
    $gy = Resolve-YakuGlossaryExact -Text '売上高（億円）' -UnitMode '100M_yen'
    $go = Resolve-YakuGlossaryExact -Text '売上高(億円)' -UnitMode 'oku'
    $gs = Resolve-YakuGlossaryExact -Text '千台/億円' -UnitMode 'bn'
    $rev = Resolve-YakuGlossaryExact -Text 'Revenue (100M yen)' -Direction 'en_to_ja'
    $pm = @((Get-YakuPromptGlossaryMatches -Text '売上高(億円)と千台/億円の推移' -UnitMode 'bn') | ForEach-Object { $_ })
    $pmOku = @($pm | Where-Object { [string]$_.Target -match '(?<![A-Za-z])oku(?![A-Za-z])' })
    Assert-V92 'T2' 'ゲート③ CRITICAL-1：用語集・補完語の (oku) / /oku が bn・100M_yen では (100M yen) / /100M yen（文中注入も同じ・逆引き可）' ($gb -eq 'Revenue (100M yen)' -and $gy -eq 'Revenue (100M yen)' -and $go -eq 'Revenue (oku)' -and $gs -eq 'k units/100M yen' -and $rev -eq '売上高(億円)' -and $pm.Count -ge 1 -and $pmOku.Count -eq 0) "bn=$gb 100M=$gy oku=$go slash=$gs rev=$rev prompt=$(($pm | ForEach-Object { $_.Target }) -join '|')"

    # ---- MEDIUM-1 prompt_glossary.csv：v31.3 正本訳が先頭・億円,oku を除外
    $v31 = @{}
    foreach ($l in [IO.File]::ReadAllLines((Join-Path $AppRoot 'data\glossary_merged.tsv'))) { $c = $l.Split("`t"); if ($c.Count -ge 4 -and $c[0] -eq 'E' -and $c[3] -eq 'v31.3') { $v31[$c[1]] = $c[2] } }
    $pgRows = Read-YakuGlossaryCsv -Path (Join-Path $AppRoot 'data\prompt_glossary.csv')
    $notFirst = @(); $canonRows = 0
    foreach ($r in $pgRows) { $k = Get-YakuGlossKey $r.Source; if ($v31.ContainsKey($k)) { $canonRows++; if ([string]$r.Variants[0] -ne [string]$v31[$k]) { $notFirst += ($r.Source + '=' + $r.Variants[0]) }; if (@($r.Variants | Where-Object { $_ -ceq $v31[$k] }).Count -ne 1) { $notFirst += ($r.Source + ' dup') } } }
    $okuRows = @($pgRows | Where-Object { (Get-YakuGlossKey $_.Source) -eq '億円' })
    $rev2 = @((Get-YakuPromptGlossaryMatches -Text '売上高と営業利益率の推移') | ForEach-Object { $_ })
    $revT = @($rev2 | Where-Object { $_.Source -eq '売上高' } | ForEach-Object { $_.Target })
    Assert-V92 'T2' ("ゲート③ MEDIUM-1：prompt_glossary.csv は v31.3 正本訳が先頭（{0} 行・重複なし）・「億円,oku」行なし" -f $canonRows) ($canonRows -ge 20 -and $notFirst.Count -eq 0 -and $okuRows.Count -eq 0 -and ($revT -join '') -eq [string]$v31['売上高']) (($notFirst | Select-Object -First 5) -join '; ')

    # ---- MEDIUM-5 Build-MergedGlossary.ps1 は個人パスの既定値を持たず、-GlossTsv 未指定なら書き込み前に停止
    $bsrc = [IO.File]::ReadAllText((Join-Path $AppRoot 'tools\Build-MergedGlossary.ps1'))
    $personal = 'C:' + [char]92 + 'Users' + [char]92
    $tmpOut = Join-Path $WorkDir 'gate3_build_out'
    $bOut = & powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ("try {{ & '{0}' -OutDir '{1}' }} catch {{ 'ERR:' + `$_.Exception.Message }}" -f (Join-Path $AppRoot 'tools\Build-MergedGlossary.ps1'), $tmpOut) 2>&1
    $wrote = (Test-Path -LiteralPath $tmpOut) -and @(Get-ChildItem -LiteralPath $tmpOut -File -ErrorAction SilentlyContinue).Count -gt 0
    Assert-V92 'T2' 'ゲート③ MEDIUM-5：Build-MergedGlossary.ps1 に個人フォルダの既定パスなし・-GlossTsv 未指定は GLOSSARY_SOURCE_REQUIRED で出力ゼロ' (-not $bsrc.Contains($personal) -and (($bOut -join ' ') -match 'GLOSSARY_SOURCE_REQUIRED') -and -not $wrote) (($bOut | Select-Object -Last 2) -join ' ')

    # ---- MEDIUM-5 Test-YakuPackage.ps1 が個人フォルダの直書きを検出（誤検出なし）
    $pk = Join-Path $WorkDir 'gate3_pkg'; New-Item -ItemType Directory -Path $pk -Force | Out-Null
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $mkZip = {
        param([string]$Path, [string]$Body)
        if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
        $z = [IO.Compression.ZipFile]::Open($Path, 'Create')
        try {
            foreach ($pair in @(@('V92.00/app/config/build.txt', 'V92.00'), @('V92.00/app/tools/Sample.ps1', $Body))) {
                $e = $z.CreateEntry($pair[0]); $w = New-Object IO.StreamWriter($e.Open(), (New-Object Text.UTF8Encoding($true))); $w.Write($pair[1]); $w.Dispose()
            }
        } finally { $z.Dispose() }
    }
    $leakZip = Join-Path $pk 'leak.zip'; & $mkZip $leakZip ('# input ' + $personal + 'someone' + [char]92 + 'research' + [char]92 + 'gloss.tsv')
    $cleanZip = Join-Path $pk 'clean.zip'; & $mkZip $cleanZip '# input -GlossTsv <path to gloss.tsv>'
    $pkgTest = Join-Path $AppRoot 'tools\Test-YakuPackage.ps1'
    $o1 = & powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ("try {{ & '{0}' -PackagePath '{1}' }} catch {{ 'ERR:' + `$_.Exception.Message }}" -f $pkgTest, $leakZip) 2>&1
    $o2 = & powershell.exe -NoProfile -ExecutionPolicy Bypass -Command ("try {{ & '{0}' -PackagePath '{1}' }} catch {{ 'ERR:' + `$_.Exception.Message }}" -f $pkgTest, $cleanZip) 2>&1
    Assert-V92 'T2' 'ゲート③ MEDIUM-5：Test-YakuPackage.ps1 が C:\Users\<名前>\ の直書きを PACKAGE_SECRET_OR_TENANT_URL で遮断（無関係な ZIP は誤検出しない）' ((($o1 -join ' ') -match 'PACKAGE_SECRET_OR_TENANT_URL') -and -not (($o2 -join ' ') -match 'PACKAGE_SECRET_OR_TENANT_URL')) ((($o1 | Select-Object -Last 1) -join '') + ' | ' + (($o2 | Select-Object -Last 1) -join ''))

    # ---- MEDIUM-2 Pass 2 の改行は ⏎ で可逆に往復（' / ' に潰さない）
    $ap = New-YakuAuditPrompt -Pairs @([pscustomobject]@{ Id = 1; Masked = "見出し`n本文 a/b"; Translation = "Heading`nBody a/b" }) -RequestId 'r1'
    $resp = ConvertFrom-YakuAuditResponse -Text ("[[FIX:1]] type=omission || Heading⏎Body a/b fixed`nYAKULINGO_END:r1") -RequestId 'r1'
    $p2 = Invoke-YakuPass2Audit -Shared @{ UseMock = $true } -Pairs @([pscustomobject]@{ Id = 7; Masked = "MOCKAUDITFIX 見出し`n本文"; Translation = "Heading`nBody"; StyleIds = @() }) -Direction 'ja_to_en'
    $rt = (ConvertFrom-YakuAuditLine (ConvertTo-YakuAuditLine "a / b`r`nc`nd")) -eq "a / b`nc`nd"
    Assert-V92 'T2' 'ゲート③ MEDIUM-2：Pass 2 の改行を ⏎ で可逆往復（プロンプト 1 ペア 1 行・FIX 訳の改行復元・自動補正も改行保持）' ($ap.Contains('[[ID:1]] SOURCE: 見出し⏎本文 a/b') -and $ap.Contains('TRANSLATION: Heading⏎Body a/b') -and -not $ap.Contains('見出し / 本文') -and $resp.Fixes['1'].Text -eq "Heading`nBody a/b fixed" -and $p2.ContainsKey('7') -and $p2['7'].AutoFixed -and $p2['7'].Text -eq "Heading`nBody" -and $rt) ("fix=[" + $resp.Fixes['1'].Text + "] p2=[" + $(if ($p2.ContainsKey('7')) { $p2['7'].Text } else { '-' }) + "]")

    # ---- HIGH-3 短縮：方向別プロンプト・通常訳と同じ決定論的監査を通す
    $pj = New-YakuShortenPrompt -MaskedSource 'Revenue did not reach ⟦#ABC⟧ oku.' -MaskedCurrent '売上高は⟦#ABC⟧億円に達しませんでした。' -Role 'body' -RequestId 'r1' -Direction 'en_to_ja'
    $pe = New-YakuShortenPrompt -MaskedSource '売上高は⟦#ABC⟧億円に達しなかった。' -MaskedCurrent 'Revenue did not reach ⟦#ABC⟧ oku.' -Role 'body' -RequestId 'r1'
    $jaBom = [IO.File]::ReadAllBytes((Join-Path $AppRoot 'prompts\shorten_formal_ja.txt'))
    $src = '売上高は⟦#ABC⟧億円に達しなかった。'; $prev = 'Revenue did not reach ⟦#ABC⟧ oku as planned.'
    $c1 = Test-YakuShortenCandidate -MaskedSource $src -Previous $prev -Candidate 'Revenue did not reach ⟦#ABC⟧ oku ↑' -Direction 'ja_to_en'
    $c2 = Test-YakuShortenCandidate -MaskedSource $src -Previous $prev -Candidate '売上高 did not reach ⟦#ABC⟧ oku.' -Direction 'ja_to_en'
    $c3 = Test-YakuShortenCandidate -MaskedSource $src -Previous $prev -Candidate '' -Direction 'ja_to_en'
    $c4 = Test-YakuShortenCandidate -MaskedSource $src -Previous $prev -Candidate 'Revenue did not reach ⟦#ABC⟧ oku vs. PY.' -Direction 'ja_to_en'
    $c5 = Test-YakuShortenCandidate -MaskedSource 'Revenue did not reach ⟦#ABC⟧ oku.' -Previous '売上高は⟦#ABC⟧億円に達しませんでした。' -Candidate '売上高は⟦#ABC⟧億円に未達。' -Direction 'en_to_ja'
    $c6 = Test-YakuShortenCandidate -MaskedSource 'Revenue did not reach ⟦#ABC⟧ oku.' -Previous '売上高は⟦#ABC⟧億円に達しませんでした。' -Candidate '売上高は未達。' -Direction 'en_to_ja'
    $c7 = Test-YakuShortenCandidate -MaskedSource 'Revenue did not reach ⟦#ABC⟧ oku.' -Previous '売上高は⟦#ABC⟧億円に達しませんでした。' -Candidate '売上高は⟦#ABC⟧億円に達した。' -Direction 'en_to_ja'
    Assert-V92 'T2' 'ゲート③ HIGH-3：英→日は日本語の短縮指示（shorten_formal_ja・BOM 付き）・短縮案も NG 語／未訳／空訳／伏せ字／否定を監査' ($pj.Contains('短くした日本語訳') -and -not $pe.Contains('短くした日本語訳') -and $pe.Contains('formal business English') -and $jaBom[0] -eq 0xEF -and $jaBom[1] -eq 0xBB -and $jaBom[2] -eq 0xBF -and -not $c1.Ok -and -not $c2.Ok -and -not $c3.Ok -and $c4.Ok -and $c4.Text.Contains('Prev.') -and $c5.Ok -and -not $c6.Ok -and -not $c7.Ok) ("c1=$($c1.Reason) c2=$($c2.Reason) c3=$($c3.Reason) c4=$($c4.Ok)/$($c4.Text) c5=$($c5.Ok)/$($c5.Reason) c6=$($c6.Reason) c7=$($c7.Reason)")

    # ---- MEDIUM-4 failed ジョブの F5 復元は S3・LOW-3 U+2028/2029 は \u エスケープ
    $sh = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $jid = 'job_20261203_000000_abcdef12'
    $sh.Jobs[$jid] = [hashtable]::Synchronized(@{ jobId = $jid; status = 'failed'; phaseStep = 4; directionResolved = 'ja_to_en'; unitMode = 'oku'; overflowMode = 'wrap_and_report'; resumable = $false; currentPreview = ''; sheetsProgress = @(); outputs = @(); ledger = $null; reviewItems = @(); untranslatedItems = @(); error = @{ code = 'ERR_OPENXML_INTEGRITY_FAILED'; message = 'x' }; runningInProcess = $false })
    $sh.ActiveJobId = $jid
    $bootF = Get-YakuBootObject -Shared $sh
    $www = Join-Path $WorkDir 'gate3_www'; New-Item -ItemType Directory -Path $www -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $www 'index.html'), "<script>`n/*__YAKU_BOOT_INJECT__*/`n</script>", (New-Object Text.UTF8Encoding($false)))
    $sh.WwwRoot = $www
    $sh.Copilot = @{ state = 'ready'; message = ('a' + [char]0x2028 + 'b' + [char]0x2029 + 'c') }
    $html = Get-YakuIndexHtml -Shared $sh
    $jm = [regex]::Match($html, 'window\.__YAKU_BOOT__ = (\{.*\});')
    $back = $null; if ($jm.Success) { $back = ($jm.Groups[1].Value | ConvertFrom-Json).copilot.message }
    Assert-V92 'T2' 'ゲート③ MEDIUM-4/LOW-3：failed ジョブの F5 復元は initialStage=s3・起動注入の U+2028/U+2029 は \u2028/\u2029 で往復' ($bootF.initialStage -eq 's3' -and -not $html.Contains([string][char]0x2028) -and -not $html.Contains([string][char]0x2029) -and $html.Contains('\u2028') -and $back -eq ('a' + [char]0x2028 + 'b' + [char]0x2029 + 'c')) "stage=$($bootF.initialStage)"

    # ---- LOW-4 監査メモの日本語化・内部タグ除去／_調整済 の採番
    $note = Format-YakuAuditNote -FixType 'negation' -Note '⟪s1⟫OP was ⟦#ABC⟧ oku⟪/s1⟫⏎[[FIX:3]] YAKULINGO_END:r9' -Map @{ '⟦#ABC⟧' = '12' }
    $cp = Join-Path $WorkDir 'gate3_copy'; New-Item -ItemType Directory -Path $cp -Force | Out-Null
    $a1 = [IO.Path]::GetFileName((Get-YakuAdjustedCopyPath -Path (Join-Path $cp 'book_EN_調整済 (2).xlsx')))
    [IO.File]::WriteAllText((Join-Path $cp 'book_EN_調整済.xlsx'), 'x')
    $a2 = [IO.Path]::GetFileName((Get-YakuAdjustedCopyPath -Path (Join-Path $cp 'book_EN_調整済.xlsx')))
    $a3 = [IO.Path]::GetFileName((Get-YakuAdjustedCopyPath -Path (Join-Path $cp 'book_EN.xlsx')))
    Assert-V92 'T2' 'ゲート③ LOW-4：監査メモは日本語種別＋実値（タグ・伏せ字・内部コードなし）・_調整済 を重ねず採番' ($note -match '否定' -and $note.Contains('OP was 12 oku') -and $note -notmatch 'negation|⟪|⟦|\[\[|YAKULINGO_END|⏎' -and $a1 -eq 'book_EN_調整済.xlsx' -and $a2 -eq 'book_EN_調整済 (2).xlsx' -and $a3 -eq 'book_EN_調整済 (2).xlsx') "note=$note a1=$a1 a2=$a2 a3=$a3"

    # ---- LOW-2 edge-profile はデータフォルダ配下に統一
    $saveEp = $env:YAKULINGO_EDGE_PROFILE; $env:YAKULINGO_EDGE_PROFILE = ''
    try { $ep = Get-YakuEdgeProfileDir } finally { $env:YAKULINGO_EDGE_PROFILE = $saveEp }
    $ccSrc = [IO.File]::ReadAllText((Join-Path $AppRoot 'src\CopilotClient.ps1'))
    Assert-V92 'T2' 'ゲート③ LOW-2：Copilot 用 edge-profile は Join-Path (Get-YakuDataDir) edge-profile（直書きなし）' ($ep -eq (Join-Path (Get-YakuDataDir) 'edge-profile') -and -not $ccSrc.Contains("'.yakulingo-ps\edge-profile'")) $ep
}

function Invoke-V92T3Gate3 {
    Write-Host 'T3+ ゲート③ 回帰：テキスト短縮の方向別プロンプトと監査' -ForegroundColor Cyan
    $sh = @{ UseMock = $true }
    $captured = New-Object System.Collections.Generic.List[string]
    $origTurn = ${function:Invoke-YakuTranslatorTurn}
    function Invoke-YakuTranslatorTurn {
        param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
        $captured.Add($Kind + '|' + $Direction + '|' + $Prompt)
        return (& $origTurn -Shared $Shared -Prompt $Prompt -RequestId $RequestId -Kind $Kind -Direction $Direction -ShouldCancel $ShouldCancel)
    }
    $rj = Invoke-YakuTextTranslation -Shared $sh -Text 'Revenue did not reach 300 oku.' -Direction 'en_to_ja' -Shorten $true -PreviousTranslation '売上高は300億円に達しませんでした（計画比）'
    $jaPrompt = @($captured | Where-Object { $_ -like 'shorten|en_to_ja|*' -and $_.Contains('短くした日本語訳') }).Count -ge 1
    $captured.Clear()
    $ng = Invoke-YakuTextTranslation -Shared $sh -Text '売上高は300億円に達しなかった。' -Shorten $true -PreviousTranslation 'Revenue did not reach 300 oku vs. plan ↑ as expected (note)'
    $enPrompt = @($captured | Where-Object { $_ -like 'shorten|ja_to_en|*' -and $_.Contains('formal business English') }).Count -ge 1
    Assert-V92 'T3' 'ゲート③ HIGH-3：英→日のテキスト短縮は日本語指示で送信・日→英は英語指示' ($jaPrompt -and $enPrompt -and $rj.ok) ("ja=$jaPrompt en=$enPrompt display=" + $rj.displayText)
    Assert-V92 'T3' 'ゲート③ HIGH-3：短縮案に NG 表記（↑）が残る場合は採用せず元の訳を維持（監査を通す）' ($ng.displayText -eq 'Revenue did not reach 300 oku vs. plan ↑ as expected (note)' -and @($ng.warnings) -contains 'これ以上短くすると数値・条件が欠落するため元の訳を保ちました') ([string]$ng.displayText)
}

function Invoke-V92T4Gate3 {
    Write-Host 'T4+ ゲート③ 回帰：S2 件数・グラフ・方向切替・コネクタ・S4 複数ファイル・Pass 2 固定チャンク・Excel ジャンプ' -ForegroundColor Cyan
    $work = Join-Path $WorkDir 't4g3'; New-Item -ItemType Directory -Path $work -Force | Out-Null

    # ---- HIGH-2 グラフは翻訳対象が抽出できた場合だけ数える・各シートに itemCount / comments / headerFooter
    $sh = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $reg = Join-Path $work 'reg.xlsx'; Copy-Item $script:Fixtures.Reg $reg -Force
    $main = Join-Path $work 'main.xlsx'; Copy-Item $script:Fixtures.Main $main -Force
    $insR = Invoke-YakuInspect -Shared $sh -Sources @([pscustomobject]@{ kind = 'local_path'; path = $reg }, [pscustomobject]@{ kind = 'local_path'; path = $main }) -OutputDirOverride $null
    $nums = @($insR.files[0].sheets | Where-Object { $_.name -eq 'Nums' })[0]
    $dataS = @($insR.files[1].sheets | Where-Object { $_.name -eq 'Data' })[0]
    $sumS = @($insR.files[1].sheets | Where-Object { $_.name -eq 'Summary' })[0]
    $exD = [Yaku92.Api]::Extract($main, (@{ direction = 'ja_to_en'; sheets = @('Data') } | ConvertTo-Json -Compress)) | ConvertFrom-Json
    Assert-V92 'T4' 'ゲート③ HIGH-2：数値だけのグラフは「図形・グラフ」に数えない（文字のあるグラフは数える）・シート別 itemCount/comments/headerFooter を返す' ([int]$nums.shapesAndCharts -eq 0 -and [int]$nums.itemCount -eq 0 -and -not [bool]$nums.defaultSelected -and [int]$dataS.shapesAndCharts -ge 1 -and [int]$dataS.itemCount -eq @($exD.items).Count -and $null -ne $sumS.comments -and [int]$sumS.comments -ge 1 -and [int]$sumS.headerFooter -ge 1 -and [int]$sumS.itemCount -gt 0) ("nums=" + ($nums | ConvertTo-Json -Compress) + " data=" + [int]$dataS.shapesAndCharts + '/' + [int]$dataS.itemCount + '/' + @($exD.items).Count)

    # ---- HIGH-2 手動方向切替：inspect の direction で走査・件数とジョブ件数・実抽出件数を一致
    $mix = Join-Path $work 'mix.xlsx'; Copy-Item $script:Fixtures.Mix $mix -Force
    $sh2 = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $iAuto = Invoke-YakuInspect -Shared $sh2 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $mix }) -OutputDirOverride $null
    $iJa = Invoke-YakuInspect -Shared $sh2 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $mix }) -OutputDirOverride $null -Direction 'ja_to_en'
    $cAuto = [int]@($iAuto.files[0].sheets)[0].itemCount; $cJa = [int]@($iJa.files[0].sheets)[0].itemCount
    $exJa = @(([Yaku92.Api]::Extract($mix, (@{ direction = 'ja_to_en'; sheets = @('Mix') } | ConvertTo-Json -Compress)) | ConvertFrom-Json).items).Count
    $exEn = @(([Yaku92.Api]::Extract($mix, (@{ direction = 'en_to_ja'; sheets = @('Mix') } | ConvertTo-Json -Compress)) | ConvertFrom-Json).items).Count
    $jobJa = New-YakuFileJob -Shared $sh2 -Request ([pscustomobject]@{ inspectId = $iJa.inspectId; selectedSheetsByFile = [pscustomobject]@{ f_01 = @('Mix') }; direction = 'ja_to_en'; unitMode = 'oku'; overflowMode = 'wrap_and_report'; outputDirOverride = $null })
    $jobSwitch = New-YakuFileJob -Shared $sh2 -Request ([pscustomobject]@{ inspectId = $iAuto.inspectId; selectedSheetsByFile = [pscustomobject]@{ f_01 = @('Mix') }; direction = 'ja_to_en'; unitMode = 'oku'; overflowMode = 'wrap_and_report'; outputDirOverride = $null })
    Assert-V92 'T4' 'ゲート③ HIGH-2：inspect の direction（auto/ja_to_en）で走査し、S2 件数＝ジョブ件数＝実抽出件数（auto 検査後に方向を変えて開始しても数え直す）' ($iAuto.detectedDirection -eq 'en_to_ja' -and $iJa.detectedDirection -eq 'en_to_ja' -and $iJa.countedDirection -eq 'ja_to_en' -and $cAuto -eq $exEn -and $cJa -eq $exJa -and $cAuto -ne $cJa -and [int]$jobJa.totalItems -eq $exJa -and [int]$jobSwitch.totalItems -eq $exJa -and $iJa.files[0].plannedOutputName -like '*_EN.xlsx' -and $iAuto.files[0].plannedOutputName -like '*_JA.xlsx') "auto=$cAuto/$exEn ja=$cJa/$exJa jobJa=$($jobJa.totalItems) switch=$($jobSwitch.totalItems)"
    $badDir = $false; try { $null = Invoke-YakuInspect -Shared $sh2 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $mix }) -OutputDirOverride $null -Direction 'xx' } catch { $badDir = ((Get-YakuErrorCode $_) -eq 'ERR_FILE_UNSUPPORTED_FORMAT') }

    # ---- MEDIUM-4 非実行中の旧 ActiveJobId は inspect でクリア（実行中は保持）
    $sh3 = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $oldId = 'job_20261203_000001_abcdef34'
    $sh3.Jobs[$oldId] = [hashtable]::Synchronized(@{ jobId = $oldId; status = 'failed'; runningInProcess = $false })
    $sh3.ActiveJobId = $oldId
    $null = Invoke-YakuInspect -Shared $sh3 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $mix }) -OutputDirOverride $null
    $cleared = ($null -eq $sh3.ActiveJobId)
    $runId = 'job_20261203_000002_abcdef56'
    $sh3.Jobs[$runId] = [hashtable]::Synchronized(@{ jobId = $runId; status = 'translating_pass1'; runningInProcess = $true })
    $sh3.ActiveJobId = $runId
    $null = Invoke-YakuInspect -Shared $sh3 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $mix }) -OutputDirOverride $null
    $kept = ($sh3.ActiveJobId -eq $runId)
    $xpSrc = [IO.File]::ReadAllText((Join-Path $AppRoot 'src\XlsxPipeline.ps1'))
    Assert-V92 'T4' 'ゲート③ MEDIUM-4：inspect で非実行中の旧 ActiveJobId をクリア・実行中は保持・不正な direction は 400・空ブロック撤去' ($cleared -and $kept -and $badDir -and -not ($xpSrc -match "@\('paused', 'failed', 'cancelled'\)\) \{ \}")) "cleared=$cleared kept=$kept bad=$badDir"

    # ---- LOW-1 コネクタ図形 <xdr:cxnSp> 内の文字も抽出
    $cx = Join-Path $work 'cxn.xlsx'; Copy-Item $script:Fixtures.Main $cx -Force
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zr = [IO.Compression.ZipFile]::OpenRead($cx); $drawParts = @($zr.Entries | Where-Object { $_.FullName -like 'xl/drawings/drawing*.xml' } | ForEach-Object { $_.FullName }); $zr.Dispose()
    $converted = $false
    foreach ($dp in $drawParts) {
        $x = Get-V92ZipText $cx $dp
        if ($x -notmatch 'name="RichBox"') { continue }
        Set-V92ZipPart -Path $cx -Part $dp -Transform { param($t) [regex]::Replace($t, '(?s)<xdr:sp(\s[^>]*)?>((?:(?!</xdr:sp>).)*?name="RichBox"(?:(?!</xdr:sp>).)*)</xdr:sp>', { param($m) '<xdr:cxnSp' + $m.Groups[1].Value + '>' + $m.Groups[2].Value + '</xdr:cxnSp>' }) }
        $converted = (Get-V92ZipText $cx $dp) -match '<xdr:cxnSp[^>]*>(?:(?!</xdr:cxnSp>).)*name="RichBox"'
    }
    $exC = [Yaku92.Api]::Extract($cx, (@{ direction = 'ja_to_en'; sheets = @('Summary') } | ConvertTo-Json -Compress)) | ConvertFrom-Json
    $rb = @($exC.items | Where-Object { $_.shapeName -eq 'RichBox' })
    Assert-V92 'T4' 'ゲート③ LOW-1：コネクタ図形 <xdr:cxnSp> 内の文字も翻訳対象として抽出' ($converted -and $rb.Count -ge 1 -and $rb[0].text -match '前期比') "converted=$converted items=$($rb.Count)"

    # ---- MEDIUM-3 複数ファイル：verifyCounts をファイル別に保持して合算・kept_source の換算済み保護数値・解消で完了へ
    $sh4 = New-YakuSharedState -AppRoot $AppRoot -UseMock
    $reg2 = Join-Path $work 'reg2.xlsx'; Copy-Item $script:Fixtures.Reg $reg2 -Force
    $mac = Join-Path $work 'macro2.xlsm'; Copy-Item $script:Fixtures.Macro $mac -Force
    $ins4 = Invoke-YakuInspect -Shared $sh4 -Sources @([pscustomobject]@{ kind = 'local_path'; path = $reg2 }, [pscustomobject]@{ kind = 'local_path'; path = $mac }) -OutputDirOverride $null
    $job4 = New-YakuFileJob -Shared $sh4 -Request ([pscustomobject]@{ inspectId = $ins4.inspectId; selectedSheetsByFile = [pscustomobject]@{ f_01 = @('Kept'); f_02 = @('Macro') }; direction = 'ja_to_en'; unitMode = 'bn'; overflowMode = 'wrap_and_report'; outputDirOverride = $null })
    Invoke-YakuFileJobRun -Shared $sh4 -JobId $job4.jobId
    $j4 = $sh4.Jobs[$job4.jobId]
    $vt0 = [int]$j4.verifyTotals.formula + [int]$j4.verifyTotals.numeric
    $vc = $j4.verifyCounts
    $sumVc = 0; foreach ($k in @($vc.Keys)) { $sumVc += [int]$vc[$k].formula + [int]$vc[$k].numeric }
    $keptItem = @($j4.reviewItems | Where-Object { $_.reasonCode -eq 'numeric_mismatch_kept_source' }) | Select-Object -First 1
    $statusBefore = [string]$j4.status
    $apply = Invoke-YakuReviewAction -Shared $sh4 -JobId $job4.jobId -Body ([pscustomobject]@{ itemId = $keptItem.itemId; action = 'apply_text'; newText = 'Revenue reached 30bn' })
    $vt1 = [int]$j4.verifyTotals.formula + [int]$j4.verifyTotals.numeric
    $o1 = @($j4.outputs | Where-Object { [string]$_.fileKey -eq 'f_01' })[0]
    Assert-V92 'T4' 'ゲート③ MEDIUM-3：kept_source の保護数値は換算済み表記（bn：300億円→30）で示し、その数値で S4 編集を受理' ($null -ne $keptItem -and @($keptItem.protectedTokens) -contains '30' -and -not (@($keptItem.protectedTokens) -contains '300') -and $apply.ok) ("tokens=" + (@($keptItem.protectedTokens) -join ','))
    Assert-V92 'T4' 'ゲート③ MEDIUM-3：verifyCounts をファイル別に保持し、1 ファイルだけ再生成しても合計（他ファイル分）が消えない' ($vc.Count -eq 2 -and $vc.ContainsKey('f_01') -and $vc.ContainsKey('f_02') -and [int]$vc['f_02'].formula -ge 1 -and $vt0 -eq $sumVc -and $vt1 -eq $vt0 -and $j4.ledger.structureFormulaVba.total -eq $vt0) "vt0=$vt0 vt1=$vt1 sum=$sumVc"
    Assert-V92 'T4' 'ゲート③ MEDIUM-3：未解決の kept_source が 0 件になったら outputs[].incomplete と job.status を完了へ更新' ($statusBefore -eq 'completed_incomplete' -and [string]$j4.status -eq 'completed' -and -not [bool]$o1.incomplete) "before=$statusBefore after=$($j4.status) incomplete=$($o1.incomplete)"

    # ---- MEDIUM-2 Pass 2 のチャンク割当は Pass 1 完了時点で固定（再開時に訳文長が変わってもズレない）
    $big = Join-Path $work 'big_g3.xlsx'; Copy-Item $script:Fixtures.Big $big -Force
    $resB = Invoke-V92InProcessJob -Source $big -Sheets @('Big')
    $cpPath = Join-Path (Get-YakuJobDir $resB.JobId) 'checkpoint.json'
    $cpB = [IO.File]::ReadAllText($cpPath) | ConvertFrom-Json
    $plan = @($cpB.pass2Plan)
    $planIds = @{}; foreach ($c in $plan) { foreach ($i in @($c.ids)) { $planIds[[string]$i] = [int]$c.chunk } }
    $ids0 = @($plan[0].ids | ForEach-Object { [int]$_ })
    foreach ($r in @($cpB.results)) { if ($ids0 -contains [int]$r.engineId) { $r.maskedFinal = [string]$r.maskedFinal + (' padding' * 300) } }
    $cpB.pass2DoneChunks = @('0')
    [IO.File]::WriteAllText($cpPath, ($cpB | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($false)))
    $logB = Join-Path $work 'pass2_resume.log'; if (Test-Path $logB) { Remove-Item $logB -Force }
    $saveLog = $env:YAKULINGO_MOCK_LOG; $env:YAKULINGO_MOCK_LOG = $logB
    try { Invoke-YakuFileJobRun -Shared $resB.Shared -JobId $resB.JobId } finally { $env:YAKULINGO_MOCK_LOG = $saveLog }
    $audited = @{}; $tr = 0
    foreach ($l in [IO.File]::ReadAllLines($logB)) { $o = $l | ConvertFrom-Json; if ($o.kind -eq 'audit') { foreach ($i in @($o.ids)) { $audited[[string]$i] = $true } } elseif ($o.kind -eq 'translate') { $tr++ } }
    $expected = @($planIds.Keys | Where-Object { $planIds[$_] -ne 0 })
    $missing = @($expected | Where-Object { -not $audited.ContainsKey($_) }); $extra = @($audited.Keys | Where-Object { $expected -notcontains $_ })
    Assert-V92 'T4' ("ゲート③ MEDIUM-2：Pass 2 チャンク割当を checkpoint に固定（{0} チャンク）・再開時は未完了チャンクの項目だけを再監査" -f $plan.Count) ($plan.Count -ge 2 -and $planIds.Count -ge 100 -and $tr -eq 0 -and $missing.Count -eq 0 -and $extra.Count -eq 0 -and [string]$resB.Shared.Jobs[$resB.JobId].status -in @('completed', 'completed_incomplete')) "plan=$($plan.Count) expected=$($expected.Count) audited=$($audited.Count) missing=$($missing.Count) extra=$($extra.Count) translate=$tr"

    # ---- HIGH-3 S4 の［短めの表現］も英→日は日本語指示・監査を通す
    $resE = Invoke-V92InProcessJob -Source $mix
    $itemsE = Get-YakuJobItems -JobId $resE.JobId
    $target = @($itemsE | Where-Object { $null -ne $_.finalText }) | Select-Object -First 1
    $captured = New-Object System.Collections.Generic.List[string]
    $origTurn = ${function:Invoke-YakuTranslatorTurn}
    $ps = & {
        function Invoke-YakuTranslatorTurn {
            param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
            $captured.Add($Kind + '|' + $Direction + '|' + $Prompt)
            return (& $origTurn -Shared $Shared -Prompt $Prompt -RequestId $RequestId -Kind $Kind -Direction $Direction -ShouldCancel $ShouldCancel)
        }
        Invoke-YakuReviewAction -Shared $resE.Shared -JobId $resE.JobId -Body ([pscustomobject]@{ itemId = $target.itemId; action = 'propose_short' })
    }
    $jaShort = @($captured | Where-Object { $_ -like 'shorten|en_to_ja|*' -and $_.Contains('短くした日本語訳') }).Count -ge 1
    Assert-V92 'T4' 'ゲート③ HIGH-3：S4［短めの表現］も英→日ジョブでは日本語の短縮指示で依頼' ($resE.Job.directionResolved -eq 'en_to_ja' -and $ps.ok -and $jaShort) ("dir=$($resE.Job.directionResolved) captured=$($captured.Count)")

    # ---- MEDIUM-3 ExcelJump：非表示・存在しないシートでも 500 にせず日本語案内（409）・COM 解放
    $jump = Join-Path $work 'jump.xlsx'; Copy-Item $script:Fixtures.Main $jump -Force
    $beforeXl = @{}; foreach ($p in @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)) { $beforeXl[$p.Id] = $true }
    $jr = & {
        # 利用者の Excel に触れないよう、テスト専用の Excel を毎回起動する（前面化もしない）。
        function Get-YakuExcelApplication { $x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false; return $x }
        function Show-YakuWindow { param([IntPtr]$Hwnd) return $true }
        $o = [pscustomobject]@{ R1 = $null; R2 = $null; Ok = $false }
        try {
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'Hidden' -TargetKind 'cell' -Address 'A1' } catch { $o.R1 = $_ }
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'NoSuchSheet' -TargetKind 'cell' -Address 'A1' } catch { $o.R2 = $_ }
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'Summary' -TargetKind 'cell' -Address 'A2'; $o.Ok = $true } catch { $o.Ok = $false }
        } finally {
            Start-Sleep -Milliseconds 500
            foreach ($p in @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)) { if (-not $beforeXl.ContainsKey($p.Id)) { try { $p.Kill() } catch {} } }
        }
        $o
    }
    $r1 = $jr.R1; $r2 = $jr.R2; $okJump = $jr.Ok
    $m1 = if ($null -ne $r1) { [string]$r1.Exception.Data['YakuMessage'] } else { '' }
    Assert-V92 'T4' 'ゲート③ MEDIUM-3：Excel ジャンプは非表示・存在しないシートで ERR_EXCEL_JUMP_UNAVAILABLE（409・日本語案内）、通常シートは成功' ($null -ne $r1 -and (Get-YakuErrorCode $r1) -eq 'ERR_EXCEL_JUMP_UNAVAILABLE' -and $m1 -match '非表示' -and $null -ne $r2 -and (Get-YakuErrorCode $r2) -eq 'ERR_EXCEL_JUMP_UNAVAILABLE' -and $okJump -and [int]$script:YakuErrorStatus['ERR_EXCEL_JUMP_UNAVAILABLE'] -eq 409) ("r1=" + $(if ($r1) { $r1.Exception.Message } else { '-' }) + " r2=" + $(if ($r2) { $r2.Exception.Message } else { '-' }) + " ok=$okJump")
}

function Invoke-V92T5Gate3 {
    Write-Host 'T5+ ゲート③ 回帰：V91.60 ↔ V92.00 単一インスタンス引き継ぎ互換' -ForegroundColor Cyan
    . ([scriptblock]::Create((Import-V92LauncherFunctions -Names @('Get-YakuMutexName', 'Get-YakuFileSha256Text', 'Invoke-YakuLocalRequest', 'Get-YakuInfoValue', 'ConvertTo-YakuServerInfo', 'Test-YakuProcessStartMatch', 'Invoke-YakuRemoteShutdown'))))
    # ---- ミューテックス名が V91.60 と同一
    $saveDd = $env:YAKULINGO_DATA_DIR; $env:YAKULINGO_DATA_DIR = ''
    try { $mn = Get-YakuMutexName } finally { $env:YAKULINGO_DATA_DIR = $saveDd }
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hex = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([Environment]::UserName + '|' + [Environment]::UserDomainName)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
    $v91srv = Join-Path $RepoRoot 'V91.60\app\src\Server.ps1'
    $v91same = $true
    if (Test-Path -LiteralPath $v91srv) { $v91same = [IO.File]::ReadAllText($v91srv).Contains("[Environment]::UserName + '|' + [Environment]::UserDomainName") -and [IO.File]::ReadAllText($v91srv).Contains("'Local\YakuLingo-' + `$hash.Substring(0, 24)") }
    Assert-V92 'T5' 'ゲート③ HIGH-1：単一インスタンスのミューテックス名が V91.60 と同一（UserName|UserDomainName・小文字化なし）' ($mn -eq ('Local\YakuLingo-' + $hex.Substring(0, 24)) -and $v91same) $mn

    # ---- server.json（V91.60 形式）を読める・起動時刻は ±1.5 秒許容
    $v91json = '{"pid":1234,"url":"http://127.0.0.1:8765/","port":8765,"root":"x","started_at":"2026-12-03T10:00:00","process_started_at":"2026-12-03T01:00:00.1234567Z","instance_id":"abc","build_id":"V91.60"}' | ConvertFrom-Json
    $i91 = ConvertTo-YakuServerInfo $v91json
    $i91b = ConvertTo-YakuServerInfo ('{"pid":1,"url":"http://127.0.0.1:8799/","process_started_at":"x","session_token":"tk"}' | ConvertFrom-Json)
    $st = (Get-Process -Id $PID).StartTime.ToUniversalTime()
    $tolOk = (Test-YakuProcessStartMatch -ProcessId $PID -StartedAt $st.AddSeconds(1.2).ToString('o')) -and (Test-YakuProcessStartMatch -ProcessId $PID -StartedAt $st.AddSeconds(-1.4).ToString('o')) -and -not (Test-YakuProcessStartMatch -ProcessId $PID -StartedAt $st.AddSeconds(2).ToString('o')) -and (Test-YakuProcessStartMatch -ProcessId $PID -StartedAt ($st.ToString('yyyy-MM-ddTHH:mm:ss') + 'Z'))
    Assert-V92 'T5' 'ゲート③ HIGH-1：V91.60 の server.json（snake_case・url のみ）を読み取り、PID 起動時刻は ±1.5 秒を許容' ($i91.Port -eq 8765 -and $i91.BuildId -eq 'V91.60' -and $i91.InstanceId -eq 'abc' -and $i91.StartedAt -like '2026-12-03T01:00:00*' -and $i91b.Port -eq 8799 -and $i91b.Token -eq 'tk' -and $tolOk) "port=$($i91.Port)/$($i91b.Port) tol=$tolOk"

    # ---- /api/shutdown が 404（V91.60）なら /shutdown へ Referer 付きでフォールバック・409 なら送らない
    $fp = Get-V92FreePort
    $fake = Start-V92FakeLegacyServer -Port $fp -ApiStatus '404 Not Found' -MaxConnections 2
    $rs = Invoke-YakuRemoteShutdown -Port $fp -Token 'tok123'
    [void]$fake.Handle.AsyncWaitHandle.WaitOne(10000); $fake.PS.Dispose()
    $reqs = @($fake.Rec.Requests)
    $second = if ($reqs.Count -ge 2) { [string]$reqs[1] } else { '' }
    $fp2 = Get-V92FreePort
    $fake2 = Start-V92FakeLegacyServer -Port $fp2 -ApiStatus '409 Conflict' -MaxConnections 2 -TimeoutSec 3
    $rs2 = Invoke-YakuRemoteShutdown -Port $fp2 -Token 'tok123'
    [void]$fake2.Handle.AsyncWaitHandle.WaitOne(10000); $fake2.PS.Dispose()
    $reqs2 = @($fake2.Rec.Requests)
    Assert-V92 'T5' 'ゲート③ HIGH-1：POST /api/shutdown が 404 なら POST /shutdown（X-Yaku-Session・Origin・Referer 付き）を送り、409 なら送らない' ($reqs.Count -eq 2 -and ([string]$reqs[0]) -like 'POST /api/shutdown *' -and $second -like 'POST /shutdown *' -and $second -match ('(?im)^Referer: http://127\.0\.0\.1:' + $fp + '/\s*$') -and $second -match '(?im)^X-Yaku-Session: tok123\s*$' -and $second -match ('(?im)^Origin: http://127\.0\.0\.1:' + $fp + '\s*$') -and $null -ne $rs -and $rs.Status -eq 200 -and $reqs2.Count -eq 1 -and $null -ne $rs2 -and $rs2.Status -eq 409) ("reqs=" + $reqs.Count + "/" + $reqs2.Count + " second=" + ($second -replace "`r`n", ' | '))

    # ---- 実サーバー：server.json と /api/instance に camelCase＋snake_case・トークンは server.json のみ・V91.60 方式の /shutdown で停止
    $srv = Start-V92Server -Name 't5g3'
    try {
        $info = Read-YakuJsonFile -Path (Join-Path $srv.Data 'runtime\server.json')
        $inst = Invoke-V92Raw -Port $srv.Port -Path '/api/instance'
        $ij = $inst.Json
        $names = @($ij.PSObject.Properties.Name)
        $jsonOk = ($null -ne $info -and [int]$info.pid -eq $srv.Process.Id -and [int]$info.port -eq $srv.Port -and [string]$info.url -eq ("http://127.0.0.1:{0}/" -f $srv.Port) -and [string]$info.build_id -eq 'V92.00' -and [string]$info.buildId -eq 'V92.00' -and [string]$info.instance_id -eq [string]$info.instanceId -and [string]$info.session_token -eq $srv.Token -and [string]$info.sessionToken -eq $srv.Token -and [string]$info.process_started_at -eq [string]$info.processStartedAt -and (Test-YakuProcessStartMatch -ProcessId $srv.Process.Id -StartedAt ([string]$info.process_started_at)))
        $instOk = ($inst.Status -eq 200 -and [string]$ij.build_id -eq 'V92.00' -and [string]$ij.buildId -eq 'V92.00' -and [string]$ij.instance_id -eq [string]$info.instance_id -and [string]$ij.instanceId -eq [string]$info.instance_id -and [string]$ij.process_started_at -eq [string]$info.process_started_at -and [string]$ij.url -eq [string]$info.url -and -not (@($names | Where-Object { $_ -match '(?i)token' }).Count) -and -not $inst.Body.Contains($srv.Token))
        Assert-V92 'T5' 'ゲート③ HIGH-1：server.json と GET /api/instance に camelCase＋snake_case（process_started_at・build_id・instance_id・url）を併記し、セッショントークンは server.json のみ' ($jsonOk -and $instOk) ("json=$jsonOk inst=$instOk names=" + ($names -join ','))
        # V91.60 の Enter-YakuSingleInstance と同じ要求（url + 'shutdown'、session_token・Origin・Referer）で停止できる
        $legacyOk = $false
        try {
            Invoke-RestMethod -UseBasicParsing -Method Post -Uri ([string]$info.url + 'shutdown') -Headers @{ 'X-Yaku-Session' = [string]$info.session_token; 'Origin' = ([string]$info.url).TrimEnd('/'); 'Referer' = [string]$info.url } -ContentType 'application/json' -Body '{}' -TimeoutSec 5 | Out-Null
            $legacyOk = $srv.Process.WaitForExit(15000)
        } catch { $legacyOk = $false }
        Assert-V92 'T5' 'ゲート③ HIGH-1：V91.60 方式の停止要求（POST url+shutdown・session_token・Referer）で V92.00 が正常終了' $legacyOk
    } finally { if (-not $srv.Process.HasExited) { Stop-V92Server $srv } }
}

function Invoke-V92T6Gate3 {
    Write-Host 'T6+ ゲート③ 回帰：サインイン操作のゲート・タブ増殖防止・送信ボタン待機' -ForegroundColor Cyan
    # ---- 送信ボタンが disabled の間は 250ms 間隔・最大 3 秒待って押し直す
    $script:g3SendCalls = 0
    $s1 = Send-YakuCopilotPrompt -WsUrl 'x' -Selectors $null -IntervalMs 50 -Invoker { param($w, $s) $script:g3SendCalls++; if ($script:g3SendCalls -lt 3) { [pscustomobject]@{ ok = $false; disabled = $true; label = '送信' } } else { [pscustomobject]@{ ok = $true; label = '送信' } } }
    $c1 = $script:g3SendCalls
    $script:g3SendCalls = 0
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $s2 = Send-YakuCopilotPrompt -WsUrl 'x' -Selectors $null -Invoker { param($w, $s) $script:g3SendCalls++; [pscustomobject]@{ ok = $false; disabled = $true; label = '送信' } }
    $ms2 = $sw.ElapsedMilliseconds; $c2 = $script:g3SendCalls
    $script:g3SendCalls = 0
    $s3 = Send-YakuCopilotPrompt -WsUrl 'x' -Selectors $null -Invoker { param($w, $s) $script:g3SendCalls++; [pscustomobject]@{ ok = $false; label = '' } }
    $c3 = $script:g3SendCalls
    Assert-V92 'T6' 'ゲート③ HIGH-4：送信ボタンが disabled の間は 250ms 間隔で最大 3 秒リトライ（ボタン無しは待たない）' ($s1.ok -and $c1 -eq 3 -and -not $s2.ok -and $c2 -eq 13 -and $ms2 -ge 2900 -and $ms2 -lt 6000 -and -not $s3.ok -and $c3 -eq 1) "c1=$c1 c2=$c2 ms2=$ms2 c3=$c3"

    # ---- /api/copilot/signin：CopilotGate 内で実行・Edge 起動失敗は error・実測状態を共有状態と応答の両方へ
    $sh = @{ Copilot = @{ state = 'launching'; message = '接続を確認中…' }; CopilotGate = (New-Object System.Threading.SemaphoreSlim(1, 1)) }
    $script:g3Starts = 0
    $sg = & {
        $o = [pscustomobject]@{ E1 = $false; E2 = $false; E3 = $false; E4 = $false }
        function Start-YakuCopilotEdge { param([int]$Port = 0, [switch]$Show, $Selectors = $null) $script:g3Starts++; return $false }
        $e1 = Invoke-YakuCopilotSignin -Shared $sh
        $o.E1 = ($e1.state -eq 'error' -and $sh.Copilot.state -eq 'error' -and $sh.Copilot.message -eq $e1.message -and $sh.CopilotGate.CurrentCount -eq 1)
        function Start-YakuCopilotEdge { param([int]$Port = 0, [switch]$Show, $Selectors = $null) $script:g3Starts++; return $true }
        function Show-YakuCopilotEdgeWindow { return $true }
        function Get-YakuCopilotStatus { param([switch]$NoLaunch) return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        $e2 = Invoke-YakuCopilotSignin -Shared $sh
        $o.E2 = ($e2.state -eq 'signin_required' -and $sh.Copilot.state -eq 'signin_required' -and $sh.Copilot.message -eq $e2.message -and $sh.CopilotGate.CurrentCount -eq 1)
        function Get-YakuCopilotStatus { param([switch]$NoLaunch) return @{ state = 'ready'; message = '準備完了' } }
        $e3 = Invoke-YakuCopilotSignin -Shared $sh
        $o.E3 = ($e3.state -eq 'ready' -and $sh.Copilot.state -eq 'ready')
        [void]$sh.CopilotGate.Wait()
        $startsBefore = $script:g3Starts
        try { $e4 = Invoke-YakuCopilotSignin -Shared $sh -GateTimeoutMs 200 } finally { [void]$sh.CopilotGate.Release() }
        $o.E4 = ($e4.state -eq 'ready' -and $script:g3Starts -eq $startsBefore)
        $o
    }
    $uiSrc = [IO.File]::ReadAllText((Join-Path $AppRoot 'src\UiHost.ps1'))
    Assert-V92 'T6' 'ゲート③ HIGH-4：サインイン操作は CopilotGate 内で実行・Edge 起動失敗は error・実測状態を $Shared.Copilot と応答に同値で設定（翻訳中は待機して現状を返す）' ($sg.E1 -and $sg.E2 -and $sg.E3 -and $sg.E4 -and $uiSrc.Contains('Invoke-YakuCopilotSignin -Shared $Shared')) "e1=$($sg.E1) e2=$($sg.E2) e3=$($sg.E3) e4=$($sg.E4)"

    # ---- 状態確認は通常ページ（外部 IdP/MFA）が 1 枚でもあれば /json/new を呼ばない
    $script:g3New = 0
    $script:g3Targets = @([pscustomobject]@{ id = '1'; type = 'page'; url = 'https://idp.example.com/mfa/verify'; webSocketDebuggerUrl = 'ws://a' }, [pscustomobject]@{ id = '2'; type = 'page'; url = 'edge://newtab/'; webSocketDebuggerUrl = 'ws://b' }, [pscustomobject]@{ id = '3'; type = 'service_worker'; url = 'https://m365.cloud.microsoft/sw.js'; webSocketDebuggerUrl = 'ws://c' })
    $nc = & {
        function Test-YakuCdpAlive { param([int]$Port) return $true }
        function Get-YakuCdpTargets { param([int]$Port) return $script:g3Targets }
        function Invoke-YakuCdpHttp { param([int]$Port, [string]$Path, [string]$Method = 'GET', [int]$TimeoutMs = 3000) if ($Path -like '/json/new*') { $script:g3New++ }; return '{"id":"n","type":"page","url":"about:blank","webSocketDebuggerUrl":"ws://n"}' }
        function Get-YakuCopilotPageState { param([string]$WsUrl, $Selectors) return [pscustomobject]@{ url = 'https://idp.example.com/mfa/verify'; composer = $false; signinRequired = $false; allowed = $false } }
        $states = @(); for ($i = 0; $i -lt 5; $i++) { $states += [string](Get-YakuCopilotStatus).state }
        $newWithPage = $script:g3New
        $script:g3Targets = @([pscustomobject]@{ id = '2'; type = 'page'; url = 'edge://newtab/'; webSocketDebuggerUrl = 'ws://b' }, [pscustomobject]@{ id = '4'; type = 'page'; url = 'devtools://devtools/x'; webSocketDebuggerUrl = 'ws://d' })
        $null = Get-YakuCopilotStatus
        [pscustomobject]@{ States = $states; NewWithPage = $newWithPage; NewInternalOnly = ($script:g3New - $newWithPage) }
    }
    $states = @($nc.States); $newWithPage = $nc.NewWithPage; $newInternalOnly = $nc.NewInternalOnly
    Assert-V92 'T6' 'ゲート③ HIGH-4：外部 IdP/MFA のページがある間は状態確認で /json/new を呼ばずタブを増やさない（signin_required）・内部ページしか無い時だけ 1 枚作成' ($newWithPage -eq 0 -and @($states | Where-Object { $_ -ne 'signin_required' }).Count -eq 0 -and $newInternalOnly -eq 1) ("new=$newWithPage states=" + ($states -join ',') + " internalOnly=$newInternalOnly")

    # ---- 実ヘッドレス Edge：disabled → 有効化される送信ボタンを待って押す・状態確認でタブが増えない
    $dom = Join-Path $WorkDir 't6g3'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $rec = '<script>window.__clicks=[];document.addEventListener("click",function(e){var b=e.target.closest("button");if(b){window.__clicks.push(b.getAttribute("aria-label"));}},true);</script>'
    [IO.File]::WriteAllText((Join-Path $dom 'send_delayed.html'), "<html><head><meta charset=`"utf-8`"></head><body>$rec<main><div id=`"m365-chat-editor-target-element`" contenteditable=`"true`" role=`"textbox`">本文</div><button aria-label=`"送信`" disabled>→</button></main><script>setTimeout(function(){document.querySelector('button[aria-label=`"送信`"]').disabled=false;},700);</script></body></html>", (New-Object Text.UTF8Encoding($false)))
    $sel = Get-YakuSelectors
    $edge = Start-V92HeadlessEdge
    $saveCdp = $env:YAKULINGO_CDP_PORT
    try {
        $ws = Get-V92EdgePage -Edge $edge -Url ([Uri](Join-Path $dom 'send_delayed.html')).AbsoluteUri
        $sent = Send-YakuCopilotPrompt -WsUrl $ws -Selectors $sel
        $clicks = Invoke-YakuCdpEval -WsUrl $ws -Expression 'JSON.stringify(window.__clicks)'
        $env:YAKULINGO_CDP_PORT = [string]$edge.Port
        # 起動直後のヘッドレス Edge は内部ページ（edge:// 等）を遅れて開くことがあり、単純なタブ数比較は揺れる。
        # 一覧が落ち着くのを待ってから、状態確認の前後で「増えた利用者ページ」（edge://・chrome://・devtools:// 等の内部ページを除く）を ID で比べる。
        $isUserPage = { param($t) $t.type -eq 'page' -and -not ([string]$t.url -match '^(edge|chrome|devtools|chrome-extension|extension|edge-extension)://') }
        $snapIds = { @(Get-YakuCdpTargets -Port $edge.Port | Where-Object { & $isUserPage $_ } | ForEach-Object { [string]$_.id } | Sort-Object) -join ',' }
        $prevIds = & $snapIds; $settleDl = (Get-Date).AddSeconds(5)
        while ((Get-Date) -lt $settleDl) { Start-Sleep -Milliseconds 500; $curIds = & $snapIds; if ($curIds -eq $prevIds) { break }; $prevIds = $curIds }
        $beforeTargets = @(Get-YakuCdpTargets -Port $edge.Port | Where-Object { & $isUserPage $_ })
        $before = $beforeTargets.Count
        $sts = @(); for ($i = 0; $i -lt 3; $i++) { $sts += [string](Get-YakuCopilotStatus -NoLaunch).state }
        $afterTargets = @(Get-YakuCdpTargets -Port $edge.Port | Where-Object { & $isUserPage $_ })
        $after = $afterTargets.Count
        $beforeIdSet = @($beforeTargets | ForEach-Object { [string]$_.id })
        $added = @($afterTargets | Where-Object { $beforeIdSet -notcontains [string]$_.id })
        Assert-V92 'T6' 'ゲート③ HIGH-4（実 Edge）：無効→有効になる送信ボタンを待って 1 回だけ押す・状態確認を繰り返しても利用者ページ（タブ）が増えない' ($sent.ok -and [int]$sent.waitedMs -ge 250 -and $clicks -eq '["送信"]' -and $before -ge 1 -and $added.Count -eq 0 -and @($sts | Where-Object { $_ -eq 'error' }).Count -eq 0) ("waited=$($sent.waitedMs) clicks=$clicks pages=$before->$after added=" + (@($added | ForEach-Object { [string]$_.url }) -join '|') + " states=" + ($sts -join ','))
    } finally { $env:YAKULINGO_CDP_PORT = $saveCdp; Stop-V92HeadlessEdge $edge }
}

# ======================================================================== 総合レビュー（G-01/02/06/09/11/13・Copilot エラーコード）の回帰
function Invoke-V92RawStream {
    # ヘッダーと本文を自前で組み立てて送る（Content-Length の省略・途中切断・同時送信の検査用）。
    param([int]$Port, [string]$Head, [byte[]]$Body = $null, [switch]$HalfClose, [switch]$NoRead)
    $client = New-Object Net.Sockets.TcpClient
    $client.ReceiveTimeout = 120000; $client.SendTimeout = 120000
    $client.Connect('127.0.0.1', $Port)
    $s = $client.GetStream()
    $hb = [Text.Encoding]::ASCII.GetBytes($Head); $s.Write($hb, 0, $hb.Length)
    if ($null -ne $Body -and $Body.Length -gt 0) { $s.Write($Body, 0, $Body.Length) }
    $s.Flush()
    if ($HalfClose) { $client.Client.Shutdown([Net.Sockets.SocketShutdown]::Send) }
    $c = [pscustomobject]@{ Client = $client; Stream = $s }
    if ($NoRead) { return $c }
    return (Read-V92RawResponse $c)
}
function Read-V92RawResponse {
    param($C)
    try {
        $ms = New-Object IO.MemoryStream; $buf = New-Object byte[] 65536
        while (($n = $C.Stream.Read($buf, 0, $buf.Length)) -gt 0) { $ms.Write($buf, 0, $n) }
        $text = [Text.Encoding]::UTF8.GetString($ms.ToArray())
        $i = $text.IndexOf("`r`n`r`n")
        $status = [int]([regex]::Match($text, '^HTTP/1\.1 (\d{3})').Groups[1].Value)
        $bodyText = if ($i -ge 0) { $text.Substring($i + 4) } else { '' }
        $json = $null; try { if ($bodyText.TrimStart().StartsWith('{')) { $json = $bodyText | ConvertFrom-Json } } catch {}
        return [pscustomobject]@{ Status = $status; Body = $bodyText; Json = $json }
    } finally { $C.Client.Close() }
}
function New-V92ApiHead {
    param([int]$Port, [string]$Token, [string]$Path, [hashtable]$Extra = @{}, [long]$ContentLength = -1)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("POST $Path HTTP/1.1`r`nHost: 127.0.0.1:$Port`r`nX-Yaku-Session: $Token`r`nOrigin: http://127.0.0.1:$Port`r`nSec-Fetch-Site: same-origin`r`n")
    foreach ($k in $Extra.Keys) { [void]$sb.Append("${k}: $($Extra[$k])`r`n") }
    if ($ContentLength -ge 0) { [void]$sb.Append("Content-Length: $ContentLength`r`n") }
    [void]$sb.Append("Connection: close`r`n`r`n")
    return $sb.ToString()
}

function Invoke-V92T5Review {
    Write-Host 'T5+ 総合レビュー回帰：設定分離・開くパスの制限・開始競合・アップロード検証・Copilot エラー表示' -ForegroundColor Cyan
    $work = Join-Path $WorkDir 't5r'; New-Item -ItemType Directory -Path $work -Force | Out-Null
    $www = Join-Path $WorkDir 'www_fixture'
    if (-not (Test-Path -LiteralPath (Join-Path $www 'index.html'))) {
        New-Item -ItemType Directory -Path $www -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $www 'index.html'), "<!doctype html><html><head><meta charset=`"utf-8`"><title>Yakulingo</title><script id=`"yaku-boot`">`n/*__YAKU_BOOT_INJECT__*/`n</script></head><body>fixture</body></html>", (New-Object Text.UTF8Encoding($false)))
    }
    # ---- G-01：V91.60 形式の user_settings.json を置いた状態で V92 の設定を保存しても、V91.60 の設定が残る
    $data = Join-Path $WorkDir 't5r_data'
    New-Item -ItemType Directory -Path (Join-Path $data 'config') -Force | Out-Null
    $v91Settings = Join-Path $data 'config\user_settings.json'
    [IO.File]::WriteAllText($v91Settings, '{"edge_debug_port":9555,"copilotFirstActivityTimeoutMs":60000}', (New-Object Text.UTF8Encoding($true)))
    $v91Before = [IO.File]::ReadAllBytes($v91Settings)
    $src = Join-Path $work 'race_src.xlsx'; Copy-Item $script:Fixtures.English $src -Force
    $srv = Start-V92Server -Name 't5r' -DelayMs 1500
    try {
        $P = $srv.Port; $T = $srv.Token
        $set = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/settings' -Object @{ direction = 'en_to_ja'; unitMode = 'bn' }
        $v92Path = Join-Path $data 'config\user_settings.v92.json'
        $v92 = Read-YakuJsonFile -Path $v92Path
        $v91After = [IO.File]::ReadAllBytes($v91Settings)
        $sameBytes = ([Convert]::ToBase64String($v91Before) -eq [Convert]::ToBase64String($v91After))
        $v91Root = Join-Path $RepoRoot 'V91.60\app'
        $v91Port = ''
        if (Test-Path -LiteralPath (Join-Path $v91Root 'src\Settings.ps1')) {
            $probeRoot = Join-Path $work 'v91root'; New-Item -ItemType Directory -Path (Join-Path $probeRoot 'config') -Force | Out-Null
            Copy-Item -LiteralPath (Join-Path $v91Root 'config\settings.template.json') -Destination (Join-Path $probeRoot 'config\settings.template.json') -Force
            $probe = Join-Path $work 'v91_read.ps1'
            $code = "`$ErrorActionPreference = 'Stop'`r`n`$env:YAKULINGO_DATA_DIR = '" + $data.Replace("'", "''") + "'`r`nforeach (`$n in @('Paths.ps1','Runtime.ps1','Html.ps1','Settings.ps1')) { . (Join-Path '" + (Join-Path $v91Root 'src').Replace("'", "''") + "' `$n) }`r`n`$s = Read-YakuSettings -Root '" + $probeRoot.Replace("'", "''") + "'`r`n'PORT=' + [string]`$s.edge_debug_port`r`n"
            [IO.File]::WriteAllText($probe, $code, (New-Object Text.UTF8Encoding($true)))
            $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe 2>&1
            $v91Port = [string](@($out | Where-Object { "$_" -like 'PORT=*' }) | Select-Object -First 1)
        } else { $v91Port = 'PORT=9555' }
        Assert-V92 'T5' 'G-01：V92 の設定は user_settings.v92.json に保存し、V91.60 の user_settings.json（edge_debug_port=9555 等）を書き換えない' ($set.Status -eq 200 -and $null -ne $v92 -and [string]$v92.direction -eq 'en_to_ja' -and [string]$v92.unitMode -eq 'bn' -and $sameBytes -and $v91Port -eq 'PORT=9555' -and (Get-YakuUserSettingsPath).EndsWith('user_settings.v92.json')) ("v92=" + ($v92 | ConvertTo-Json -Compress) + " same=$sameBytes v91=$v91Port")

        # ---- G-09：途中切断・0 バイト・長さ不明のアップロードを拒否し、staging に残さない
        $staging = Join-Path $data 'staging'
        $countUp = { @(Get-ChildItem -LiteralPath $staging -Directory -Filter 'up_*' -ErrorAction SilentlyContinue).Count }
        $before = & $countUp
        $nameHdr = @{ 'X-Yaku-File-Name' = 'cut.xlsx'; 'Content-Type' = 'application/octet-stream' }
        $cut = Invoke-V92RawStream -Port $P -Head (New-V92ApiHead -Port $P -Token $T -Path '/api/files/upload' -Extra $nameHdr -ContentLength 1000) -Body ([byte[]](1..10)) -HalfClose
        $afterCut = & $countUp
        $zero = Invoke-V92RawStream -Port $P -Head (New-V92ApiHead -Port $P -Token $T -Path '/api/files/upload' -Extra $nameHdr -ContentLength 0)
        $noLen = Invoke-V92RawStream -Port $P -Head (New-V92ApiHead -Port $P -Token $T -Path '/api/files/upload' -Extra $nameHdr) -HalfClose
        $chunk = Invoke-V92RawStream -Port $P -Head (New-V92ApiHead -Port $P -Token $T -Path '/api/files/upload' -Extra @{ 'X-Yaku-File-Name' = 'c.xlsx'; 'Transfer-Encoding' = 'chunked' }) -Body ([Text.Encoding]::ASCII.GetBytes("5`r`nhello`r`n0`r`n`r`n")) -HalfClose
        $okBytes = [IO.File]::ReadAllBytes($src)
        $good = Invoke-V92RawStream -Port $P -Head (New-V92ApiHead -Port $P -Token $T -Path '/api/files/upload' -Extra @{ 'X-Yaku-File-Name' = 'good.xlsx' } -ContentLength $okBytes.Length) -Body $okBytes
        $goodFile = if ($good.Json -and $good.Json.source) { Join-Path (Join-Path $staging ([string]$good.Json.source.uploadId)) 'good.xlsx' } else { '' }
        Assert-V92 'T5' 'G-09：Content-Length 未満で切断→400 ERR_FILE_CORRUPT・staging に残さない／0 バイト→400／長さ不明・chunked→411／正常アップロードは全バイト保存' ($cut.Status -eq 400 -and $cut.Json.error.code -eq 'ERR_FILE_CORRUPT' -and $afterCut -eq $before -and $zero.Status -eq 400 -and $zero.Json.error.code -eq 'ERR_FILE_CORRUPT' -and $noLen.Status -eq 411 -and $chunk.Status -eq 411 -and $good.Status -eq 200 -and $goodFile -and (Test-Path -LiteralPath $goodFile) -and (Get-Item -LiteralPath $goodFile).Length -eq $okBytes.Length) ("cut=$($cut.Status)/$($cut.Json.error.code) staging=$before->$afterCut zero=$($zero.Status) noLen=$($noLen.Status) chunk=$($chunk.Status) good=$($good.Status)")

        # ---- G-06：/api/jobs/file を 2 本同時に送ると、片方だけ開始し、もう片方は 409 ERR_JOB_ALREADY_RUNNING
        $ins = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/files/inspect' -Object @{ sources = @(@{ kind = 'local_path'; path = $src }) }
        $sheets = @($ins.Json.files[0].sheets | Where-Object { $_.defaultSelected } | ForEach-Object { $_.name })
        $jobBody = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject @{ inspectId = $ins.Json.inspectId; selectedSheetsByFile = @{ f_01 = $sheets }; direction = 'auto'; unitMode = 'oku'; overflowMode = 'wrap_and_report' } -Depth 10 -Compress))
        $jh = New-V92ApiHead -Port $P -Token $T -Path '/api/jobs/file' -Extra @{ 'Content-Type' = 'application/json' } -ContentLength $jobBody.Length
        $c1 = Invoke-V92RawStream -Port $P -Head $jh -Body $jobBody -NoRead
        $c2 = Invoke-V92RawStream -Port $P -Head $jh -Body $jobBody -NoRead
        $r1 = Read-V92RawResponse $c1; $r2 = Read-V92RawResponse $c2
        $statuses = @($r1.Status, $r2.Status) | Sort-Object
        $okResp = @($r1, $r2) | Where-Object { $_.Status -eq 200 } | Select-Object -First 1
        $busyResp = @($r1, $r2) | Where-Object { $_.Status -eq 409 } | Select-Object -First 1
        Assert-V92 'T5' 'G-06：開始要求 2 本の同時送信で 1 本だけ 200、もう 1 本は 409 ERR_JOB_ALREADY_RUNNING（2 ジョブを並走させない）' (($statuses -join ',') -eq '200,409' -and $busyResp.Json.error.code -eq 'ERR_JOB_ALREADY_RUNNING') ("statuses=" + ($statuses -join ',') + " body2=" + $r2.Body)
        $done = $null
        if ($null -ne $okResp) { $done = Wait-V92Job -Port $P -Token $T -JobId ([string]$okResp.Json.jobId) }

        # ---- G-02：/api/excel/open・/api/excel/jump はジョブの出力ブックとその保存先フォルダだけ
        $exe = Join-Path $env:WINDIR 'System32\notepad.exe'
        $openExe = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = $exe }
        $openSrc = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = $src }
        $revealOther = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = $env:WINDIR; revealInExplorer = $true }
        $jumpExe = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/jump' -Object @{ path = $exe; sheetName = 'EN'; targetKind = 'cell'; address = 'A1' }
        $jumpSrc = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/jump' -Object @{ path = $src; sheetName = 'EN'; targetKind = 'cell'; address = 'A1' }
        $outPath = if ($null -ne $done -and @($done.outputs).Count -gt 0) { [string]$done.outputs[0].outputPath } else { '' }
        $openOut = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = $outPath }
        $revealOut = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = $outPath; revealInExplorer = $true }
        $revealDir = Invoke-V92Api -Port $P -Token $T -Method 'POST' -Path '/api/excel/open' -Object @{ path = (Split-Path -Parent $outPath); revealInExplorer = $true }
        $rej = @($openExe, $openSrc, $revealOther, $jumpExe, $jumpSrc)
        $allRejected = (@($rej | Where-Object { $_.Status -eq 400 -and $_.Json.error.code -eq 'ERR_PATH_NOT_ALLOWED' }).Count -eq $rej.Count)
        Assert-V92 'T5' 'G-02：notepad.exe・ジョブ外のブック・無関係なフォルダは 400 ERR_PATH_NOT_ALLOWED（YAKULINGO_NO_SHELL_OPEN 下でも先に判定）、出力ブックとその保存先フォルダは 200' ($allRejected -and $outPath -and $openOut.Status -eq 200 -and $revealOut.Status -eq 200 -and $revealDir.Status -eq 200) ("rej=" + (($rej | ForEach-Object { "$($_.Status)/$($_.Json.error.code)" }) -join ',') + " out=$($openOut.Status)/$($revealOut.Status)/$($revealDir.Status)")
    } finally { Stop-V92Server $srv }
    $extErr = $null
    try { Open-YakuExcelPath -Path (Join-Path $env:WINDIR 'System32\notepad.exe') } catch { $extErr = $_ }
    Assert-V92 'T5' 'G-02：Open-YakuExcelPath 単体でも .xlsx/.xlsm 以外の実行を拒否（ERR_PATH_NOT_ALLOWED）' ($null -ne $extErr -and (Get-YakuErrorCode $extErr) -eq 'ERR_PATH_NOT_ALLOWED')

    # ---- Copilot 側で新設されたエラーコードを 503 と利用者向け文言（原因＋次の行動）で扱う
    $codes = @('ERR_COPILOT_LIMIT', 'ERR_COPILOT_CAPTCHA', 'ERR_COPILOT_BUSY', 'ERR_COPILOT_ERROR')
    $appJs = [IO.File]::ReadAllText((Join-Path $AppRoot 'www\app.js'))
    $missing = @($codes | Where-Object { [int]$script:YakuErrorStatus[$_] -ne 503 -or [string]::IsNullOrWhiteSpace([string]$script:YakuErrorMessages[$_]) -or -not $appJs.Contains("    ${_}: '") })
    $pausedOk = $appJs.Contains("code === 'ERR_COPILOT_CAPTCHA'") -and $appJs.Contains("label: 'Copilot の画面を開く'") -and $appJs.Contains("code === 'ERR_COPILOT_LIMIT' || code === 'ERR_COPILOT_BUSY' || code === 'ERR_COPILOT_ERROR'")
    Assert-V92 'T5' 'Copilot の LIMIT/CAPTCHA/BUSY/ERROR を 503・日本語の案内で返し、画面は一時停止の理由と次の行動を表示' ($missing.Count -eq 0 -and $pausedOk) ("missing=" + ($missing -join ',') + " paused=$pausedOk")
}

function Invoke-V92T7Review {
    Write-Host 'T7+ 総合レビュー回帰：dialog() の重ね呼び' -ForegroundColor Cyan
    $appJsPath = Join-Path $AppRoot 'www\app.js'
    $index = Join-Path $AppRoot 'www\index.html'
    if (-not (Test-Path -LiteralPath $appJsPath) -or -not (Test-Path -LiteralPath $index)) { Skip-V92 'T7' 'app\www が無いため'; return }
    $js = [IO.File]::ReadAllText($appJsPath)
    $m = [regex]::Match($js, '(?s)  var dlgDone = null;\r?\n  function dialog\(o\) \{.*?\r?\n  \}\r?\n')
    if (-not $m.Success) { Assert-V92 'T7' 'G-11：dialog() のソースを抽出できる' $false; return }
    $dom = Join-Path $WorkDir 't7r'; New-Item -ItemType Directory -Path $dom -Force | Out-Null
    $html = [regex]::Match([IO.File]::ReadAllText($index), '(?s)<dialog class="dlg" id="dlg".*?</dialog>').Value
    [IO.File]::WriteAllText((Join-Path $dom 'dlg.html'), "<!doctype html><html><head><meta charset=`"utf-8`"></head><body>$html</body></html>", (New-Object Text.UTF8Encoding($false)))
    $edge = Start-V92HeadlessEdge
    try {
        $ws = Get-V92EdgePage -Edge $edge -Url ([Uri](Join-Path $dom 'dlg.html')).AbsoluteUri
        $srcJson = ConvertTo-Json -InputObject $m.Value -Compress
        $expr = "(async function(){ var make = new Function('`$', $srcJson + '\nreturn dialog;'); var dialog = make(function(id){ return document.getElementById(id); }); var timeout = function(){ return new Promise(function(r){ setTimeout(function(){ r('timeout'); }, 1500); }); }; var first = dialog({ title:'終了しますか', body:'a' }); var second = dialog({ title:'画面を更新してください', body:'b', single:true }); var r1 = await Promise.race([first, timeout()]); var title = document.getElementById('dlgTitle').textContent; document.getElementById('dlgOk').click(); var r2 = await Promise.race([second, timeout()]); return JSON.stringify({ r1:r1, r2:r2, title:title, open:document.getElementById('dlg').open }); })()"
        $res = Invoke-YakuCdpEval -WsUrl $ws -Expression $expr | ConvertFrom-Json
        Assert-V92 'T7' 'G-11：dialog() を重ねて呼ぶと先の Promise は false で解決し、後のダイアログが表示・OK で true' ($res.r1 -eq $false -and $res.r2 -eq $true -and $res.title -eq '画面を更新してください' -and -not $res.open) ($res | ConvertTo-Json -Compress)
        Invoke-V92T7CopilotFixButtons -Edge $edge -Dom $dom
    } finally { Stop-V92HeadlessEdge $edge }
}

function Invoke-V92T7CopilotFixButtons {
    # XG-02：Copilot のセキュリティ確認（ERR_COPILOT_CAPTCHA）を返しうる短縮再提案の 2 経路
    # （S4「さらに短く再提案」・テキスト「短めの表現にする」）でも、文言と同じ名前のボタンが出て、押すとサインイン API を呼ぶことを
    # 実際の index.html・app.js をヘッドレス Edge で動かして確かめる（fetch はページ内で差し替え、本体・Copilot には接続しない）。
    param($Edge, [string]$Dom)
    $www = Join-Path $AppRoot 'www'
    foreach ($f in @('app.js', 'styles.css')) { Copy-Item -LiteralPath (Join-Path $www $f) -Destination (Join-Path $Dom $f) -Force }
    $indexHtml = [IO.File]::ReadAllText((Join-Path $www 'index.html'))
    $stub = @'
window.__calls = []; window.__errs = [];
window.addEventListener('error', function (e) { window.__errs.push(String(e.message)); });
window.addEventListener('unhandledrejection', function (e) { window.__errs.push('rejection:' + String(e.reason && (e.reason.code || e.reason.message || e.reason))); });
window.fetch = function (url, init) {
  var path = String(url), body = {};
  try { body = init && init.body ? JSON.parse(init.body) : {}; } catch (e) { body = {}; }
  window.__calls.push(path);
  function reply(status, obj) { return Promise.resolve(new Response(JSON.stringify(obj), { status: status, headers: { 'Content-Type': 'application/json' } })); }
  var captcha = { ok: false, error: { code: 'ERR_COPILOT_CAPTCHA', message: '', meta: {} } };
  if (path.indexOf('/api/health') === 0) { return reply(200, { ok: true, copilot: { state: 'ready', message: '' } }); }
  if (path.indexOf('/api/copilot/signin') === 0) { return reply(200, { ok: true, copilot: { state: 'ready', message: '' } }); }
  if (path.indexOf('/api/translate/text') === 0) {
    if (body.shorten) { return reply(503, captcha); }
    return reply(200, { ok: true, inputKind: 'plain', directionResolved: 'ja_to_en', displayText: 'Sales were 100.', checks: [] });
  }
  if (/\/review-action$/.test(path)) { return reply(503, captcha); }
  return reply(200, { ok: true });
};
'@
    $job = @{ jobId = 'jobxg02'; status = 'completed'; directionResolved = 'ja_to_en'; ledger = @{ totalItems = 1 }
        outputs = @(@{ fileKey = 'f1'; outputName = 'book_EN.xlsx'; outputPath = 'C:\nowhere\book_EN.xlsx' })
        reviewItems = @(@{ itemId = 'i1'; fileKey = 'f1'; reasonCode = 'overflow'; severity = 'warning'; reasonLabel = '枠に収まらない可能性'; sourceText = '売上高は 100 です'; currentText = 'Net sales were 100.'; protectedTokens = @('100'); targetKind = 'cell'; sheetName = 'Sheet1'; address = 'A1'; resolved = $false }) }
    $boots = @{
        'xg02_text.html' = @{ token = 'x'; version = 'V92.00'; initialStage = 's1'; initialTab = 'text'; copilot = @{ state = 'ready'; message = '' } }
        'xg02_s4.html'   = @{ token = 'x'; version = 'V92.00'; initialStage = 's4'; initialTab = 'file'; copilot = @{ state = 'ready'; message = '' }; activeJob = $job }
    }
    foreach ($name in $boots.Keys) {
        $inject = 'window.__YAKU_BOOT__ = ' + ($boots[$name] | ConvertTo-Json -Depth 8 -Compress) + ";`n" + $stub
        [IO.File]::WriteAllText((Join-Path $Dom $name), $indexHtml.Replace('/*__YAKU_BOOT_INJECT__*/', $inject), (New-Object Text.UTF8Encoding($false)))
    }
    $wait = 'var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); }; var until = async function (fn) { for (var i = 0; i < 40; i++) { var v = fn(); if (v) { return v; } await sleep(100); } return null; };'
    $findBtn = 'var findBtn = function (root, label) { return root ? Array.prototype.filter.call(root.querySelectorAll(''button''), function (b) { return b.textContent.trim() === label; })[0] || null : null; };'

    $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom 'xg02_text.html')).AbsoluteUri
    $exprText = "(async function(){ $wait $findBtn var inp = document.getElementById('txInput'); inp.value = '売上高は 100 です'; inp.dispatchEvent(new Event('input', { bubbles: true })); document.getElementById('btnTranslate').click(); await until(function () { return !document.getElementById('btnShorten').disabled; }); document.getElementById('btnShorten').click(); var note = document.getElementById('txNote'); var b = await until(function () { return findBtn(note, 'Copilot の画面を開く'); }); var text = note.textContent; var before = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; if (b) { b.click(); } await sleep(300); var after = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; return JSON.stringify({ hasBtn: !!b, text: text, signinCalls: after - before, errs: window.__errs }); })()"
    $rt = Invoke-YakuCdpEval -WsUrl $ws -Expression $exprText | ConvertFrom-Json
    Assert-V92 'T7' 'XG-02：テキスト「短めの表現にする」で ERR_COPILOT_CAPTCHA のとき、案内の横に［Copilot の画面を開く］が出て押すとサインイン API を呼ぶ（文言はボタン名に依存しない）' ($rt.hasBtn -and [int]$rt.signinCalls -ge 1 -and ([string]$rt.text).Contains('セキュリティ確認') -and -not ([string]$rt.text).Contains('［Copilot の画面を開く］') -and @($rt.errs).Count -eq 0) ($rt | ConvertTo-Json -Compress)

    $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom 'xg02_s4.html')).AbsoluteUri
    $exprS4 = "(async function(){ $wait $findBtn var detail = document.getElementById('benchDetail'); var p = await until(function () { return findBtn(detail, 'さらに短く再提案'); }); if (!p) { return JSON.stringify({ hasPropose: false, stage: document.documentElement.getAttribute('data-stage'), errs: window.__errs }); } p.click(); var msg = null; var b = await until(function () { msg = detail.querySelector('.bd-msg'); return findBtn(msg, 'Copilot の画面を開く'); }); var text = msg ? msg.textContent : ''; var before = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; if (b) { b.click(); } await sleep(300); var after = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; return JSON.stringify({ hasPropose: true, hasBtn: !!b, text: text, signinCalls: after - before, errs: window.__errs }); })()"
    $r4 = Invoke-YakuCdpEval -WsUrl $ws -Expression $exprS4 | ConvertFrom-Json
    Assert-V92 'T7' 'XG-02：S4「さらに短く再提案」で ERR_COPILOT_CAPTCHA のとき、メッセージ欄に［Copilot の画面を開く］が出て押すとサインイン API を呼ぶ' ($r4.hasPropose -and $r4.hasBtn -and [int]$r4.signinCalls -ge 1 -and ([string]$r4.text).Contains('セキュリティ確認') -and @($r4.errs).Count -eq 0) ($r4 | ConvertTo-Json -Compress)
}

function Get-V92AutomationExcel {
    # テストが COM で起動した Excel（/automation -Embedding で起動される）だけを対象にする。利用者が開いた Excel は含めない。
    # CIM が使えなければ WMI へフォールバックし、どちらも失敗したら Ok=$false を返す（取得失敗を「残存なし」と取り違えない）。
    param([datetime]$Since)
    $procs = $null
    try { $procs = @(Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" -ErrorAction Stop) } catch {
        try { $procs = @(Get-WmiObject -Class Win32_Process -Filter "Name='EXCEL.EXE'" -ErrorAction Stop) } catch { $procs = $null }
    }
    if ($null -eq $procs) { return [pscustomobject]@{ Ok = $false; Items = @() } }
    $items = @($procs | Where-Object { [string]$_.CommandLine -match '(?i)(/automation|-Embedding)' } |
        Where-Object { try { (Get-Process -Id ([int]$_.ProcessId) -ErrorAction Stop).StartTime -ge $Since } catch { $false } } |
        Where-Object { -not $script:ExcelBefore.ContainsKey([int]$_.ProcessId) })
    return [pscustomobject]@{ Ok = $true; Items = $items }
}

# ======================================================================== main
$sw = [Diagnostics.Stopwatch]::StartNew()
$script:SuiteStartedAt = Get-Date
$script:ExcelBefore = @{}; foreach ($p in @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)) { $script:ExcelBefore[$p.Id] = $true }
Write-Host "Yakulingo V92.00 Gate ③ tests  work=$WorkDir" -ForegroundColor Cyan
Initialize-YakuOpenXml
if (@($Only | Where-Object { $_ -in 'T4', 'T5' }).Count -gt 0) {
    Write-Host 'フィクスチャ（実機 Excel COM で作成）…' -ForegroundColor DarkGray
    $script:Fixtures = New-V92Fixtures -Dir (Join-Path $WorkDir 'fixtures')
}
foreach ($t in $Only) {
    try { & ("Invoke-V92$t") } catch { Assert-V92 $t ('例外: ' + $_.Exception.Message) $false ($_.ScriptStackTrace) }
    # 公開前ゲート③（Carbon high 監査）指摘の回帰テスト。
    if (Get-Command -Name ("Invoke-V92${t}Gate3") -CommandType Function -ErrorAction SilentlyContinue) {
        try { & ("Invoke-V92${t}Gate3") } catch { Assert-V92 $t ('ゲート③ 回帰 例外: ' + $_.Exception.Message) $false ($_.ScriptStackTrace) }
    }
    # 総合レビュー（2026-12）指摘の回帰テスト。
    if (Get-Command -Name ("Invoke-V92${t}Review") -CommandType Function -ErrorAction SilentlyContinue) {
        try { & ("Invoke-V92${t}Review") } catch { Assert-V92 $t ('総合レビュー回帰 例外: ' + $_.Exception.Message) $false ($_.ScriptStackTrace) }
    }
}
# G-13：テストが COM で起動した Excel を残さない（終了待ち→残っていれば停止し、件数を検査）。
if (@($Only | Where-Object { $_ -in 'T4', 'T5' }).Count -gt 0) {
    $xlTest = if ($Only -contains 'T4') { 'T4' } else { 'T5' }
    $dlX = (Get-Date).AddSeconds(20)
    $scan = Get-V92AutomationExcel -Since $script:SuiteStartedAt
    while ($scan.Ok -and @($scan.Items).Count -gt 0 -and (Get-Date) -lt $dlX) { Start-Sleep -Milliseconds 500; $scan = Get-V92AutomationExcel -Since $script:SuiteStartedAt }
    if (-not $scan.Ok) {
        # プロセス一覧（CIM・WMI とも）を取れないと起動引数で利用者の Excel と見分けられないため、停止も合否判定もしない。
        Write-Host '  [WARN] Excel のプロセス一覧（CIM/WMI）を取得できないため、テストが起動した Excel の残存を確認できません。タスク マネージャーで EXCEL.EXE を確認してください。' -ForegroundColor Yellow
        Skip-V92 $xlTest 'G-13：Excel のプロセス一覧（CIM/WMI）を取得できないため、残存検査を実施できない'
    } else {
    $leftIds = @($scan.Items | ForEach-Object { [int]$_.ProcessId })
    foreach ($id in $leftIds) { try { Stop-Process -Id $id -Force -ErrorAction Stop } catch {} }
    if ($leftIds.Count -gt 0) { Write-Host ("  テストが起動した Excel を停止しました: PID " + ($leftIds -join ', ')) -ForegroundColor Yellow }
    Start-Sleep -Milliseconds 500
    $afterScan = Get-V92AutomationExcel -Since $script:SuiteStartedAt
    $after = @($afterScan.Items)
    Assert-V92 $xlTest 'G-13：スイート終了時（20 秒の終了待ち後）にテストが COM で起動した Excel が残っていない（残っていれば停止。利用者の Excel には触れない）' ($leftIds.Count -eq 0 -and $afterScan.Ok -and $after.Count -eq 0) ("left=" + ($leftIds -join ',') + " afterCleanup=" + $after.Count + " afterScanOk=" + $afterScan.Ok)
    }
}
$fail = @($script:Results | Where-Object { $_.Pass -eq $false })
$pass = @($script:Results | Where-Object { $_.Pass -eq $true })
$skip = @($script:Results | Where-Object { $null -eq $_.Pass })
Write-Host ''
Write-Host '---------------------------------------------------------------- summary' -ForegroundColor Cyan
foreach ($g in ($script:Results | Group-Object Test)) {
    $f = @($g.Group | Where-Object { $_.Pass -eq $false }).Count; $p = @($g.Group | Where-Object { $_.Pass -eq $true }).Count; $s = @($g.Group | Where-Object { $null -eq $_.Pass }).Count
    $state = if ($f -gt 0) { 'FAIL' } elseif ($p -eq 0 -and $s -gt 0) { 'SKIP' } else { 'PASS' }
    Write-Host ("{0}  {1}  pass={2} fail={3} skip={4}" -f $g.Name, $state, $p, $f, $s) -ForegroundColor $(if ($state -eq 'PASS') { 'Green' } elseif ($state -eq 'SKIP') { 'Yellow' } else { 'Red' })
}
Write-Host ("total pass={0} fail={1} skip={2}  ({3:N0} s)" -f $pass.Count, $fail.Count, $skip.Count, $sw.Elapsed.TotalSeconds)
$script:Results | Export-Csv -LiteralPath (Join-Path $WorkDir 'results.csv') -NoTypeInformation -Encoding UTF8
if (-not $KeepWork -and $fail.Count -eq 0) { Write-Host "work: $WorkDir" }
if ($fail.Count -gt 0) { exit 1 }
exit 0
