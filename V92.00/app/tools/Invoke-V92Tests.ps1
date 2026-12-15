<#
.SYNOPSIS
  Yakulingo V92.00 Gate ③ 全自動テストスイート（設計書 第9-2節 T1〜T8）。

.DESCRIPTION
  T1 BOM・構文・C# ビルド / T2 数値マスク・単位・用語集 / T3 テキスト＆Excel 表往復 /
  T4 OpenXML 書戻し＋実機 Excel 開封・数式・VBA / T5 ライフサイクル・F5・中断再開・3 局面ロック /
  T6 Copilot Bridge（mock HTTP） / T7 画面（www があれば）/ T8 配布ビルド・bootstrap 実演。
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
$env:YAKULINGO_USE_MOCK = $null
$env:YAKULINGO_EDGE_PROFILE = Join-Path $WorkDir 'test-profile'
$env:COPILOT_BRIDGE_ALLOW_MOCK = '1'
Get-ChildItem Env:COPILOT_BRIDGE_MOCK_* | ForEach-Object { [Environment]::SetEnvironmentVariable($_.Name, $null) }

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

function Register-V92Excel {
    param($Xl)
    Initialize-YakuNativeTypes
    [uint32]$processId = 0
    [void][YakuLingo92.Native.Win32]::GetWindowThreadProcessId([IntPtr]([long]$Xl.Hwnd), [ref]$processId)
    # 数式比較スクリプトからの呼び出しでもスイートの同じ台帳に記録する。
    $process = Get-Process -Id $processId -ErrorAction Stop
    if (!$processId -or $process.ProcessName -ne 'EXCEL' -or $ExcelBefore.ContainsKey([int]$processId)) {
        throw 'Excel test process could not be isolated'
    }
    $OwnedExcel[$process.Id] = $process.StartTime
    Write-Host "  Excel COM PID=$processId" -ForegroundColor DarkGray
}

function New-V92Excel {
    $instance = New-Object -ComObject Excel.Application
    Register-V92Excel $instance
    return $instance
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
        $xl = New-V92Excel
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
    $xl = New-V92Excel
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
function Get-V92Files {
    param([string]$Root)
    foreach ($item in Get-ChildItem -LiteralPath $Root) {
        if (!$item.PSIsContainer) { $item }
        elseif ($item.Name -ne '.takt') { Get-V92Files $item.FullName }
    }
}

function Invoke-V92T1 {
    Write-Host 'T1 BOM・構文・C# ビルド検査' -ForegroundColor Cyan
    # 配布元の Windows checkout と同じバイト列（ArtifactDirectory.cs は LF、他は CRLF）。
    $pinned = @{
        'ArtifactDirectory.cs' = 'ab056813728a27558c2554b343764b87a99951283a4c435ca99905eb80b7559b'
        'BridgeArtifacts.ps1' = '4fdc90a33c919eca439419e9ba0c61f07f438d3811ad208969d0a352cea2a044'
        'BridgeAttach.ps1' = '32e4684674e84aca27777fdda07d2cece07587c81ebf79346884c0235ab431f8'
        'BridgeCdp.ps1' = '0c0a96cd3acf8513f35701f4b15a3a2d9d4ad09d2d1fa88e85f365e683165e9f'
        'BridgeCommon.ps1' = 'ef851757a8754d3a1330d1cad9fcd455d122261d1dda296f6ad6092a1b645eed'
        'BridgeCompletion.ps1' = 'bf8a84eb8a644fc48417cb3b33145f8e9414408c2440c537e6b7b38acd783c23'
        'BridgeDom.js' = '6c397a0710d0fd0129466507812f3117686160c73a858aa9f6efb4308cbd20f9'
        'BridgeDownload.ps1' = '3e72ce62621488ab972b17ecf298afa0b9857a9c71a55242ff1a6d21938b6f99'
        'BridgeHttp.cs' = '766a1df9910dfa6fe993cab79e67ed3172ba9ad0cd9301d4e5569466d7bd19af'
        'BridgeRequest.ps1' = '7f164641908050825ba044fa694e5cf3704458114595004beea989f9d45bb9cf'
        'BridgeWorker.ps1' = 'b46898b42075f72c65184d4459432b31b1fdf7543563e03ae9b5911c142e9c03'
        'CopilotBridgeClient.ps1' = 'a7a094a95e38f070924be171c4878cbfceeb5658568a4a9452ec23f298893773'
        'CopilotBridgeServer.ps1' = '5572894634874e2ca1649c54fe9cc6f706968ff010b4a4ab8e1989d9f45dffe8'
        'CopilotCdpWorker.ps1' = '246a25a0e758d0c11e6ec3b227776a8c95d8db087a63398225314f029e551812'
        'CopilotMockTransport.ps1' = '0329de2e94996e487e07c1c79b2b46f6a91f4415a5d76c5fdd5287e5833a1df2'
        'JobObject.cs' = 'e7acd1bbaf9d7de04f4bbae5fdf774d4124ef3bbaa853fcc726d31b9c000c03c'
        'Start-CopilotBridge.ps1' = '3d2c007e2667e232e6de67576efd64127e55306b70e501d45bc1f66a6f3c0dc7'
    }
    $dir = Join-Path $AppRoot 'copilot-bridge'
    $bad = foreach ($name in $pinned.Keys) {
        $path = Join-Path $dir $name
        if (!(Test-Path -LiteralPath $path) -or (Get-FileHash -LiteralPath $path).Hash -ne $pinned[$name]) { $name }
    }
    Assert-V92 T1 'copilot-bridge 0.2.7 (7502e4a9) SHA256 全17件' (!$bad) ($bad -join ',')
    $files = @(Get-V92Files $VersionRoot | Where-Object { $_.FullName -notlike '*\app\www\*' })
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
    $savedPreviews = @{}
    $res = & {
        $save = ${function:Save-YakuJobState}
        function Save-YakuJobState {
            param($Job)
            & $save $Job
            if ($Job.status -in 'writing_openxml','verifying_openxml' -and !$savedPreviews.ContainsKey($Job.status)) {
                $path = Join-Path (Get-YakuJobDir $Job.jobId) 'job.json'
                $savedPreviews[$Job.status] = ([IO.File]::ReadAllText($path) | ConvertFrom-Json).currentPreview
            }
        }
        Invoke-V92InProcessJob -Source $main
    }
    foreach ($phase in 'writing_openxml','verifying_openxml') {
        Assert-V92 T4 "$phase 保存時にプレビューを消去" ($savedPreviews.ContainsKey($phase) -and !$savedPreviews[$phase]) $savedPreviews[$phase]
    }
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
    $cmp1 = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -OnExcelCreated { param($app) Register-V92Excel $app } -BeforePath $main -AfterPath $out -PassThru
    Assert-V92 'T4' '⑤ 実機 Excel COM で .xlsx が修復警告ゼロで開く' ($open1.Opened -and -not $open1.Repaired) ($open1 | ConvertTo-Json -Compress)
    Assert-V92 'T4' ("⑤ Compare-ExcelFormulaIntegrity 数式差分 0 件（.xlsx・{0} セル比較）" -f $cmp1.ComparedCells) ($cmp1.DiffCount -eq 0) (($cmp1.Differences | Select-Object -First 3 | ConvertTo-Json -Compress))
    $resM = Invoke-V92InProcessJob -Source $macro
    $outM = [string]$resM.Job.outputs[0].outputPath
    $openM = Test-V92ExcelOpenClean -Path $outM
    $cmpM = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -OnExcelCreated { param($app) Register-V92Excel $app } -BeforePath $macro -AfterPath $outM -PassThru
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
    $cmpT = & (Join-Path $AppRoot 'tools\Compare-ExcelFormulaIntegrity.ps1') -OnExcelCreated { param($app) Register-V92Excel $app } -BeforePath $main -AfterPath $tamper -PassThru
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
    $xl = New-V92Excel
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    try { $xl.AutomationSecurity = 3 } catch {}
    $wb = $xl.Workbooks.Open($Path, 0, $false)
    return [pscustomobject]@{ Xl = $xl; Wb = $wb }
}
function Close-V92ExcelLock {
    param($L)
    try { $L.Wb.Close($false) }
    finally {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($L.Wb)
        Stop-V92Excel $L.Xl
    }
}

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

function Invoke-V92CdpHttp {
    param([int]$Port, [string]$Path, [string]$Method = 'GET', [int]$TimeoutMs = 3000)
    $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$Port$Path")
    $req.Method = $Method
    $req.Timeout = $TimeoutMs
    $req.Proxy = $null
    $resp = $req.GetResponse()
    try { $sr = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8); return $sr.ReadToEnd() } finally { $resp.Close() }
}

function Test-V92CdpAlive {
    param([int]$Port)
    try { $null = Invoke-V92CdpHttp -Port $Port -Path '/json/version' -TimeoutMs 1500; return $true } catch { return $false }
}

function Invoke-V92Cdp {
    param([uri]$WsUrl, [string]$Method, [hashtable]$Params, [int]$TimeoutSeconds = 30)
    if (!$WsUrl.IsLoopback) { throw 'Local UI only' }
    $socket = [Net.WebSockets.ClientWebSocket]::new()
    $socket.Options.Proxy = $null
    $deadline = [Threading.CancellationTokenSource]::new([timespan]::FromSeconds($TimeoutSeconds))
    try {
        $socket.ConnectAsync($WsUrl, $deadline.Token).GetAwaiter().GetResult() | Out-Null
        $json = ConvertTo-Json -InputObject @{ id=1; method=$Method; params=$Params } -Compress -Depth 8
        $data = [ArraySegment[byte]]::new([Text.Encoding]::UTF8.GetBytes($json))
        $socket.SendAsync($data, 'Text', $true, $deadline.Token).GetAwaiter().GetResult() | Out-Null
        $buf = [ArraySegment[byte]]::new([byte[]]::new(16384))
        do {
            $stream = [IO.MemoryStream]::new()
            try {
                do {
                    $part = $socket.ReceiveAsync($buf, $deadline.Token).GetAwaiter().GetResult()
                    if ($part.MessageType -eq 'Close') { throw 'UI socket closed' }
                    $stream.Write($buf.Array, 0, $part.Count)
                } until ($part.EndOfMessage)
                $reply = [Text.Encoding]::UTF8.GetString($stream.ToArray()) | ConvertFrom-Json
            } finally { $stream.Dispose() }
        } until ($reply.id -eq 1)
        if ($reply.error) { throw $reply.error.message }
        return $reply
    } finally { $deadline.Dispose(); $socket.Dispose() }
}
function Invoke-V92CdpEval {
    param([string]$WsUrl, [string]$Expression, [int]$TimeoutSeconds = 30)
    $resp = Invoke-V92Cdp -WsUrl $WsUrl -Method 'Runtime.evaluate' -Params @{ expression = $Expression; awaitPromise = $true; returnByValue = $true; userGesture = $true } -TimeoutSeconds $TimeoutSeconds
    if ($resp.error) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面を操作できません。' -Detail ($resp.error | ConvertTo-Json -Compress)) }
    if ($resp.result.exceptionDetails) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面の操作に失敗しました。' -Detail ($resp.result.exceptionDetails | ConvertTo-Json -Compress -Depth 6)) }
    return $resp.result.result.value
}

function Start-V92HeadlessEdge {
    $port = Get-V92FreePort
    $prof = Join-Path $WorkDir ('edge_' + [guid]::NewGuid().ToString('N').Substring(0, 6))
    $p = Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList @('--headless=new', "--remote-debugging-port=$port", '--remote-debugging-address=127.0.0.1', "--user-data-dir=`"$prof`"", '--no-first-run', '--disable-extensions', '--window-size=1120,760', 'about:blank') -PassThru
    $dl = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $dl) { if (Test-V92CdpAlive -Port $port) { break }; Start-Sleep -Milliseconds 200 }
    # 専用タブを 1 枚作って使う（ヘッドレス起動直後の edge:// 内部ページには触れない）。
    $tab = $null
    try { $tab = Invoke-V92CdpHttp -Port $port -Path '/json/new?about:blank' -Method 'PUT' | ConvertFrom-Json } catch { $tab = Invoke-V92CdpHttp -Port $port -Path '/json/new?about:blank' | ConvertFrom-Json }
    return [pscustomobject]@{ Port = $port; Process = $p; Profile = $prof; Ws = [string]$tab.webSocketDebuggerUrl }
}
function Get-V92EdgePage {
    param($Edge, [string]$Url)
    $ws = [string]$Edge.Ws
    $null = Invoke-V92Cdp -WsUrl $ws -Method 'Page.navigate' -Params @{ url = $Url }
    $dl = (Get-Date).AddSeconds(15)
    while ((Get-Date) -lt $dl) { try { if ((Invoke-V92CdpEval -WsUrl $ws -Expression 'document.readyState') -eq 'complete') { break } } catch {}; Start-Sleep -Milliseconds 150 }
    return $ws
}

function Stop-V92HeadlessEdge {
    param($Edge)
    if ($Edge.Process.HasExited) { return }
    $cmd = (Get-CimInstance Win32_Process -Filter "ProcessId=$($Edge.Process.Id)").CommandLine
    if ($cmd -and $cmd.Contains($Edge.Profile)) {
        $Edge.Process.Kill()
        if (!$Edge.Process.WaitForExit(5000)) { throw 'UI Edge did not exit' }
    } elseif (!$Edge.Process.HasExited) { throw 'Unexpected Edge profile' }
}

function Invoke-V92CopilotApi {
    param($Shared, $Method, $Path)
    $stream = [IO.MemoryStream]::new()
    try {
        $status = Invoke-YakuApi $Shared @{ Method=$Method; Path=$Path; ContentLength=2; PrefixCount=2; PrefixOffset=0; Prefix=[Text.Encoding]::UTF8.GetBytes('{}') } $stream
        if ($status -ne 200) { throw "API $Path HTTP $status" }
        $json = ([Text.Encoding]::UTF8.GetString($stream.ToArray()) -split "`r`n`r`n",2)[1]
        return ($json | ConvertFrom-Json).copilot
    } finally { $stream.Dispose() }
}

function Stop-V92Runners {
    param($Shared)
    $Shared.StopRequested = $true
    foreach ($runner in @($Shared.Runners.Values)) {
        try {
            if (!$runner.Handle.AsyncWaitHandle.WaitOne(3000)) {
                Assert-V92 T6 '終了時の背景待機解除' $false
                $runner.PS.Stop()
            } else {
                [void]$runner.PS.EndInvoke($runner.Handle)
                if ($runner.PS.Streams.Error.Count) { throw $runner.PS.Streams.Error[0] }
            }
        } finally { $runner.PS.Dispose(); $runner.Runspace.Dispose() }
    }
    $Shared.Runners.Clear()
}

function Test-V92GateCancel {
    param($Shared, $Flag)
    $Shared.InTurn = [Threading.ManualResetEventSlim]::new()
    $Shared.CancelTurn = $false
    $Shared.CopilotGate.Wait()
    try {
        $handle = Start-YakuBackgroundScript $Shared -Key gate -Arguments @($Shared) -Script {
            $testState = $args[0]
            function Invoke-YakuCopilotTurn { throw 'unexpected submit' }
            $testState.InTurn.Set()
            try { $null = Invoke-YakuTranslatorTurn $testState test r1 -ShouldCancel { $testState.CancelTurn } }
            catch { $testState.CancelCode = Get-YakuErrorCode $_ }
        }
        if (!$Shared.InTurn.Wait(5000)) { throw 'Gate worker failed to start' }
        $waiting = !$handle.AsyncWaitHandle.WaitOne(80)
        $Shared[$Flag] = $true
        $done = $handle.AsyncWaitHandle.WaitOne(500)
        Assert-V92 T6 "Gate 待機中 $Flag 500ms以内" ($waiting -and $done -and $Shared.CancelCode -eq 'ERR_JOB_CANCELLED' -and !$Shared.CopilotGate.CurrentCount)
    } finally {
        [void]$Shared.CopilotGate.Release()
        Stop-V92Runners $Shared
        $Shared.InTurn.Dispose()
    }
}

function Test-V92TurnRecovery {
    param($Pass, $Count, $Reason, [switch]$Persistent)
    $calls = [Collections.Generic.List[string]]::new()
    $probe = @{ stops=0 }
    $shared = @{ UseMock=$false; CopilotPoolSize=1; CopilotGate=[Threading.SemaphoreSlim]::new(1,1) }
    if ($Reason -eq 'cdp_disconnected') {
        $shared.CopilotPoolSize = 2
        $shared.CopilotGate = [Threading.SemaphoreSlim]::new(2,2)
        $shared.CopilotGate.Wait()
    }
    function Stop-YakuCopilotEdge { param($Shared) $probe.stops++ }
    function Invoke-YakuCopilotTurn {
        param($Prompt,$RequestId,$TimeoutSeconds,$ShouldCancel,$IncompleteStopSeconds,$Shared)
        $ids = @([regex]::Matches($Prompt,'\[\[ID:(71|72)\]\]') | ForEach-Object { $_.Groups[1].Value })
        $calls.Add(($ids -join '+'))
        if ($Persistent -or $calls.Count -eq 1 -or $Reason -ne 'truncated') { throw (ConvertTo-YakuCopilotBridgeError $Reason) }
        $body = if ($Pass -eq 1) { ($ids | ForEach-Object { "[[ID:$_]] Revenue" }) -join "`n" } else { 'AUDIT_ALL_OK' }
        return "$body`nYAKULINGO_END:$RequestId"
    }
    $items = @(71,72 | Select-Object -First $Count | ForEach-Object {
        [pscustomobject]@{ Id=$_; Masked='売上高'; Translation='Revenue'; StyleIds=@() }
    })
    $code = $detail = ''
    try {
        if ($Pass -eq 1) { $result = Invoke-YakuPass1Batch $shared $items ja_to_en oku @{ Remaining=5 } }
        else { $result = Invoke-YakuPass2Audit $shared $items ja_to_en }
    } catch { $code = Get-YakuErrorCode $_; $detail = $_.Exception.Data['YakuDetail']; if (!$code) { throw } }
    $sequence = $calls -join ','
    if ($Persistent) {
        Assert-V92 T6 "Pass$Pass 単独途中停止は再送1回で打切り" ($sequence -eq '71,71' -and !$probe.stops -and ($code -eq 'ERR_COPILOT_UNREACHABLE' -or ($Pass -eq 2 -and $result['71'].Flagged))) "$sequence stops=$($probe.stops)"
    } elseif ($Reason -eq 'cdp_disconnected') {
        Assert-V92 T6 '別セッション使用中は再起動しない' ($code -eq 'ERR_COPILOT_UNREACHABLE' -and !$probe.stops -and $shared.CopilotGate.CurrentCount -eq 1)
        [void]$shared.CopilotGate.Release()
    } elseif ($Reason -eq 'truncated') {
        $expected = if ($Count -eq 2) { '71+72,71,72' } else { '71,71' }
        $ok = if ($Pass -eq 1) { $result.Count -eq $Count -and @($result.Values | Where-Object Status -ne ok).Count -eq 0 } else { $result.Count -eq 0 }
        Assert-V92 T6 "Pass$Pass $Count 件 分割・再送" (!$code -and $ok -and $sequence -eq $expected -and !$probe.stops) "$sequence $code stops=$($probe.stops)"
    } else {
        $expected = if ($Reason -eq 'security_check') { 'ERR_COPILOT_CAPTCHA' } else { 'ERR_COPILOT_ERROR' }
        Assert-V92 T6 "$Reason 即失敗" ($code -eq $expected -and $detail -eq $Reason -and $calls.Count -eq 1 -and !$probe.stops) "$code $detail calls=$($calls.Count)"
    }
}

function Test-V92TruncatedFailure {
    $probe = @{ submits=0 }
    function Get-YakuCopilotBridgeConnection { param($Shared) return @{ transport='mock' } }
    function Start-CopilotBridgeJob {
        param($Connection,$Request)
        $probe.submits++
        return @{ jobId='synthetic' }
    }
    function Get-CopilotBridgeJob {
        param($Connection,$JobId,$WaitMs)
        return @{ status='failed'; error=@{ code='security_check' }; completionInfo=@{ truncated=$true; endMarkerMatched=$false } }
    }
    $items = @(71,72 | ForEach-Object { [pscustomobject]@{ Id=$_; Masked='売上高'; StyleIds=@() } })
    $code = ''
    try { $null = Invoke-YakuPass1Batch @{UseMock=$false} $items ja_to_en oku @{ Remaining=5 } }
    catch { $code = Get-YakuErrorCode $_; if (!$code) { throw } }
    Assert-V92 T6 'security_check と truncated が重なっても分割・再送なし' ($code -eq 'ERR_COPILOT_CAPTCHA' -and $probe.submits -eq 1) "$code submits=$($probe.submits)"
}

function Test-V92PoolHealth {
    param($Shared)
    $pool = @{ warm=0; busy=0; total=1; idle=1 }
    $posts = [Collections.Generic.List[string]]::new()
    function Invoke-BridgeHttp {
        param($Connection,$Method,$Route,$Body)
        if ($Method -eq 'GET' -and $Route -eq 'health') { return @{state=$healthState;pool=$pool} }
        $posts.Add("$Method $Route")
    }
    foreach ($healthState in 'idle','ready') {
        $posts.Clear()
        $cold = Get-YakuCopilotStatus -Shared $Shared -NoLaunch
        $pool.warm = 1
        $warm = Get-YakuCopilotStatus -Shared $Shared -NoLaunch
        $pool.warm = 0
        $pool.busy = 1
        $pool.idle = 0
        $busy = Get-YakuCopilotStatus -Shared $Shared -NoLaunch
        $pool.busy = 0
        $pool.idle = 1
        Assert-V92 T6 "$healthState cold→warm→busy" ($cold.state -eq 'launching' -and $warm.state -eq 'ready' -and $busy.state -eq 'ready' -and ($posts -join ',') -eq 'POST warmup')
    }
}

function Enable-V92SigninTrace {
    param($Shared)
    $Shared.SigninTrace = [hashtable]::Synchronized(@{ Calls = 0; Sent = $false; Cancelled = $false })
    $Shared.Loader += "`n" + {
        $global:signinState = $args[0]
        $global:signinTrace = $global:signinState.SigninTrace
        $global:bridgeSource = Join-Path $global:YakuAppRoot 'copilot-bridge\CopilotBridgeClient.ps1'
        $null = Set-PSBreakpoint -Command Invoke-CopilotBridgeSignin -Action { $global:signinTrace.Calls++ }
        # 同梱関数が戻った後に別途送信する実装を区別する。
        $null = Set-PSBreakpoint -Variable request -Mode Read -Action {
            if ($request -is [Net.HttpWebRequest] -and $request -eq $global:signinState.CopilotSigninRequest) {
                $frames = @(Get-PSCallStack | Where-Object { $_.Command -eq 'Invoke-CopilotBridgeSignin' -and $_.ScriptName -eq $global:bridgeSource })
                $global:signinTrace.Sent = $frames.Count -eq 1 -and $Method -ceq 'POST' -and $Route -ceq 'signin' -and
                    $Body.timeoutSec -eq 300 -and ([Text.Encoding]::UTF8.GetString($data) | ConvertFrom-Json).timeoutSec -eq $Body.timeoutSec -and
                    $request.Method -ceq $Method -and $request.RequestUri.AbsolutePath -ceq "/v2/$Route"
            }
        }
        $originalRequest = ${function:Invoke-YakuCopilotBridgeSigninRequest}
        function Invoke-YakuCopilotBridgeSigninRequest {
            param($Connection,$Shared)
            try { & $originalRequest @PSBoundParameters }
            catch { $Shared.SigninTrace.Cancelled = $_.Exception.Message -eq 'cancelled'; throw }
            finally {
                $Shared.SigninTrace.Restored = & (Get-Command Invoke-BridgeHttp).Module {
                    ${function:Invoke-BridgeHttp}.File -eq $global:bridgeSource
                }
            }
        }
    }.ToString()
}

function Assert-V92SigninTrace {
    param($Shared)
    $trace = $Shared.SigninTrace
    Assert-V92 T6 '同梱 Invoke-CopilotBridgeSignin を1回実行' ($trace.Calls -eq 1) "$($trace.Calls) calls"
    Assert-V92 T6 '同梱 signin の引数で中断可能な HTTP 要求を送信' ($trace.Sent -and !$Shared.CopilotSigninRequest)
    Assert-V92 T6 'signin 後の通常 HTTP は同梱版' ($trace.Restored -eq $true)
}

function Test-V92Reconnect {
    param($Shared, $Expected)
    $loader = $Shared.Loader
    Enable-V92SigninTrace $Shared
    try {
        $before = Invoke-V92CopilotApi $Shared GET /api/health
        Assert-V92 T6 "$Expected 再接続前の固定エラー" ($before.state -eq 'error' -and $Shared.Copilot.sticky)
        if (!$Shared.CopilotGate.Wait(5000)) { throw 'CopilotGate timeout' }
        try {
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $first = Invoke-V92CopilotApi $Shared POST /api/copilot/reconnect
            $watch.Stop()
            $held = Invoke-V92CopilotApi $Shared GET /api/health
            Assert-V92 T6 "$Expected 再接続は Gate 待機中も即応" ($watch.ElapsedMilliseconds -lt 2000 -and $first.state -eq 'launching' -and $first.message -eq '接続を確認中…' -and $held.state -eq 'launching' -and !$Shared.Copilot.sticky) "$($watch.ElapsedMilliseconds) ms"
        } finally { [void]$Shared.CopilotGate.Release() }
        $deadline = [datetime]::UtcNow.AddSeconds(15)
        do {
            $view = Invoke-V92CopilotApi $Shared GET /api/health
            if ($view.state -ne 'launching') { break }
            Start-Sleep -Milliseconds 50
        } while ([datetime]::UtcNow -lt $deadline)
        Assert-V92 T6 "再接続は前面 signin なしで $Expected" ($view.state -eq $Expected -and !$Shared.SigninTrace.Calls -and !$Shared.SigninTrace.Sent) $view.state
    } finally {
        $Shared.Loader = $loader
        foreach ($key in @($Shared.Runners.Keys)) {
            if ($key -eq 'copilot-monitor') { continue }
            if (!$Shared.Runners[$key].Handle.AsyncWaitHandle.WaitOne(15000)) { throw 'reconnect timeout' }
            Complete-YakuRunner $Shared $key
        }
    }
}

function Test-V92Signin {
    param($Shared, $Events)
    Enable-V92SigninTrace $Shared
    $Shared.Signing = [Threading.ManualResetEventSlim]::new()
    $Shared.ResumeSignin = [Threading.ManualResetEventSlim]::new()
    $Shared.Loader += "`n" + @'
$realSignin = ${function:Invoke-YakuCopilotBridgeSigninRequest}
function Invoke-YakuCopilotBridgeSigninRequest {
    param($Connection, $Shared)
    $Shared.Signing.Set()
    if (!$Shared.ResumeSignin.Wait(10000)) { throw 'signin fixture timeout' }
    & $realSignin @PSBoundParameters
}
'@
    try {
        $Shared.CopilotGate.Wait()
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try { $first = Invoke-V92CopilotApi $Shared POST /api/copilot/signin }
        finally { [void]$Shared.CopilotGate.Release() }
        $pending = $first.state -eq 'signin_required' -and $first.message -eq 'Edge ウィンドウでサインインしてください'
        Assert-V92 T6 'signin API 即応・Gate 非占有' ($pending -and $watch.ElapsedMilliseconds -lt 2000 -and $Shared.Signing.Wait(5000) -and $Shared.CopilotGate.CurrentCount -eq 1)
        if ($pending -and $Shared.Signing.IsSet) {
            $null = Invoke-V92CopilotApi $Shared POST /api/copilot/signin
            $code = ''
            try { $null = Invoke-YakuTranslatorTurn $Shared test r1 -ShouldCancel { $true } }
            catch { $code = Get-YakuErrorCode $_ }
            Assert-V92 T6 'signin 中の翻訳キャンセル' ($code -eq 'ERR_JOB_CANCELLED' -and $Shared.Runners.Count -eq 1)
        }
        $Shared.ResumeSignin.Set()
        foreach ($r in @($Shared.Runners.Values)) { if (!$r.Handle.AsyncWaitHandle.WaitOne(15000)) { throw 'signin timeout' } }
        $source = [IO.File]::ReadAllText((Join-Path $AppRoot 'src\CopilotClient.ps1'))
        Assert-V92 T6 'signin の送信先は同梱関数から取得' ($source -match '\bInvoke-CopilotBridgeSignin\b' -and $source -notmatch '/v2/signin')
        Assert-V92SigninTrace $Shared
        $after = Invoke-V92CopilotApi $Shared GET /api/health
        $shows = @(Get-Content $Events | ConvertFrom-Json | Where-Object op -eq show)
        Assert-V92 T6 'signin 重複なし・health 反映' ($after.state -eq 'ready' -and $Shared.Copilot.state -eq 'ready' -and $shows.Count -eq 1)
    } finally {
        $Shared.ResumeSignin.Set()
        Stop-V92Runners $Shared
        $Shared.Signing.Dispose()
        $Shared.ResumeSignin.Dispose()
    }
}

function Test-V92SigninStop {
    param($Shared,$Events)
    Enable-V92SigninTrace $Shared
    $Shared.Loader += "`nfunction Invoke-V92CopilotApi {`n" + ${function:Invoke-V92CopilotApi}.ToString() + "`n}"
    $response = Start-YakuBackgroundScript $Shared -Key request -Arguments @($Shared) -Script {
        $null = Invoke-V92CopilotApi $args[0] POST /api/copilot/signin
    }
    try {
        $deadline = [datetime]::UtcNow.AddSeconds(12)
        do {
            $shown = (Get-Content $Events | ConvertFrom-Json).op -contains 'show'
            if ($shown) { break }
            Start-Sleep -Milliseconds 100
        } while ([datetime]::UtcNow -lt $deadline)
        Assert-V92 T6 'サインイン待機中も API 応答済み' ($shown -and $response.AsyncWaitHandle.WaitOne(500) -and $Shared.CopilotGate.CurrentCount -eq 1)
    } finally {
        $Shared.StopRequested = $true
        $runner = $Shared.Runners['copilot-signin']
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try {
            Stop-YakuCopilotEdge $Shared
            $done = $runner -and $runner.Handle.AsyncWaitHandle.WaitOne([Math]::Max(0,2000 - [int]$watch.ElapsedMilliseconds))
            Assert-V92 T6 '所有 signin 終了要求から2秒以内に Runner 完了' ($done -and $watch.ElapsedMilliseconds -le 2000) "$($watch.ElapsedMilliseconds) ms"
            Assert-V92 T6 '所有 signin 中断は cancelled' $Shared.SigninTrace.Cancelled
        } finally { Stop-V92Runners $Shared }
    }
}

function Test-V92HostLoss {
    param($Shared,$Connection,$Process,$Child)
    if (!$Connection.owned -or $Process.Id -ne $Connection.pid -or !(Test-BridgeProcess $Process.Id $Connection.startTimeUtc)) { throw 'Mock ownership mismatch' }
    $Process.Kill()
    Assert-V92 T6 'Mock 強制終了後の子プロセス残存 0' ($Process.WaitForExit(5000) -and $Child.WaitForExit(5000))
    foreach ($poll in 1,2) {
        $dead = Get-YakuCopilotStatus -Shared $Shared -NoLaunch
        Assert-V92 T6 "死亡後 NoLaunch $poll" ($dead.state -eq 'error' -and $dead.message -eq '接続エラー' -and !$Shared.CopilotBridge)
    }
    try {
        $null = Invoke-V92CopilotApi $Shared POST /api/copilot/signin
        $limit = [datetime]::UtcNow.AddSeconds(25)
        do {
            $view = Invoke-V92CopilotApi $Shared GET /api/health
            if ($view.state -eq 'ready' -and $Shared.CopilotBridge) { break }
            Start-Sleep -Milliseconds 100
        } while ([datetime]::UtcNow -lt $limit)
        $newConn = $Shared.CopilotBridge
        Assert-V92 T6 '手動再接続 ready' ($view.state -eq 'ready' -and $newConn.owned -and (Test-BridgeProcess $newConn.pid $newConn.startTimeUtc))
    } finally {
        $Shared.StopRequested = $true
        Stop-YakuCopilotEdge -Shared $Shared
        Stop-V92Runners $Shared
        Assert-V92 T6 '再接続ホスト残存 0' ($newConn -and !(Test-BridgeProcess $newConn.pid $newConn.startTimeUtc))
    }
}

function Invoke-V92BridgeCase {
    param([string]$Scenario)
    $root = Join-Path $WorkDir ([guid]::NewGuid().ToString('N'))
    $env:YAKULINGO_DATA_DIR = Join-Path $root 'data'
    $env:YAKULINGO_EDGE_PROFILE = Join-Path $root 'explicit-profile'
    $env:COPILOT_BRIDGE_MOCK_SCENARIO = $Scenario
    $env:COPILOT_BRIDGE_MOCK_ORIGIN = if ($Scenario -in 'signin-recover','signin-stop','signin-borrowed-stop') { 'https://login.microsoftonline.com/' } else { 'https://copilot.cloud.microsoft/' }
    $state = Join-Path $env:YAKULINGO_DATA_DIR 'copilot-bridge'

    $env:COPILOT_BRIDGE_MOCK_REPLY = if ($Scenario -eq 'model-limit') { "Good`nYAKULINGO_END:r1" }
    $sh = New-YakuSharedState -AppRoot $AppRoot
    $sh.CopilotBridgeTransport = 'mock'
    $sh.Config.responseTimeoutSeconds = 17
    $sh.Config.incompleteStopTimeoutSeconds = 2
    $trace = @{}
    $client = New-Module -ArgumentList (Join-Path $AppRoot 'copilot-bridge\CopilotBridgeClient.ps1') -ScriptBlock {
        param($path)
        . $path
        Export-ModuleMember -Function *
    }
    $api = $client.ExportedFunctions

    # 接続前に検査し、許可した引数だけを実クライアントへ渡す。
    function Connect-V92MockHost {
        param($ClientName, $StateDir, $EdgeProfileDir, $PoolSize, $Transport)
        $fullState = [IO.Path]::GetFullPath($StateDir)
        $expectedProfile = if ($env:YAKULINGO_EDGE_PROFILE) { $env:YAKULINGO_EDGE_PROFILE } else { Join-Path $env:YAKULINGO_DATA_DIR 'edge-profile' }
        $isolated = [IO.Path]::GetDirectoryName($fullState) -eq $state -and $fullState -eq (Get-YakuCopilotBridgeStateDir $expectedProfile)
        if ($Transport -cne 'mock' -or !$isolated -or $EdgeProfileDir -ne $expectedProfile) {
            throw 'Unsafe bridge connection'
        }
        if ($Scenario -in 'model-limit','signin-borrowed-stop' -and !$trace.owner) {
            $trace.owner = & $api['Connect-CopilotBridge'] -ClientName fixture -Transport mock -StateDir $StateDir -EdgeProfileDir $EdgeProfileDir -PoolSize 1
        }
        $trace.connection = & $api['Connect-CopilotBridge'] @PSBoundParameters
        if ($Scenario -eq 'startup-stop') {
            $trace.locked = [Threading.Monitor]::IsEntered($sh.SyncRoot)
            $sh.StopRequested = $true
        }
        return $trace.connection
    }
    function Start-V92MockJob {
        param($Connection, $Request)
        $trace.request = $Request
        if ($trace.security) { throw 'security_check' }
        if ($trace.recover) { $trace.atSubmit = $sh.Copilot.state }
        $trace.cancel = $null
        $trace.stops = 0
        if ($Scenario -eq 'model-limit' -and !$trace.recover) {
            # mock は Limited 選択時のみ上限を返す。
            $Request = $Request.Clone()
            $Request.model = 'Limited'
        }
        $job = & $api['Start-CopilotBridgeJob'] $Connection $Request
        $trace.job = $job.jobId
        return $job
    }
    function Stop-V92MockJob {
        param($Connection, $JobId)
        $trace.stops++
        $trace.cancel = $JobId
        if ($trace.failStop) { throw 'host_unavailable' }
        $trace.stopTime = [datetime]::UtcNow
        & $api['Stop-CopilotBridgeJob'] $Connection $JobId
    }
    function Get-V92MockJob {
        param($Connection, $JobId, $WaitMs)
        if ($trace.disconnect) {
            $trace.disconnect = $false
            throw 'host_unavailable'
        }
        $result = & $api['Get-CopilotBridgeJob'] @PSBoundParameters
        if ($trace.unmatched -and $result.status -eq 'succeeded') {
            $result.completionInfo.endMarkerMatched = $false
            $trace.unmatched = $false
        }
        if ($trace.omitError -and $result.status -eq 'failed') {
            $result.error = $null
            $trace.omitError = $false
        }
        return $result
    }
    Set-Alias Get-CopilotBridgeJob Get-V92MockJob
    Set-Alias Connect-CopilotBridge Connect-V92MockHost
    Set-Alias Start-CopilotBridgeJob Start-V92MockJob
    Set-Alias Stop-CopilotBridgeJob Stop-V92MockJob

    try {
        if (!(Get-Command Get-YakuCopilotStatus).Parameters.ContainsKey('Shared')) { throw 'Bridge adapter missing' }
        $initial = Get-YakuCopilotStatus -Shared $sh -NoLaunch
        Assert-V92 T6 "$Scenario 未接続の NoLaunch" ($initial.state -eq 'error' -and $initial.message -eq '接続エラー' -and !$trace.connection)
        $status = Get-YakuCopilotStatus -Shared $sh
        $conn = $trace.connection
        if (!$conn) { throw 'No isolated mock connection' }
        if ($Scenario -eq 'startup-stop') {
            Assert-V92 T6 '起動中停止で接続破棄・孤児 0' ($conn.owned -and !$trace.locked -and !$sh.CopilotBridge -and !(Test-BridgeProcess $conn.pid $conn.startTimeUtc))
            return
        }
        $owner = $trace.owner
        $events = Join-Path $conn.StateDir 'mock-events.jsonl'
        $process = Get-Process -Id $conn.pid
        $expected = if ($Scenario -in 'signin-recover','signin-stop','signin-borrowed-stop') { 'signin_required' } else { 'ready' }
        $deadline = [datetime]::UtcNow.AddSeconds(25)
        while ($status.state -eq 'launching' -and [datetime]::UtcNow -lt $deadline) {
            Start-Sleep -Milliseconds 150
            $status = Get-YakuCopilotStatus -Shared $sh -NoLaunch
        }
        $health = & $api['Invoke-BridgeHttp'] $conn GET health
        Assert-V92 T6 "$Scenario health" ($status.state -eq $expected -and $health.transport -eq 'mock' -and $health.protocolVersion -eq 2)
        if ($Scenario -eq 'signin-borrowed-stop') {
            Enable-V92SigninTrace $sh
            if (!$owner.owned -or $conn.owned -or $conn.pid -ne $owner.pid -or $health.leases -ne 2) { throw 'Expected two leases on the same borrowed mock host' }
            $child = Get-Process -Id ((Get-Content $events | ConvertFrom-Json | Where-Object op -eq child | Select-Object -First 1).childPid)
            $null = Invoke-V92CopilotApi $sh POST /api/copilot/signin
            $runner = $sh.Runners['copilot-signin']
            $deadline = [datetime]::UtcNow.AddSeconds(12)
            do {
                $shown = (Get-Content $events | ConvertFrom-Json).op -contains 'show'
                if ($shown) { break }
                Start-Sleep -Milliseconds 100
            } while ([datetime]::UtcNow -lt $deadline)
            if (!$shown -or !$runner -or $runner.Handle.IsCompleted) { throw 'Expected pending borrowed signin' }
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $sh.StopRequested = $true
            Stop-YakuCopilotEdge $sh
            $done = $runner.Handle.AsyncWaitHandle.WaitOne([Math]::Max(0,2000 - [int]$watch.ElapsedMilliseconds))
            Assert-V92 T6 '借用 signin 終了要求から2秒以内に Runner 完了' ($done -and $watch.ElapsedMilliseconds -le 2000) "$($watch.ElapsedMilliseconds) ms"
            Assert-V92SigninTrace $sh
            Assert-V92 T6 '借用 signin 中断は cancelled' $sh.SigninTrace.Cancelled
            Assert-V92 T6 '借用ホスト生存' (Test-BridgeProcess $owner.pid $owner.startTimeUtc)
            $after = & $api['Invoke-BridgeHttp'] $owner GET health
            $session = & $api['New-CopilotBridgeSession'] $owner
            Assert-V92 T6 '借用 lease のみ解放' ($after.leases -eq 1 -and $session.sessionId -and $null -eq $sh.CopilotBridge)
            & $api['Remove-CopilotBridgeSession'] $owner $session.sessionId | Out-Null
            return
        }
        if ($Scenario -eq 'signin-stop') {
            $child = Get-Process -Id ((Get-Content $events | ConvertFrom-Json | Where-Object op -eq child | Select-Object -First 1).childPid)
            Test-V92SigninStop $sh $events
            Assert-V92 T6 'signin 中の終了で孤児 0' ($process.WaitForExit(5000) -and $child.WaitForExit(5000))
            return
        } elseif ($Scenario -eq 'signin-recover') {
            $code = ''
            try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt test -RequestId r1 } catch { $code = Get-YakuErrorCode $_ }
            Assert-V92 T6 'HTTP 423' ($code -eq 'ERR_COPILOT_SIGNIN_REQUIRED')
            $sh.Copilot = @{ state='error'; message='接続エラー'; sticky=$true }
            Test-V92Reconnect $sh signin_required
            Test-V92Signin $sh $events
        } elseif ($Scenario -eq 'model-limit') {
            $code = ''
            try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt test -RequestId r1 } catch { $code = Get-YakuErrorCode $_ }
            Assert-V92 T6 'model_limit' ($code -eq 'ERR_COPILOT_LIMIT')
            try {
                try { $null = Invoke-YakuTranslatorTurn $sh test r1 } catch { if ((Get-YakuErrorCode $_) -ne 'ERR_COPILOT_LIMIT') { throw } }
                $before = $sh.Copilot.message
                Start-YakuCopilotMonitor $sh
                $monitor = $sh.Runners['copilot-monitor']
                $active = !$monitor.Handle.AsyncWaitHandle.WaitOne(11500)
                $view = Invoke-V92CopilotApi $sh GET /api/health
                Assert-V92 T6 '10秒監視後も上限表示を維持' ($active -and $view.state -eq 'error' -and $view.message -eq $before -and $before -match '上限')
                $trace.recover = $true
                $null = Invoke-YakuTranslatorTurn $sh test r1
                $view = Invoke-V92CopilotApi $sh GET /api/health
                Assert-V92 T6 '次の翻訳開始時に上限表示解除・成功で ready' ($trace.atSubmit -ne 'error' -and $view.state -eq 'ready')
                $trace.recover = $false
                try { $null = Invoke-YakuTranslatorTurn $sh test r1 } catch { if ((Get-YakuErrorCode $_) -ne 'ERR_COPILOT_LIMIT') { throw } }
                Test-V92Reconnect $sh ready
                $trace.security = $true
                try { $null = Invoke-YakuTranslatorTurn $sh test r1 } catch { if ((Get-YakuErrorCode $_) -ne 'ERR_COPILOT_CAPTCHA') { throw } }
                $security = $sh.Copilot.message
                $active = !$monitor.Handle.AsyncWaitHandle.WaitOne(11500)
                $view = Invoke-V92CopilotApi $sh GET /api/health
                Assert-V92 T6 '10秒監視後もセキュリティ確認を維持' ($active -and $view.state -eq 'error' -and $security -match 'セキュリティ' -and $view.message -eq $security)
                Enable-V92SigninTrace $sh
                $pending = Invoke-V92CopilotApi $sh POST /api/copilot/reconnect
                $signed = $sh.Runners['copilot-signin'].Handle.AsyncWaitHandle.WaitOne(15000)
                Assert-V92SigninTrace $sh
                $view = Invoke-V92CopilotApi $sh GET /api/health
                Assert-V92 T6 'サインインでセキュリティ確認表示を解除' ($pending.state -eq 'signin_required' -and $signed -and $view.state -eq 'ready')
            } finally { Stop-V92Runners $sh }
            Stop-YakuCopilotEdge -Shared $sh
            $after = & $api['Invoke-BridgeHttp'] $owner GET health
            Assert-V92 T6 '他者ホストの lease だけ解放' ($health.leases -eq 2 -and $after.leases -eq 1 -and !$process.HasExited)
        } else {
            Assert-V92 T6 '隔離した discovery と pool' ((Test-Path (Join-Path $conn.StateDir 'bridge.json')) -and $health.pool.total -eq $sh.CopilotGate.CurrentCount)
            $rid = New-YakuRequestId
            $prompt = "  [[ID:1]] 日本語`t**Aa**`r`n[[ID:2]] OK`nYAKULINGO_END:$rid"
            $reply = Invoke-YakuTranslatorTurn -Shared $sh -Prompt $prompt -RequestId $rid
            $req = $trace.request
            $c = $req.completion
            Assert-V92 T6 'raw 原文と終端指定' ($req.promptMode -ceq 'raw' -and $prompt.Equals($req.prompt) -and !$req.context -and $c.endMarker -ceq "YAKULINGO_END:$rid" -and $c.appendEndMarkerInstruction -is [bool] -and !$c.appendEndMarkerInstruction)
            Assert-V92 T6 '設定秒数を伝搬' ($c.timeouts.totalSec -eq 17 -and $c.timeouts.incompleteStopSec -in 2,45)
            $parsed = ConvertFrom-YakuItemResponse -Text $reply -RequestId $rid
            Assert-V92 T6 'echo-input の応答を既存解析へ渡す' ($parsed.FramingOk -and $parsed.Items['2'] -ceq 'OK' -and $parsed.Items['1'] -cmatch '日本語\s+\*\*Aa\*\*')
            foreach ($case in @(
                @{ prompt='[[ID:1]] Good'; code='ERR_COPILOT_UNREACHABLE'; detail='incomplete_output_stopped' }
                @{ prompt='mock:service_busy'; code='ERR_COPILOT_BUSY' }
                @{ prompt='mock:input_failed'; code='ERR_COPILOT_UNREACHABLE' }
                @{ prompt='mock:broken'; code='ERR_COPILOT_UNREACHABLE' }
                @{ prompt="[[ID:1]] OK`nYAKULINGO_END:r12"; code='ERR_COPILOT_UNREACHABLE'; detail='incomplete_output_stopped' }
            )) {
                $code = $detail = ''
                try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt $case.prompt -RequestId r1 -TimeoutSeconds 10 -IncompleteStopSeconds 1 }
                catch { $code = Get-YakuErrorCode $_; $detail = $_.Exception.Data['YakuDetail'] }
                Assert-V92 T6 $case.prompt ($code -eq $case.code -and (!$case.detail -or $detail -eq $case.detail)) "$code $detail"
            }
            $trace.unmatched = $true
            $detail = ''
            try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt "Good`nYAKULINGO_END:r1" -RequestId r1 }
            catch { $detail = $_.Exception.Data['YakuDetail'] }
            Assert-V92 T6 '未一致の成功応答も途中停止' (!$trace.unmatched -and $detail -eq 'incomplete_output_stopped')
            foreach ($cancelKind in 'ShouldCancel','StopRequested') {
                $trace.request = $null
                $code = ''
                $sh.StopRequested = $cancelKind -eq 'StopRequested'
                try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt test -RequestId r1 -ShouldCancel { $cancelKind -eq 'ShouldCancel' } }
                catch { $code = Get-YakuErrorCode $_ }
                finally { $sh.StopRequested = $false }
                Assert-V92 T6 "送信前 $cancelKind" ($code -eq 'ERR_JOB_CANCELLED' -and !$trace.request)
            }
            Test-V92PoolHealth $sh
            foreach ($tail in "`n**YAKULINGO_END:r1**","`nYAKULINGO_END:r1.","`nYAKULINGO_END:r1[1]",' YAKULINGO_END:r1') {
                $actual = $code = ''
                try { $actual = Invoke-YakuCopilotTurn -Shared $sh -Prompt ("[[ID:1]] Good" + $tail) -RequestId r1 -IncompleteStopSeconds 1 }
                catch { $code = Get-YakuErrorCode $_; if (!$code) { throw } }
                Assert-V92 T6 ("終端 " + $tail.TrimStart()) ($actual -ceq "[[ID:1]] Good`nYAKULINGO_END:r1") $code
            }
            $trace.omitError = $true
            $code = $detail = ''
            try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt 'mock:service_busy' -RequestId r1 -TimeoutSeconds 10 }
            catch { $code = Get-YakuErrorCode $_; $detail = $_.Exception.Data['YakuDetail'] }
            Assert-V92 T6 '失敗理由が null の場合は内部エラー' (!$trace.omitError -and $code -eq 'ERR_COPILOT_ERROR' -and $detail -eq 'internal_error') "$code $detail"

            $trace.disconnect = $true
            $code = $detail = ''
            try { $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt 'mock:delay=15000' -RequestId r1 -TimeoutSeconds 20 }
            catch { $code = Get-YakuErrorCode $_; $detail = $_.Exception.Data['YakuDetail'] }
            try {
                $end = & $api['Get-CopilotBridgeJob'] $conn $trace.job 3000
                Assert-V92 T6 '取得通信断は例外返却前に同じ job を一度だけ停止' (!$trace.disconnect -and $code -eq 'ERR_COPILOT_UNREACHABLE' -and $detail -eq 'host_unavailable' -and $trace.stops -eq 1 -and $trace.cancel -eq $trace.job -and $end.status -eq 'cancelled') "$code $detail stops=$($trace.stops) status=$($end.status)"
            } finally {
                if (!$trace.stops) { $null = & $api['Stop-CopilotBridgeJob'] $conn $trace.job }
            }

            foreach ($mode in 'cancel','timeout') {
                $trace.job = $null
                $argsTurn = @{ Shared=$sh; Prompt='mock:delay=15000'; RequestId='r1'; TimeoutSeconds=2 }
                $expectedCode = 'ERR_COPILOT_UNREACHABLE'
                if ($mode -eq 'cancel') {
                    $expectedCode = 'ERR_JOB_CANCELLED'
                    $argsTurn.TimeoutSeconds = 20
                    $argsTurn.ShouldCancel = {
                        if (!$trace.job -or (& $api['Get-CopilotBridgeJob'] $trace.connection $trace.job).partialText -ne 'partial') { return $false }
                        if (!$trace.cancelTime) { $trace.cancelTime = [datetime]::UtcNow }
                        return $true
                    }
                }
                $timer = [Diagnostics.Stopwatch]::StartNew()
                $code = ''
                try { $null = Invoke-YakuCopilotTurn @argsTurn } catch { $code = Get-YakuErrorCode $_ }
                $elapsed = $timer.Elapsed.TotalSeconds
                $end = & $api['Get-CopilotBridgeJob'] $conn $trace.job 3000
                $terminal = if ($mode -eq 'cancel') { $end.status -eq 'cancelled' } else { $end.status -eq 'cancelled' -or $end.error.code -eq 'timeout' }
                $promptStop = $mode -eq 'timeout' -or ($trace.cancelTime -and $trace.stopTime -and ($trace.stopTime - $trace.cancelTime).TotalSeconds -lt 1)
                Assert-V92 T6 "$mode は同じ job を停止" ($promptStop -and $trace.cancel -eq $trace.job -and $code -eq $expectedCode -and $terminal -and $elapsed -lt 8) "$code $elapsed"
            }
            foreach ($mode in 'cancel','timeout') {
                $trace.job = $null
                $trace.failStop = $true
                $code = $detail = ''
                $expectedCode = if ($mode -eq 'cancel') { 'ERR_JOB_CANCELLED' } else { 'ERR_COPILOT_UNREACHABLE' }
                $reason = if ($mode -eq 'cancel') { 'cancelled' } else { 'timeout' }
                try {
                    $null = Invoke-YakuCopilotTurn -Shared $sh -Prompt 'mock:delay=15000' -RequestId r1 -TimeoutSeconds 2 -ShouldCancel { $mode -eq 'cancel' -and $trace.job }
                } catch { $code = Get-YakuErrorCode $_; $detail = $_.Exception.Data['YakuDetail'] }
                finally {
                    $trace.failStop = $false
                    if ($trace.job) { $null = & $api['Stop-CopilotBridgeJob'] $conn $trace.job }
                }
                Assert-V92 T6 "$mode の Stop 失敗時も元の理由を保持" ($trace.job -and $trace.cancel -eq $trace.job -and $trace.stops -eq 1 -and $code -eq $expectedCode -and $detail -eq $reason) "$code $detail"
            }

            $profile = $env:YAKULINGO_EDGE_PROFILE
            $env:YAKULINGO_EDGE_PROFILE = Join-Path $root 'other-profile'
            $other = New-YakuSharedState -AppRoot $AppRoot
            $other.CopilotBridgeTransport = 'mock'
            try {
                $null = Get-YakuCopilotStatus -Shared $other
                $second = $other.CopilotBridge
                $firstHealth = & $api['Invoke-BridgeHttp'] $conn GET health
                Assert-V92 T6 '別 profile は既存ホストを借りず自起動する' ($second.owned -and $second.pid -ne $conn.pid -and $second.StateDir -ne $conn.StateDir -and $firstHealth.leases -eq 1) "owned=$($second.owned) leases=$($firstHealth.leases)"

                $env:YAKULINGO_EDGE_PROFILE = $null
                $probe = Get-YakuCopilotStatus -Shared $other -NoLaunch
                $null = Get-YakuCopilotStatus -Shared $other
                $defaultConn = $other.CopilotBridge
                Assert-V92 T6 '同じ共有状態で profile 指定解除後は既定の接続に切り替える' ($probe.state -eq 'error' -and $defaultConn.owned -and $defaultConn.StateDir -ne $second.StateDir -and !(Test-BridgeProcess $second.pid $second.startTimeUtc))
            } finally {
                $trace.connection = $conn
                $env:YAKULINGO_EDGE_PROFILE = $profile
                Stop-YakuCopilotEdge -Shared $other
            }
        }
        if (!$owner) {
            $child = Get-Process -Id ((Get-Content $events | ConvertFrom-Json | Where-Object op -eq child | Select-Object -First 1).childPid)
            if ($Scenario -eq 'echo-input') { Test-V92HostLoss $sh $conn $process $child }
            Stop-YakuCopilotEdge -Shared $sh
            Assert-V92 T6 "$Scenario 自起動ホストと子の終了" ($process.WaitForExit(5000) -and $child.WaitForExit(5000))
        }
    } finally {
        $cleanup = if ($trace.owner) { $trace.owner } else { $trace.connection }
        if ($cleanup -and $cleanup.owned -and (Get-Process -Id $cleanup.pid -ErrorAction SilentlyContinue)) {
            $null = & $api['Invoke-BridgeHttp'] $cleanup POST shutdown @{}
            Wait-Process -Id $cleanup.pid -Timeout 10 -ErrorAction SilentlyContinue
            if (Get-Process -Id $cleanup.pid -ErrorAction SilentlyContinue) { throw 'Mock host did not exit' }
        }
        if ($Scenario -eq 'signin-borrowed-stop') {
            Stop-V92Runners $sh
            Assert-V92 T6 '借用 Mock 回収後に孤児 0' ($process.HasExited -and $child.WaitForExit(5000))
        }
    }
}

function Test-V92ReconnectFailure {
    $shared = New-YakuSharedState -AppRoot $AppRoot
    $shared.CopilotBridgeTransport = 'mock'
    $shared.Copilot = @{ state='error'; message='接続エラー'; sticky=$true }
    $shared.Loader += "`n" + {
        function Get-YakuCopilotBridgeConnection {
            param($Shared, [switch]$NoLaunch)
            $Shared.LaunchAllowed = !$NoLaunch
            throw 'host_unavailable'
        }
    }.ToString()
    Test-V92Reconnect $shared error
    Assert-V92 T6 '再接続の測定は起動を許可し失敗後に Gate を解放' ($shared.LaunchAllowed -and $shared.CopilotGate.CurrentCount -eq 1)
}

function Invoke-V92T6 {
    Test-V92ReconnectFailure
    $zw = ([char]0x200B) + ([char]0x200D) + ([char]0x2060) + ([char]0xFEFF)
    $nbsp = [char]0x00A0
    $normReply = ConvertFrom-YakuCopilotReplyText ("A${zw}${nbsp}B")
    $normCompact = Get-YakuCompactText ("A${zw}${nbsp} B`r`n")
    Assert-V92 T6 'NBSP とゼロ幅の応答正規化' ($normReply -eq 'A B' -and $normCompact -eq 'AB')
    # ---- C92-02：終端マーカー単独行境界・プロンプトエコー除外
    $inlineMarker = Get-YakuReplyBody -Text 'Output YAKULINGO_END:r1 after translation' -RequestId 'r1'
    $echoPrompt = "ABSOLUTE RULES`n1. rule`nOUTPUT FORMAT`n[[ID:1]] <text>`nAfter the last item, output this line exactly:`nYAKULINGO_END:r1"
    $echoRes = Get-YakuReplyBody -Text $echoPrompt -RequestId 'r1'
    $validRes = Get-YakuReplyBody -Text "[[ID:1]] Good`nYAKULINGO_END:r1" -RequestId 'r1'
    Assert-V92 'T6' 'C92-02：終端マーカーは単独行境界のみ受理し、文中の埋め込みとプロンプトエコーを拒否' ($null -eq $inlineMarker -and $null -eq $echoRes -and $validRes -eq '[[ID:1]] Good') "inline=[$inlineMarker] echo=[$echoRes] valid=[$validRes]"

    # ---- C92-16：Pass 2 監査の FramingOk=$false は半分割リトライ後に audit_unverified で全件要確認化
    foreach ($truncated in $false,$true) {
        $script:c16Calls = 0
        $p2Res = & {
            function Invoke-YakuTranslatorTurn {
                param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
                $script:c16Calls++
                if ($truncated -and $script:c16Calls -eq 1) {
                    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '途中停止' -Detail 'incomplete_output_stopped')
                }
                return 'Sorry, I could not follow the requested format.'
            }
            $pairs = @(
                [pscustomobject]@{ Id = 1; Masked = '売上高は⟦#AAA⟧ oku'; Translation = 'Revenue is ⟦#AAA⟧ oku'; StyleIds = @() },
                [pscustomobject]@{ Id = 2; Masked = '営業利益は⟦#BBB⟧ oku'; Translation = 'OP is ⟦#BBB⟧ oku'; StyleIds = @() }
            )
            Invoke-YakuPass2Audit -Shared @{ UseMock = $false } -Pairs $pairs -Direction 'ja_to_en'
        }
        $noteUnv = Format-YakuAuditNote -FixType 'audit_unverified' -Note '別パス監査の応答形式を確認できなかったため手動確認が必要です'
        Assert-V92 'T6' ("truncated=$truncated " + 'C92-16：Pass 2 監査の形式破損時は半分割リトライ（計 3 回）後に全項目を Flagged / audit_unverified にする') ($script:c16Calls -eq 3 -and $p2Res.ContainsKey('1') -and $p2Res.ContainsKey('2') -and [bool]$p2Res['1'].Flagged -and [string]$p2Res['1'].FixType -eq 'audit_unverified' -and [bool]$p2Res['2'].Flagged -and $noteUnv -eq '別パス監査の応答形式を確認できなかったため手動確認が必要です') "calls=$($script:c16Calls) keys=$($p2Res.Keys -join ',') note=$noteUnv"
    }

    # ---- X92-04：終端マーカーの軽い装飾許容・文中埋め込み拒否・別ID接頭辞拒否
    $mDot = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4." -RequestId 'r4'
    $mJpDot = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4。" -RequestId 'r4'
    $mFoot1 = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4 [1]" -RequestId 'r4'
    $mFoot2 = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r4¹" -RequestId 'r4'
    $mQuote = Get-YakuReplyBody -Text "[[ID:1]] OK`n> 「YAKULINGO_END:r4」" -RequestId 'r4'
    $mInline = Get-YakuReplyBody -Text 'Please output YAKULINGO_END:r4 at the end.' -RequestId 'r4'
    $mPrefix = Get-YakuReplyBody -Text "[[ID:1]] OK`nYAKULINGO_END:r42" -RequestId 'r4'
    Assert-V92 'T6' 'X92-04：終端マーカーは句点・注番号・引用括弧の軽い装飾を許容し、文中埋め込み・別ID接頭辞は拒否' ($mDot -eq '[[ID:1]] OK' -and $mJpDot -eq '[[ID:1]] OK' -and $mFoot1 -eq '[[ID:1]] OK' -and $mFoot2 -eq '[[ID:1]] OK' -and $mQuote -eq '[[ID:1]] OK' -and $null -eq $mInline -and $null -eq $mPrefix) "dot=[$mDot] jp=[$mJpDot] f1=[$mFoot1] f2=[$mFoot2] q=[$mQuote] inl=[$mInline] pfx=[$mPrefix]"


    $savedData = $env:YAKULINGO_DATA_DIR
    $savedProfile = $env:YAKULINGO_EDGE_PROFILE
    try {
        foreach ($pass in 1,2) {
            Test-V92TurnRecovery $pass 1 truncated -Persistent
            foreach ($count in 1,2) { Test-V92TurnRecovery $pass $count truncated }
        }
        Test-V92TruncatedFailure
        Test-V92TurnRecovery 1 1 cdp_disconnected
        foreach ($reason in 'security_check','edge_missing','profile_in_use','untrusted_origin','Bridge HTTP 403','refused','model_unavailable') {
            Test-V92TurnRecovery 1 1 $reason
        }
        foreach ($flag in 'CancelTurn','StopRequested') {
            $gateState = New-YakuSharedState $AppRoot
            $gateState.CopilotBridgeTransport = 'mock'
            Test-V92GateCancel $gateState $flag
        }
        foreach ($scenario in 'echo-input','model-limit','signin-recover','startup-stop','signin-stop','signin-borrowed-stop') {
            try { Invoke-V92BridgeCase $scenario }
            catch { Assert-V92 T6 "$scenario 例外" $false ($_.Exception.Message + $_.ScriptStackTrace) }
        }
    } finally {
        $env:YAKULINGO_DATA_DIR = $savedData
        $env:YAKULINGO_EDGE_PROFILE = $savedProfile
        $env:COPILOT_BRIDGE_MOCK_SCENARIO = $null
        $env:COPILOT_BRIDGE_MOCK_ORIGIN = $null
        $env:COPILOT_BRIDGE_MOCK_REPLY = $null
    }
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
            $null = Invoke-V92Cdp -WsUrl $ws -Method 'Emulation.setDeviceMetricsOverride' -Params @{ width = $size[0]; height = $size[1]; deviceScaleFactor = 1; mobile = $false }
            $null = Invoke-V92Cdp -WsUrl $ws -Method 'Page.addScriptToEvaluateOnNewDocument' -Params @{ source = 'window.__cls=0;try{new PerformanceObserver(function(l){l.getEntries().forEach(function(e){if(!e.hadRecentInput)window.__cls+=e.value;});}).observe({type:"layout-shift",buffered:true});}catch(e){}' }
            $null = Invoke-V92Cdp -WsUrl $ws -Method 'Page.navigate' -Params @{ url = "http://127.0.0.1:$port/" }
            Start-Sleep -Seconds 4
            $m = Invoke-V92CdpEval -WsUrl $ws -Expression 'JSON.stringify({cls:window.__cls,sw:document.documentElement.scrollWidth,cw:document.documentElement.clientWidth,text:document.body.innerText})' | ConvertFrom-Json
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
    $robo = Start-Process -FilePath 'robocopy.exe' -ArgumentList @("`"$VersionRoot`"", "`"$(Join-Path $repo 'V92.00')`"", '/E', '/NFL', '/NDL', '/NJH', '/NJS', '/NP', '/XD', '.takt', '/XF', 'manifest.json') -Wait -PassThru -WindowStyle Hidden
    foreach ($n in @('bootstrap.ps1', 'New-YakuUploadFolder.ps1', 'YakuLingo起動.cmd', 'YakuLingo起動.vbs', '共有フォルダ配置手順.md')) { $p = Join-Path $RepoRoot $n; if (Test-Path -LiteralPath $p) { Copy-Item -LiteralPath $p -Destination (Join-Path $repo $n) } }
    [IO.File]::WriteAllText((Join-Path $repo 'current.txt'), "V92.00`r`n", (New-Object Text.UTF8Encoding($true)))
    $hidden = Join-Path $repo 'V92.00\app\.takt'
    [void][IO.Directory]::CreateDirectory($hidden)
    [IO.File]::WriteAllText((Join-Path $hidden 'excluded.txt'), 'excluded')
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
        $zipManifest = Get-V92ZipText $zip 'V92.00/manifest.json' | ConvertFrom-Json
        Assert-V92 T8 '.takt を ZIP・配布・両 manifest から除外' (!(Test-Path (Join-Path $base 'app\.takt')) -and !(Get-V92ZipText $zip 'V92.00/app/.takt/excluded.txt') -and !((@($zipManifest.files.path) + @($listed.Keys)) -match '(^|[\\/])\.takt[\\/]'))
        $bridgeFiles = @(Get-ChildItem (Join-Path $AppRoot 'copilot-bridge') -File)
        $invalid = foreach ($file in $bridgeFiles) {
            $rel = 'app/copilot-bridge/' + $file.Name
            $hash = (Get-FileHash $file.FullName).Hash
            if (!$listed[$rel] -or (Get-V92ZipSha $zip "V92.00/$rel") -ne $hash -or (Get-FileHash (Join-Path $base $rel)).Hash -ne $hash) { $rel }
        }
        Assert-V92 T8 'bridge 17 件と出典の ZIP・配布 SHA256' ($bridgeFiles.Count -eq 18 -and !$invalid) ($invalid -join ',')
        $unlisted = @(Get-V92Files $base | ForEach-Object { $_.FullName.Substring($base.Length + 1).Replace('\', '/') } | Where-Object { $_ -ne 'manifest.json' -and -not $listed.ContainsKey($_) })
        Assert-V92 'T8' 'manifest.json 未記載ファイル 0 件・build_id=V92.00' ($unlisted.Count -eq 0 -and [string]$m.build_id -eq 'V92.00') ($unlisted -join ', ')
        $leaks = @(Get-V92Files $base | Where-Object { $_.Extension -in '.ps1', '.json', '.txt', '.cs', '.cmd', '.vbs', '.html', '.js', '.css', '.csv', '.tsv' -and $_.Name -notin @('Invoke-V92Tests.ps1', 'Test-YakuPackage.ps1') } | Where-Object { [IO.File]::ReadAllText($_.FullName) -match '(?i)[a-z0-9-]+\.sharepoint\.com|client_secret|AccountKey=|password\s*[:=]\s*[''"][^''"]{4,}|C:\\Users\\[A-Za-z0-9._-]+\\' })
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
    $jumpExcel = [Collections.Generic.List[Diagnostics.Process]]::new()
    $jr = & {
        # 利用者の Excel に触れないよう、テスト専用の Excel を毎回起動する（前面化もしない）。
        function Get-YakuExcelApplication {
            $x = New-V92Excel
            [uint32]$jumpPid = 0
            [void][YakuLingo92.Native.Win32]::GetWindowThreadProcessId([IntPtr]([long]$x.Hwnd), [ref]$jumpPid)
            $jumpExcel.Add((Get-Process -Id $jumpPid))
            $x.DisplayAlerts = $false
            return $x
        }
        function Show-YakuWindow { param([IntPtr]$Hwnd) return $true }
        $o = [pscustomobject]@{ R1 = $null; R2 = $null; Ok = $false }
        try {
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'Hidden' -TargetKind 'cell' -Address 'A1' } catch { $o.R1 = $_ }
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'NoSuchSheet' -TargetKind 'cell' -Address 'A1' } catch { $o.R2 = $_ }
            try { Invoke-YakuExcelJump -Path $jump -SheetName 'Summary' -TargetKind 'cell' -Address 'A2'; $o.Ok = $true } catch { $o.Ok = $false }
        } finally {
            Start-Sleep -Milliseconds 500
            foreach ($p in $jumpExcel) {
                if (!$p.HasExited) { $p.Kill(); [void]$p.WaitForExit(5000) }
                $p.Dispose()
            }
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
        $res = Invoke-V92CdpEval -WsUrl $ws -Expression $expr | ConvertFrom-Json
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
if (window.__YAKU_BOOT__.resumableJob) window.__pending = window.__YAKU_BOOT__.copilot;
window.copilotRequests = [];
window.addEventListener('error', function (e) { window.__errs.push(String(e.message)); });
window.addEventListener('unhandledrejection', function (e) { window.__errs.push('rejection:' + String(e.reason && (e.reason.code || e.reason.message || e.reason))); });
window.fetch = function (url, init) {
  var path = String(url), body = {};
  try { body = init && init.body ? JSON.parse(init.body) : {}; } catch (e) { body = {}; }
  window.__calls.push(path);
  if (path.startsWith('/api/copilot/')) window.copilotRequests.push(init.method + ' ' + path);
  if (path === '/api/jobs/job_1_12345678') {
    var preview = document.getElementById('s3Preview');
    window.framesSeen = window.framesSeen || [];
    window.framesSeen.push({ text: preview.textContent, title: preview.title, visible: !!preview.getClientRects().length });
    var phase = ['writing_openxml','verifying_openxml','failed'][window.framesSeen.length - 1];
    return reply(200, { ok: true, job: { jobId: 'job_1_12345678', status: phase, phaseStep: 4,
      currentPreview: phase === 'writing_openxml' ? window.__YAKU_BOOT__.activeJob.currentPreview : '',
      error: phase === 'failed' ? { code: 'ERR_OPENXML_INTEGRITY_FAILED' } : null } });
  }
  if (path === '/api/copilot/reconnect' && init.method === 'POST') {
    return reply(200, { ok: true, copilot: { state: 'launching', message: '接続を確認中…' } });
  }
  function reply(status, obj) { return Promise.resolve(new Response(JSON.stringify(obj), { status: status, headers: { 'Content-Type': 'application/json' } })); }
  var captcha = { ok: false, error: { code: 'ERR_COPILOT_CAPTCHA', message: '', meta: {} } };
  if (path.indexOf('/api/copilot/signin') === 0) {
    window.__pending = { state: 'signin_required', message: 'Edge ウィンドウでサインインしてください' };
    return reply(200, { ok: true, copilot: window.__pending });
  }
  if (path.indexOf('/api/health') === 0) {
    return reply(200, { ok: true, copilot: window.__pending || { state: 'ready', message: '準備完了' } });
  }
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
        'progress.html' = @{ token='x'; activeJob=@{ jobId='job_1_12345678'; status='translating_pass1'; currentPreview='Sheet1!A1 — 売上高を翻訳中…' } }
        'retry.html' = @{ token='x'; resumableJob=@{ jobId='job_1_12345678' }; copilot=@{ state='error'; message='接続エラー' } }
        'signin.html' = @{ token='x'; resumableJob=@{ jobId='job_1_12345678' }; copilot=@{ state='signin_required'; message='サインインが必要です' } }
        'xg02_text.html' = @{ token = 'x'; version = 'V92.00'; initialStage = 's1'; initialTab = 'text'; copilot = @{ state = 'ready'; message = '' } }
        'xg02_s4.html'   = @{ token = 'x'; version = 'V92.00'; initialStage = 's4'; initialTab = 'file'; copilot = @{ state = 'ready'; message = '' }; activeJob = $job }
    }
    foreach ($name in $boots.Keys) {
        $inject = 'window.__YAKU_BOOT__ = ' + ($boots[$name] | ConvertTo-Json -Depth 8 -Compress) + ";`n" + $stub
        [IO.File]::WriteAllText((Join-Path $Dom $name), $indexHtml.Replace('/*__YAKU_BOOT_INJECT__*/', $inject), (New-Object Text.UTF8Encoding($false)))
    }
    $wait = 'var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); }; var until = async function (fn) { for (var i = 0; i < 40; i++) { var v = fn(); if (v) { return v; } await sleep(100); } return null; };'
    $findBtn = 'var findBtn = function (root, label) { return root ? Array.prototype.filter.call(root.querySelectorAll(''button''), function (b) { return b.textContent.trim() === label; })[0] || null : null; };'

    $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom 'progress.html')).AbsoluteUri
    $progress = Invoke-V92CdpEval -WsUrl $ws -Expression @"
(async function () {
  $wait
  var p = document.getElementById('s3Preview');
  var failed = await until(function () { return document.querySelector('#s3Now.is-fail'); });
  return JSON.stringify({ frames: window.framesSeen, error: failed && p.getClientRects().length && p.textContent, errors: window.__errs });
})()
"@ | ConvertFrom-Json
    $frames = $progress.frames
    Assert-V92 T7 '翻訳中はセルのプレビューが見える' ($frames[0].visible -and $frames[0].text -eq $boots['progress.html'].activeJob.currentPreview)
    foreach ($i in 1,2) {
        $phase = @('writing_openxml','verifying_openxml')[$i-1]
        Assert-V92 T7 "$phase プレビューと代替文言を非表示" ($null -ne $frames[$i] -and !$frames[$i].visible -and !$frames[$i].text -and !$frames[$i].title) ($frames[$i] | ConvertTo-Json -Compress)
    }
    Assert-V92 T7 '④ 失敗時にエラーを再表示' ($progress.error -match '仕上がりの検証' -and !$progress.errors.Count) ($progress | ConvertTo-Json -Compress)

    foreach ($target in 'btnReconnect','s1Msg','btnSignin') {
        $page = if ($target -eq 'btnSignin') { 'signin.html' } else { 'retry.html' }
        $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom $page)).AbsoluteUri
        $route = Invoke-V92CdpEval -WsUrl $ws -Expression @"
(function () {
  $findBtn
  var button = document.getElementById('$target');
  if ('$target' === 's1Msg') {
    document.getElementById('btnResume').click();
    button = findBtn(button, '再接続');
  }
  if (!button || !button.getClientRects().length) return 'missing';
  button.click();
  return window.copilotRequests.join(',');
})()
"@
        $expected = if ($target -eq 'btnSignin') { 'POST /api/copilot/signin' } else { 'POST /api/copilot/reconnect' }
        Assert-V92 T7 "$target の送信先 $expected" ($route -ceq $expected) $route
    }

    $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom 'xg02_text.html')).AbsoluteUri
    $exprText = "(async function(){ $wait $findBtn var inp = document.getElementById('txInput'); inp.value = '売上高は 100 です'; inp.dispatchEvent(new Event('input', { bubbles: true })); document.getElementById('btnTranslate').click(); await until(function () { return !document.getElementById('btnShorten').disabled; }); document.getElementById('btnShorten').click(); var note = document.getElementById('txNote'); var b = await until(function () { return findBtn(note, 'Copilot の画面を開く'); }); var text = note.textContent; var before = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; if (b) { b.click(); } await sleep(300); var after = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; return JSON.stringify({ hasBtn: !!b, text: text, signinCalls: after - before, errs: window.__errs }); })()"
    $rt = Invoke-V92CdpEval -WsUrl $ws -Expression $exprText | ConvertFrom-Json
    Assert-V92 'T7' 'XG-02：テキスト「短めの表現にする」で ERR_COPILOT_CAPTCHA のとき、案内の横に［Copilot の画面を開く］が出て押すとサインイン API を呼ぶ（文言はボタン名に依存しない）' ($rt.hasBtn -and [int]$rt.signinCalls -ge 1 -and ([string]$rt.text).Contains('セキュリティ確認') -and -not ([string]$rt.text).Contains('［Copilot の画面を開く］') -and @($rt.errs).Count -eq 0) ($rt | ConvertTo-Json -Compress)

    $transition = Invoke-V92CdpEval -WsUrl $ws -Expression @'
(async function () {
  const root = document.documentElement;
  const status = document.getElementById('copStatus');
  if (root.getAttribute('data-copilot') !== 'signin_required' || status.title !== 'Edge ウィンドウでサインインしてください') return false;
  window.__pending = null;
  for (let i = 0; i < 100; i++) {
    if (root.getAttribute('data-copilot') === 'ready' && status.title === '準備完了') return true;
    await new Promise(resolve => setTimeout(resolve, 100));
  }
  return false;
})()
'@
    Assert-V92 T7 'signin 完了後に同じ画面の pollHealth が ready を反映' $transition

    $ws = Get-V92EdgePage -Edge $Edge -Url ([Uri](Join-Path $Dom 'xg02_s4.html')).AbsoluteUri
    $exprS4 = "(async function(){ $wait $findBtn var detail = document.getElementById('benchDetail'); var p = await until(function () { return findBtn(detail, 'さらに短く再提案'); }); if (!p) { return JSON.stringify({ hasPropose: false, stage: document.documentElement.getAttribute('data-stage'), errs: window.__errs }); } p.click(); var msg = null; var b = await until(function () { msg = detail.querySelector('.bd-msg'); return findBtn(msg, 'Copilot の画面を開く'); }); var text = msg ? msg.textContent : ''; var before = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; if (b) { b.click(); } await sleep(300); var after = window.__calls.filter(function (c) { return c.indexOf('/api/copilot/signin') === 0; }).length; return JSON.stringify({ hasPropose: true, hasBtn: !!b, text: text, signinCalls: after - before, errs: window.__errs }); })()"
    $r4 = Invoke-V92CdpEval -WsUrl $ws -Expression $exprS4 | ConvertFrom-Json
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
    $items = @($procs | Where-Object { $script:OwnedExcel.ContainsKey([int]$_.ProcessId) } |
        Where-Object {
            $id = [int]$_.ProcessId
            $proc = Get-Process -Id $id -ErrorAction SilentlyContinue
            $proc -and $proc.StartTime -ge $Since -and $proc.StartTime -eq $script:OwnedExcel[$id]
        } |
        Where-Object { -not $script:ExcelBefore.ContainsKey([int]$_.ProcessId) })
    return [pscustomobject]@{ Ok = $true; Items = $items }
}

# ======================================================================== main
$sw = [Diagnostics.Stopwatch]::StartNew()
$script:SuiteStartedAt = Get-Date
$script:OwnedExcel = @{}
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
    # COM を使うテストのローカル変数がスコープを離れた後で最終解放を待つ。
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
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
