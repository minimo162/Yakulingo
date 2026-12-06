<#
.SYNOPSIS
  2026-12 M365 Copilot Web UI 対応の PowerShell 単体テスト＆オフライン ヘッドレス Edge DOM テスト。

.DESCRIPTION
  実プロファイルの Edge や実 M365 Copilot には一切接続せず、
  (A) URL 判定・入力整合性・Edge 起動引数・設定既定値・ファイル分割リトライ・ログイン再取得の単体テスト
  (B) 一時プロファイルのヘッドレス Edge + ローカル HTML フィクスチャ上で本番 JS（YakuCopilotDom 等）を直接評価する DOM テスト
  を実行する。終了時は Edge プロセスと一時フォルダを必ず削除する。

.EXAMPLE
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Test-YakuCopilot202612Ui.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$toolsRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $toolsRoot

foreach ($name in @('Paths.ps1','Runtime.ps1','Settings.ps1','Html.ps1','EdgeLaunch.ps1','CopilotClient.ps1','PromptBuilder.ps1','FileProcessors.ps1','FileTranslation.ps1','Translation.ps1')) {
    . (Join-Path $root ('src\' + $name))
}

$script:Passed = 0
$script:Failures = 0
function Assert-Yaku2612 {
    param([bool]$Condition, [string]$Message, [string]$Detail = '')
    if ($Condition) {
        Write-Host ('  ok   ' + $Message) -ForegroundColor Green
        $script:Passed++
    } else {
        $suffix = if ([string]::IsNullOrWhiteSpace($Detail)) { '' } else { " [$Detail]" }
        Write-Host ('  FAIL ' + $Message + $suffix) -ForegroundColor Red
        $script:Failures++
    }
}

# =========================================================================
# Part A: PowerShell 単体テスト
# =========================================================================
Write-Host 'Part A: PowerShell 単体テスト (C91-01, C91-03, C91-04, C91-06, C91-07, C91-11, C91-13)' -ForegroundColor Cyan

# A1: URL 判定・ターゲット優先度・承認 URL
$urlCases = @(
    @{ Url = 'https://m365.cloud.microsoft/chat/'; Expected = $true; Label = 'm365 /chat/' },
    @{ Url = 'https://m365.cloud.microsoft/chat'; Expected = $true; Label = 'm365 /chat' },
    @{ Url = 'https://m365.cloud.microsoft/home'; Expected = $true; Label = 'm365 /home' },
    @{ Url = 'https://m365.cloud.microsoft/home/'; Expected = $true; Label = 'm365 /home/' },
    @{ Url = 'https://m365.cloud.microsoft/home?auth=2'; Expected = $true; Label = 'm365 /home?auth=2' },
    @{ Url = 'https://m365.cloud.microsoft/chat/?auth=2&from=home'; Expected = $true; Label = 'm365 /chat/?auth=2' },
    @{ Url = 'https://copilot.cloud.microsoft/home?auth=2'; Expected = $true; Label = 'copilot.cloud.microsoft /home?auth=2' },
    @{ Url = 'https://copilot.cloud.microsoft/chat/conversation/abc'; Expected = $true; Label = 'copilot.cloud.microsoft /chat/conversation/' },
    @{ Url = 'https://m365.cloud.microsoft/'; Expected = $false; Label = 'ルート / 単体は拒否' },
    @{ Url = 'http://m365.cloud.microsoft/home'; Expected = $false; Label = 'http は拒否' },
    @{ Url = 'https://m365.cloud.microsoft.evil.example/home'; Expected = $false; Label = '類似ドメインは拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?next=https://evil.example'; Expected = $false; Label = '多層防御: next= 外部絶対URL拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?returnUrl=//evil.example'; Expected = $false; Label = '多層防御: returnUrl=// 外部プロトコル相対URL拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=https%3A%2F%2Fevil.example'; Expected = $false; Label = '多層防御: エンコード済み ru=外部絶対URL拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?redirect_uri=%2F%2Fevil.example%2Fphish'; Expected = $false; Label = '多層防御: エンコード済み redirect_uri=//外部ホスト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?goto=http://m365.cloud.microsoft/home'; Expected = $false; Label = '多層防御: リダイレクト系 http:// スキーム拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2Fhome'; Expected = $true; Label = 'R2-09: ru= 相対パスは許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru='; Expected = $true; Label = 'R2-09: キー名 ru のみ（値空）は許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?redirect_uri=bar'; Expected = $true; Label = 'R2-09: redirect_uri= 非絶対URLは許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=https%3A%2F%2Fm365.cloud.microsoft%2Fhome'; Expected = $true; Label = 'R2-09: ru= 信頼ホストURLは許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?returnUrl=https%3A%2F%2Flogin.microsoftonline.com%2Fcommon'; Expected = $true; Label = 'R2-09: returnUrl= Microsoft認証ホストURLは許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=foo%2F%2Fbar'; Expected = $true; Label = 'R2-09: デコード後に単なる // を含むだけの値は許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?q=foo%2F%2Fbar'; Expected = $true; Label = 'R2-09: 非リダイレクト系クエリの // は許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?foo=https%3A%2F%2Fevil.example'; Expected = $true; Label = 'R2-09: 非リダイレクト系パラメータ名は誤拒否しない' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2F%5Cevil.example'; Expected = $false; Label = 'R3-05: ru=/＼host（スラッシュ＋バックスラッシュのプロトコル相対）外部ホスト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?returnUrl=%5C%5Cevil.example%2Fphish'; Expected = $false; Label = 'R3-05: returnUrl=＼＼host 外部ホスト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?next=https%3A%5C%5Cevil.example'; Expected = $false; Label = 'R3-05: next=https:＼＼host 外部絶対URL拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2F%2F%2Fevil.example'; Expected = $false; Label = 'R3-05: ru=///host 外部ホスト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2F%09%2Fevil.example'; Expected = $false; Label = 'R3-05: ru=/<TAB>/host（タブ除去後 //host）外部ホスト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2F%5Cm365.cloud.microsoft%2Fhome'; Expected = $true; Label = 'R3-05: ru=/＼信頼ホストは許可' },
    @{ Url = 'https://m365.cloud.microsoft/home?ru=%2Fhome%5Cfoo'; Expected = $true; Label = 'R3-05: ru=/path＼x（先頭が単一スラッシュの相対パス）は許可' },
    @{ Url = 'https://user@m365.cloud.microsoft/home'; Expected = $false; Label = 'UserInfo 付き拒否' },
    @{ Url = 'https://m365.cloud.microsoft:8443/home'; Expected = $false; Label = '非標準ポート拒否' }
)
foreach ($c in $urlCases) {
    $actual = Test-YakuCopilotUrl -Url $c.Url
    Assert-Yaku2612 ($actual -eq $c.Expected) ("URL判定: $($c.Label)") "url=$($c.Url) actual=$actual"
}

foreach ($approved in @('https://m365.cloud.microsoft/chat/','https://m365.cloud.microsoft/home','https://copilot.cloud.microsoft/chat/','https://copilot.cloud.microsoft/home')) {
    $gotUrl = Get-YakuCopilotUrl -Settings ([pscustomobject]@{ copilot_url = $approved })
    Assert-Yaku2612 ($gotUrl -eq $approved) ("Get-YakuCopilotUrl 承認: $approved")
}
$unapprovedThrew = $false
try { $null = Get-YakuCopilotUrl -Settings ([pscustomobject]@{ copilot_url = 'https://evil.example/home' }) } catch { $unapprovedThrew = $true }
Assert-Yaku2612 $unapprovedThrew 'Get-YakuCopilotUrl 未承認 URL を拒否'

$targets = @(
    [pscustomobject]@{ id = 't1'; type = 'page'; url = 'about:blank'; title = 'Blank'; webSocketDebuggerUrl = 'ws://127.0.0.1/1' },
    [pscustomobject]@{ id = 't2'; type = 'page'; url = 'https://copilot.cloud.microsoft/home?auth=2'; title = 'Microsoft Copilot'; webSocketDebuggerUrl = 'ws://127.0.0.1/2' },
    [pscustomobject]@{ id = 't3'; type = 'page'; url = 'https://m365.cloud.microsoft/chat/conversation/123'; title = 'Old Chat'; webSocketDebuggerUrl = 'ws://127.0.0.1/3' }
)
$pickedTarget = Select-YakuSingleCdpTarget -Targets $targets -RequireCopilotUrl
Assert-Yaku2612 ($null -ne $pickedTarget -and $pickedTarget.id -eq 't2') 'Select-YakuSingleCdpTarget が /home?auth=2 を最優先選択' ("picked=$($pickedTarget.id)")

# A2: 入力整合性 4 パターン (C91-04)
$zwsp = [string][char]0x200B
$zwnj = [string][char]0x200C
$nbsp = [string][char]0x00A0
$int1 = Test-YakuCopilotInputIntegrity -Expected '続けて' -Actual ($zwsp + "続けて`n`n")
Assert-Yaku2612 ($int1.Ok -and $int1.CompactMatch) '入力整合性1: 短文3文字＋Lexical空改行/ゼロ幅は一致' ("ok=$($int1.Ok) compact=$($int1.CompactMatch)")

$multiExpected = "行1: 売上高`n行2: 営業利益`n行3: 純利益"
$multiActual = "行1:${nbsp}売上高`n`n行2:${nbsp}営業利益`n`n行3:${nbsp}純利益${zwnj}"
$int2 = Test-YakuCopilotInputIntegrity -Expected $multiExpected -Actual $multiActual
Assert-Yaku2612 ($int2.Ok -and $int2.CompactMatch) '入力整合性2: 複数行の \n→\n\n・NBSP・ゼロ幅変化は一致' ("ok=$($int2.Ok) len=$($int2.ExpectedLength)->$($int2.ActualLength)")

$int3 = Test-YakuCopilotInputIntegrity -Expected 'ABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890' -Actual 'ABCDEFGHIJKLMNOPQRSTUV'
Assert-Yaku2612 (-not $int3.Ok -and -not $int3.CompactMatch -and $int3.ActualCompactLength -lt $int3.ExpectedCompactLength) '入力整合性3: 末尾切り詰めは不一致＋不足として検出' ("actual=$($int3.ActualCompactLength) expected=$($int3.ExpectedCompactLength)")

$int4 = Test-YakuCopilotInputIntegrity -Expected '新しいプロンプト本文' -Actual "前回の残存テキスト`n新しいプロンプト本文"
Assert-Yaku2612 (-not $int4.Ok -and -not $int4.CompactMatch -and $int4.ActualCompactLength -gt $int4.ExpectedCompactLength) '入力整合性4: 残存テキスト前置は不一致＋超過として検出' ("actual=$($int4.ActualCompactLength) expected=$($int4.ExpectedCompactLength)")

# A3: Edge 起動引数 (C91-11)
$spec = Get-YakuEdgeLaunchSpec -Port 9433 -Url 'https://m365.cloud.microsoft/home'
Assert-Yaku2612 ($spec.Arguments.Contains('--hide-crash-restore-bubble') -and $spec.Arguments.Contains('--disable-session-crashed-bubble') -and $spec.Arguments.Contains('--no-default-browser-check')) 'Edge起動引数に復元バブル抑止フラグが含まれる' $spec.Arguments

# A4: copilotFirstActivityTimeoutMs 既定値 45000 ＆ 旧既定 10000→45000 移行 ＆ ユーザー設定尊重 (C91-03, X91-03)
$tmpSetRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('YakuLingo-set2612-' + [guid]::NewGuid().ToString('N'))
$tmpDataDir = Join-Path ([System.IO.Path]::GetTempPath()) ('YakuLingo-data2612-' + [guid]::NewGuid().ToString('N'))
$prevDataDir = $env:YAKULINGO_DATA_DIR
$env:YAKULINGO_DATA_DIR = $tmpDataDir
try {
    $cfgDir = Join-Path $tmpSetRoot 'config'
    New-Item -ItemType Directory -Path $cfgDir -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $root 'config\settings.template.json') -Destination (Join-Path $cfgDir 'settings.template.json') -Force
    $sDefault = Read-YakuSettings -Root $tmpSetRoot
    Assert-Yaku2612 ([int]$sDefault.copilotFirstActivityTimeoutMs -eq 45000) 'copilotFirstActivityTimeoutMs の既定値が 45000' ("actual=$($sDefault.copilotFirstActivityTimeoutMs)")
    $uPath = Get-YakuUserSettingsPath
    $uDir = Split-Path -Parent $uPath
    if (-not (Test-Path -LiteralPath $uDir)) { New-Item -ItemType Directory -Path $uDir -Force | Out-Null }
    [System.IO.File]::WriteAllText($uPath, '{"copilotFirstActivityTimeoutMs":10000}', (New-Object System.Text.UTF8Encoding($true)))
    $sMigrated = Read-YakuSettings -Root $tmpSetRoot
    $persistedMigrated = (Get-Content -LiteralPath $uPath -Raw -Encoding UTF8 | ConvertFrom-Json).copilotFirstActivityTimeoutMs
    Assert-Yaku2612 ([int]$sMigrated.copilotFirstActivityTimeoutMs -eq 45000 -and [int]$persistedMigrated -eq 45000) 'X91-03: 旧既定値 copilotFirstActivityTimeoutMs=10000 を 45000 へ移行し書き戻す' ("actual=$($sMigrated.copilotFirstActivityTimeoutMs) persisted=$persistedMigrated")
    [System.IO.File]::WriteAllText($uPath, '{"copilotFirstActivityTimeoutMs":12000}', (New-Object System.Text.UTF8Encoding($true)))
    $sUser = Read-YakuSettings -Root $tmpSetRoot
    Assert-Yaku2612 ([int]$sUser.copilotFirstActivityTimeoutMs -eq 12000) 'X91-03: 利用者が明示設定した copilotFirstActivityTimeoutMs=12000 を維持' ("actual=$($sUser.copilotFirstActivityTimeoutMs)")
    # R2-05: 読み取り専用の設定ファイルで移行が走っても .invalid へ退避されず 45000 で動作する
    [System.IO.File]::WriteAllText($uPath, '{"copilotFirstActivityTimeoutMs":10000,"copilot_model":"custom"}', (New-Object System.Text.UTF8Encoding($true)))
    [System.IO.File]::SetAttributes($uPath, [System.IO.FileAttributes]::ReadOnly)
    try {
        $sReadOnly = Read-YakuSettings -Root $tmpSetRoot
        $invalidBaks = @(Get-ChildItem -LiteralPath $uDir -Filter '*.invalid-*.bak' -ErrorAction SilentlyContinue)
        $stillExists = Test-Path -LiteralPath $uPath -PathType Leaf
        $rawAfterRo = if ($stillExists) { Get-Content -LiteralPath $uPath -Raw -Encoding UTF8 } else { '' }
        Assert-Yaku2612 ([int]$sReadOnly.copilotFirstActivityTimeoutMs -eq 45000 -and [string]$sReadOnly.copilot_model -eq 'custom' -and $stillExists -and $invalidBaks.Count -eq 0 -and $rawAfterRo.Contains('10000')) 'R2-05: 読み取り専用設定ファイルは .invalid 退避されず合成済み 45000 で動作する' ("timeout=$($sReadOnly.copilotFirstActivityTimeoutMs) model=$($sReadOnly.copilot_model) exists=$stillExists baks=$($invalidBaks.Count)")
    } finally {
        if (Test-Path -LiteralPath $uPath -PathType Leaf) {
            try { [System.IO.File]::SetAttributes($uPath, [System.IO.FileAttributes]::Normal) } catch {}
        }
    }
} finally {
    if ([string]::IsNullOrEmpty($prevDataDir)) { Remove-Item Env:YAKULINGO_DATA_DIR -ErrorAction SilentlyContinue } else { $env:YAKULINGO_DATA_DIR = $prevDataDir }
    if (Test-Path -LiteralPath $tmpSetRoot) { Remove-Item -LiteralPath $tmpSetRoot -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $tmpDataDir) { Remove-Item -LiteralPath $tmpDataDir -Recurse -Force -ErrorAction SilentlyContinue }
}

# A5: FileTranslation.ps1 の拒否先行検知 (C91-07, R2-08) と RESPONSE_END_MARKER_MISSING 分割再試行条件 (C91-06 #5, X91-08, X91-12)
$refusalErr = ''
try { $null = Parse-YakuNumberedBatchResponse -Raw '申し訳ございませんが対応できません。' -ExpectedIds @(1) -RequestId '0123456789abcdef0123456789abcdef' } catch { $refusalErr = $_.Exception.Message }
Assert-Yaku2612 ($refusalErr -match '^COPILOT_REFUSAL:') 'R2-08: 終端マーカーなしの純粋な拒否文が COPILOT_REFUSAL として検知される（ログイン切れ扱いしない）' $refusalErr
$loginPromptErr = ''
try { $null = Parse-YakuNumberedBatchResponse -Raw 'セッションの有効期限が切れました。ログインしてください。' -ExpectedIds @(1) -RequestId '0123456789abcdef0123456789abcdef' } catch { $loginPromptErr = $_.Exception.Message }
Assert-Yaku2612 ($loginPromptErr -match '^COPILOT_REFUSAL_OR_LOGIN:') 'R2-08: ログイン要求文は従来どおり COPILOT_REFUSAL_OR_LOGIN として検知される' $loginPromptErr
# R3-04: [[ID:n]] n. の項目が取れている正常な訳文は「log in」「申し訳」「応答できません」を含んでも拒否／ログイン扱いにしない
$r3Rid = '0123456789abcdef0123456789abcdef'
$r3LoginOk = $null; $r3LoginErr = ''
try { $r3LoginOk = Parse-YakuNumberedBatchResponse -Raw ("[[ID:1]] 1. Please log in to the portal.`n[[ID:2]] 2. Sign in with your account.`nYAKULINGO_END:" + $r3Rid) -ExpectedIds @(1, 2) -RequestId $r3Rid } catch { $r3LoginErr = $_.Exception.Message }
Assert-Yaku2612 ($null -ne $r3LoginOk -and [int]$r3LoginOk.ReceivedCount -eq 2 -and ([string]$r3LoginOk.Items[1]).Contains('log in') -and [string]::IsNullOrEmpty($r3LoginErr)) 'R3-04: 項目が取れている訳文に log in / Sign in が含まれても COPILOT_REFUSAL_OR_LOGIN にしない' ("err=$r3LoginErr count=$(if ($r3LoginOk) { $r3LoginOk.ReceivedCount })")
$r3SorryOk = $null; $r3SorryErr = ''
try { $r3SorryOk = Parse-YakuNumberedBatchResponse -Raw ("[[ID:1]] 1. 申し訳ありませんが、サーバーが応答できません。`n[[ID:2]] 2. I cannot attend the meeting.`nYAKULINGO_END:" + $r3Rid) -ExpectedIds @(1, 2) -RequestId $r3Rid } catch { $r3SorryErr = $_.Exception.Message }
Assert-Yaku2612 ($null -ne $r3SorryOk -and [int]$r3SorryOk.ReceivedCount -eq 2 -and ([string]$r3SorryOk.Items[1]).Contains('応答できません') -and [string]::IsNullOrEmpty($r3SorryErr)) 'R3-04: 項目が取れている訳文に「申し訳」「応答できません」「I cannot」が含まれても COPILOT_REFUSAL にしない' ("err=$r3SorryErr count=$(if ($r3SorryOk) { $r3SorryOk.ReceivedCount })")
$r3EnRefErr = ''
try { $null = Parse-YakuNumberedBatchResponse -Raw ("I cannot help with translating this content.`nYAKULINGO_END:" + $r3Rid) -ExpectedIds @(1) -RequestId $r3Rid } catch { $r3EnRefErr = $_.Exception.Message }
$r3WrongIdErr = ''
try { $null = Parse-YakuNumberedBatchResponse -Raw '[[ID:9]] 9. 申し訳ございませんが対応できません。' -ExpectedIds @(1) -RequestId $r3Rid } catch { $r3WrongIdErr = $_.Exception.Message }
Assert-Yaku2612 ($r3EnRefErr -match '^COPILOT_REFUSAL:' -and $r3WrongIdErr -match '^COPILOT_REFUSAL:') 'R3-04: 期待する項目が 1 件も取れない拒否文（終端マーカー付き英文・期待外 ID のみ）は従来どおり COPILOT_REFUSAL' ("en=$r3EnRefErr wrongId=$r3WrongIdErr")

$a5TmpDataDir = Join-Path ([System.IO.Path]::GetTempPath()) ('YakuLingo-a5data-' + [guid]::NewGuid().ToString('N'))
$a5PrevDataDir = $env:YAKULINGO_DATA_DIR
$env:YAKULINGO_DATA_DIR = $a5TmpDataDir
$origInvokePrompt = (Get-Item Function:\Invoke-YakuCopilotPrompt).ScriptBlock
$script:SplitRetryCalls = 0
$script:SplitRetryMode = 'incomplete-2items'
try {
    Set-Item Function:\Invoke-YakuCopilotPrompt -Value {
        param($Prompt, $Settings, [switch]$SkipFreshChatWait, $AnswerFormat, [switch]$PreserveEndMarker, $Warnings, $ProgressState)
        $script:SplitRetryCalls++
        if ($script:SplitRetryMode -eq 'incomplete-2items' -and $script:SplitRetryCalls -eq 1) {
            throw 'RESPONSE_END_MARKER_MISSING: mock truncated batch Context=Wait-YakuCopilotResponse Error= Reason=incomplete-output-stopped'
        }
        if ($script:SplitRetryMode -eq 'deadline-exceeded') {
            throw 'RESPONSE_END_MARKER_MISSING: mock overall timeout Context=Wait-YakuCopilotResponse Error= Reason=deadline-exceeded'
        }
        if ($script:SplitRetryMode -eq 'incomplete-1item') {
            throw 'RESPONSE_END_MARKER_MISSING: mock single item stopped Context=Wait-YakuCopilotResponse Error= Reason=incomplete-output-stopped'
        }
        $m = [regex]::Match($Prompt, 'YAKULINGO_END:([a-fA-F0-9]{32})')
        $reqId = if ($m.Success) { $m.Groups[1].Value } else { '0123456789abcdef0123456789abcdef' }
        $sec = [regex]::Match($Prompt, '(?s)===INPUT_TEXT:[^=]+===(.*?)===END_INPUT_TEXT:[^=]+===')
        $bodyPart = if ($sec.Success) { $sec.Groups[1].Value } else { $Prompt }
        $ids = @([regex]::Matches($bodyPart, '(?m)^\s*\[\[ID:(\d+)\]\]\s+\1\.') | ForEach-Object { [int]$_.Groups[1].Value })
        $lines = foreach ($id in $ids) { "[[ID:$id]] $id. Translated item $id" }
        return (($lines -join "`n") + "`nYAKULINGO_END:$reqId")
    }
    $a5Settings = Read-YakuSettings -Root $root
    $splitItems = @(
        [pscustomobject]@{ Index = 1; Text = ('売上高の推移に関する詳細な説明です。' * 15); BlockIds = @('b1') },
        [pscustomobject]@{ Index = 2; Text = ('営業利益の増減要因に関する詳細な説明です。' * 15); BlockIds = @('b2') }
    )
    $splitWarnings = New-Object System.Collections.Generic.List[object]
    $splitCtx = @{ BatchOrdinal = 0; TotalBatches = 1; UniqueTotal = 2; TranslatedSoFar = 0; CacheHits = 0; CopilotCalls = 0 }
    $splitMap = Invoke-YakuFileTranslationItems -Root $root -Items $splitItems -Settings $a5Settings -Direction 'to_en' -MaxChars 800 -Warnings $splitWarnings -ProgressState $null -Context $splitCtx -Depth 0
    $hasTruncWarn = (@($splitWarnings | Where-Object { $_.Category -eq 'truncated-retry' }).Count -ge 1)
    Assert-Yaku2612 ($splitMap.Count -eq 2 -and $hasTruncWarn -and $script:SplitRetryCalls -ge 2) 'X91-08: incomplete-output-stopped かつ複数項目で半減分割リトライが発動し完走する' ("count=$($splitMap.Count) calls=$script:SplitRetryCalls warn=$hasTruncWarn")

    # 全体タイムアウト (deadline-exceeded) では再帰分割しない
    $script:SplitRetryCalls = 0
    $script:SplitRetryMode = 'deadline-exceeded'
    $deadlineThrew = $false
    try {
        $null = Invoke-YakuFileTranslationItems -Root $root -Items $splitItems -Settings $a5Settings -Direction 'to_en' -MaxChars 800 -Warnings (New-Object System.Collections.Generic.List[object]) -ProgressState $null -Context @{ BatchOrdinal=0; TotalBatches=1; UniqueTotal=2; TranslatedSoFar=0; CacheHits=0; CopilotCalls=0 } -Depth 0
    } catch { $deadlineThrew = ($_.Exception.Message -match 'Reason=deadline-exceeded') }
    Assert-Yaku2612 ($deadlineThrew -and $script:SplitRetryCalls -eq 1) 'X91-08: 全体タイムアウト (deadline-exceeded) では分割再帰せず 1 回で失敗する' ("threw=$deadlineThrew calls=$script:SplitRetryCalls")

    # 単一項目 (Items.Count == 1) では incomplete-output-stopped でも再帰しない
    $script:SplitRetryCalls = 0
    $script:SplitRetryMode = 'incomplete-1item'
    $singleThrew = $false
    $singleItem = @([pscustomobject]@{ Index = 1; Text = ('売上高の推移に関する詳細な説明です。' * 15); BlockIds = @('b1') })
    try {
        $null = Invoke-YakuFileTranslationItems -Root $root -Items $singleItem -Settings $a5Settings -Direction 'to_en' -MaxChars 800 -Warnings (New-Object System.Collections.Generic.List[object]) -ProgressState $null -Context @{ BatchOrdinal=0; TotalBatches=1; UniqueTotal=1; TranslatedSoFar=0; CacheHits=0; CopilotCalls=0 } -Depth 0
    } catch { $singleThrew = ($_.Exception.Message -match 'Reason=incomplete-output-stopped') }
    Assert-Yaku2612 ($singleThrew -and $script:SplitRetryCalls -eq 1) 'X91-08: 単一項目 (Items.Count=1) では incomplete-output-stopped でも再帰しない' ("threw=$singleThrew calls=$script:SplitRetryCalls")
} finally {
    Set-Item Function:\Invoke-YakuCopilotPrompt -Value $origInvokePrompt
    Remove-Variable -Name SplitRetryCalls -Scope Script -ErrorAction SilentlyContinue
    Remove-Variable -Name SplitRetryMode -Scope Script -ErrorAction SilentlyContinue
    if ([string]::IsNullOrEmpty($a5PrevDataDir)) { Remove-Item Env:YAKULINGO_DATA_DIR -ErrorAction SilentlyContinue } else { $env:YAKULINGO_DATA_DIR = $a5PrevDataDir }
    if (Test-Path -LiteralPath $a5TmpDataDir) { Remove-Item -LiteralPath $a5TmpDataDir -Recurse -Force -ErrorAction SilentlyContinue }
}

# A7: X91-10 DOM 由来拒否 (COPILOT_REFUSAL) とログイン切れ (COPILOT_REFUSAL_OR_LOGIN) の分離
$refusalFriendly = Get-YakuFriendlyError -Message 'COPILOT_REFUSAL: Copilotが翻訳要求に応答しませんでした。Detail=申し訳ございませんが応答できません。'
Assert-Yaku2612 ($refusalFriendly.Message -like '*応答しませんでした*' -and $refusalFriendly.Message -notlike '*ログイン*') 'X91-10: COPILOT_REFUSAL はログイン切れ案内ではなく応答拒否文言へ変換される' ("msg=$($refusalFriendly.Message)")
$compatLoginFriendly = Get-YakuFriendlyError -Message 'COPILOT_REFUSAL_OR_LOGIN: 拒否・ログイン要求'
Assert-Yaku2612 ($compatLoginFriendly.Message -like '*ログイン*') 'X91-10: 既存の COPILOT_REFUSAL_OR_LOGIN は従来どおりログイン案内を維持' ("msg=$($compatLoginFriendly.Message)")
$serverPathA7 = Join-Path $root 'src\Server.ps1'
$tokA7 = $null; $errA7 = $null
$astA7 = [System.Management.Automation.Language.Parser]::ParseFile($serverPathA7, [ref]$tokA7, [ref]$errA7)
foreach ($fn in @($astA7.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false))) {
    if ($fn.Name -eq 'Test-YakuCopilotConnectionLostMessage') { . ([scriptblock]::Create($fn.Extent.Text)) }
}
Assert-Yaku2612 (-not (Test-YakuCopilotConnectionLostMessage -Message 'COPILOT_REFUSAL: Copilotが翻訳要求に応答しませんでした。')) 'X91-10: COPILOT_REFUSAL は warmup 再接続トリガーへ流さない'
Assert-Yaku2612 (Test-YakuCopilotConnectionLostMessage -Message 'COPILOT_REFUSAL_OR_LOGIN: 既存経路') 'X91-10: 既存の COPILOT_REFUSAL_OR_LOGIN は warmup 再接続トリガー互換を維持'

# A6: Open-Copilot-Login.ps1 の $page 再取得構文検証 (C91-13)
$loginSrc = Get-Content -LiteralPath (Join-Path $root 'tools\Open-Copilot-Login.ps1') -Raw -Encoding UTF8
Assert-Yaku2612 ($loginSrc.Contains('function Resolve-YakuLoginPageTarget') -and $loginSrc.Contains('Remove-YakuCdpCachedSocket') -and $loginSrc.Contains('$page = $reacquired')) 'Open-Copilot-Login.ps1 に $page 再取得ロジックがある'

# =========================================================================
# Part B: ヘッドレス Edge＋ローカル HTML フィクスチャによる本番 JS DOM テスト
# =========================================================================
Write-Host 'Part B: オフライン ヘッドレス Edge 本番 JS DOM テスト (C91-02, C91-03, C91-05, C91-06, C91-07, C91-08)' -ForegroundColor Cyan

function Get-YakuTestFreePort {
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
    $listener.Start()
    $p = ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
    $listener.Stop()
    return [int]$p
}

$workDir = Join-Path ([System.IO.Path]::GetTempPath()) ('YakuLingo-dom2612-' + [guid]::NewGuid().ToString('N'))
$edgeProfile = Join-Path $workDir 'edge-profile'
$fixtureDir = Join-Path $workDir 'fixtures'
New-Item -ItemType Directory -Path $fixtureDir -Force | Out-Null
New-Item -ItemType Directory -Path $edgeProfile -Force | Out-Null

# テスト用の本番 JS 抜粋ヘルパー（CopilotClient.ps1 の本番実装から直接読み出す）
$copilotSource = Get-Content -LiteralPath (Join-Path $root 'src\CopilotClient.ps1') -Raw -Encoding UTF8
$freshBodyMatch = [regex]::Match($copilotSource, "(?s)function Invoke-YakuCopilotFreshChat \{.*?\$body = @'\r?\n(.*?)\r?\n'@")
Assert-Yaku2612 $freshBodyMatch.Success '本番 Invoke-YakuCopilotFreshChat の JS 本体を抽出できる'
$freshJsTemplate = if ($freshBodyMatch.Success) { $freshBodyMatch.Groups[1].Value } else { '' }

$silentBodyMatch = [regex]::Match($copilotSource, "(?s)function Invoke-YakuCopilotSilentStartConfirmation \{.*?\$body = @'\r?\n(.*?)\r?\n'@")
Assert-Yaku2612 $silentBodyMatch.Success '本番 Invoke-YakuCopilotSilentStartConfirmation の JS 本体を抽出できる'
$silentJsTemplate = if ($silentBodyMatch.Success) { $silentBodyMatch.Groups[1].Value } else { '' }

$readyWaitBodyMatch = [regex]::Match($copilotSource, "(?s)function Wait-YakuCopilotInputReadyState \{.*?\$body = @'\r?\n(.*?)\r?\n'@")
Assert-Yaku2612 $readyWaitBodyMatch.Success '本番 Wait-YakuCopilotInputReadyState の JS 本体を抽出できる'
$readyWaitJsTemplate = if ($readyWaitBodyMatch.Success) { $readyWaitBodyMatch.Groups[1].Value } else { '' }

$clickRecorder = '<script>window.__clicks=[];document.addEventListener("click",function(e){var b=e.target.closest("button,a,[role=button],[role=link],[role=menuitem]");if(b){window.__clicks.push(b.getAttribute("aria-label")||b.textContent.trim());}},true);</script>'

$fixtures = @{
    'home_empty.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<nav>
  <a href="/home" aria-label="新規" onclick="event.preventDefault();">新規</a>
  <button type="button" aria-label="一時的なチャット" aria-pressed="false">一時的なチャット</button>
</nav>
<main>
  <div class="recommendations">$('おすすめプロンプトカード ' * 450)</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="新しいボイス チャットを開始します">Voice</button>
  </div>
</main>
</body></html>
"@
    'chat_with_history.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<nav>
  <a href="/home" aria-label="新規" onclick="event.preventDefault();document.getElementById('conv').innerHTML='';">新規</a>
  <button type="button" aria-label="一時的なチャット" aria-pressed="false">一時的なチャット</button>
  <div role="tree"><div role="treeitem"><a href="/chat/conversation/old-1">過去のチャット</a></div></div>
</nav>
<main>
  <div id="conv">
    <div data-testid="user-message">前回の質問</div>
    <div data-content="ai-message"><div data-testid="markdown-reply">前回の回答</div></div>
  </div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="新しいボイス チャットを開始します">Voice</button>
  </div>
</main>
</body></html>
"@
    'chat_no_new_button.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<nav>
  <button type="button" aria-label="一時的なチャット" aria-pressed="false">一時的なチャット</button>
  <button type="button" aria-label="チャット履歴">チャット履歴</button>
  <button type="button" aria-label="新しいチャットを開く" aria-haspopup="menu">メニュー</button>
  <div role="listitem"><a href="/chat/conversation/old-2">新しいチャットについて</a></div>
</nav>
<main>
  <div data-testid="user-message">前回の質問</div>
  <div data-content="ai-message"><div data-testid="markdown-reply">前回の回答</div></div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="新しいボイス チャットを開始します">Voice</button>
  </div>
</main>
</body></html>
"@
    'temp_chat_on.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<nav>
  <button id="tempBtn" type="button" aria-label="一時的なチャット" aria-pressed="true" onclick="this.setAttribute('aria-pressed','false')">一時的なチャット</button>
</nav>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'send_buttons.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<header>
  <button type="button" aria-label="フィードバックを送信" style="width:80px;height:30px;">フィードバックを送信</button>
  <button type="button" aria-label="Send feedback" style="width:80px;height:30px;">Send feedback</button>
  <button type="button" aria-label="Send message to Copilot" style="width:80px;height:30px;">Outside Send</button>
</header>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;">翻訳対象テキスト</div>
    <button id="realSend" type="button" aria-label="Send message to Copilot" style="width:40px;height:32px;">Send</button>
  </div>
</main>
</body></html>
"@
    'send_outside_rejected.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<header>
  <button type="button" aria-label="フィードバックを送信" style="width:80px;height:30px;">フィードバックを送信</button>
  <button type="button" aria-label="Send message to Copilot" style="width:80px;height:30px;">Outside Send</button>
</header>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;">本文</div>
  </div>
</main>
</body></html>
"@
    'thinking_and_stop.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<main>
  <div data-testid="user-message">翻訳してください</div>
  <div data-testid="cot-1-activity-panel">
    <details open><summary>12s 間の推論</summary><div>コーディングと実行</div></details>
  </div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="画面共有を停止" style="width:40px;height:32px;">共有停止</button>
    <button type="button" aria-label="応答を停止" style="width:40px;height:32px;">停止</button>
  </div>
</main>
</body></html>
"@
    'response_extraction.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div data-content="ai-message" class="fai-CopilotMessage">
    <div data-testid="markdown-reply">OLD_ANSWER</div>
  </div>
  <div data-content="ai-message" class="fai-CopilotMessage">
    <div data-testid="cot-2-activity-panel">内部推論: これは回答本文に含めてはいけない</div>
    <div data-testid="markdown-reply" aria-hidden="true">
      <p>FULL_TEXT:</p>
      <p>Final translated answer<sup aria-hidden="true">[99]</sup></p>
    </div>
  </div>
</main>
</body></html>
"@
    'followup_chip_stop.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<main>
  <div data-content="ai-message"><div data-testid="markdown-reply">FULL_TEXT: Done YAKULINGO_END:0123456789abcdef0123456789abcdef</div></div>
  <div class="suggestions" style="margin-bottom:260px;">
    <button type="button" aria-label="生産停止の影響を分析して" style="width:240px;height:36px;">生産停止の影響を分析して</button>
    <button type="button" style="width:200px;height:36px;">会議を中止する連絡文</button>
    <button type="button" style="width:80px;height:36px;">停止</button>
  </div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="送信" style="width:40px;height:32px;">送信</button>
  </div>
</main>
</body></html>
"@
    'generic_composer_stop.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" style="width:60px;height:32px;">停止</button>
  </div>
</main>
</body></html>
"@
    'thinking_false_positive.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<aside><div role="progressbar" style="width:40px;height:12px;"></div></aside>
<main>
  <div style="height:400px;">
    <div aria-busy="true" style="width:40px;height:20px;"></div>
  </div>
  <div data-testid="user-message">翻訳してください</div>
  <div data-content="ai-message"><div data-testid="markdown-reply">回答本文です</div></div>
  <div class="followup-area">
    <button type="button" style="width:180px;height:32px;"><span>市場分析を詳しく</span></button>
    <button type="button" style="width:180px;height:32px;"><span>分析中レポートを見る</span></button>
    <div style="width:180px;height:24px;">推論モデルの比較</div>
    <div style="width:180px;height:24px;">Thinking</div>
  </div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'login_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" aria-label="セッションの有効期限が切れました" style="width:320px;height:200px;">
  <p>セッションの有効期限が切れました。再度サインインしてください。</p>
  <button type="button" aria-label="サインイン">サインイン</button>
  <button type="button" aria-label="閉じる">閉じる</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'notice_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" class="fui-DialogSurface" aria-label="新機能のお知らせ" style="width:320px;height:200px;">
  <p>新しいモデルが利用可能になりました。</p>
  <button type="button" class="fui-Button" aria-label="送信">送信</button>
  <button type="button" class="fui-Button" aria-label="閉じる" onclick="this.closest('[role=dialog]').remove()">閉じる</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'login_soft_button.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <p>Microsoft 365 Copilot を開始するにはサインインしてください。</p>
  <button type="button" style="width:120px;height:36px;">サインイン</button>
</main>
</body></html>
"@
    'enter_guard.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div id="guardDialog" role="dialog" style="display:none;width:320px;height:160px;">
  <p>確認ダイアログ</p>
  <button id="dlgOk" type="button">続行</button>
</div>
<main>
  <button id="otherBtn" type="button" style="width:120px;height:32px;">別ボタン</button>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;">送信予定のプロンプト本文テキストです。Stage 3 ガード検証用の十分な長さの文字列です。</div>
  </div>
</main>
</body></html>
"@
    'refusal_reply.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div data-content="ai-message" class="fai-CopilotMessage">
    <div data-testid="markdown-reply">申し訳ございませんが、それに応答できません。</div>
  </div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'live_region_marker.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div aria-live="polite" class="fui-MessageBar" style="width:100px;height:20px;">エラーが発生しました</div>
  <div role="status" class="fui-MessageBar" style="width:200px;height:20px;">FULL_TEXT: エラーが発生しました YAKULINGO_END:0123456789abcdef0123456789abcdef</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'rate_limit_banner.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div role="alert" class="fui-MessageBar">利用回数の上限に達しました。しばらく時間を置いてから再度お試しください。</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'auto_fallback_banner.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div role="status" class="fui-MessageBar">今週の GPT 利用上限に達したため、現在は Auto を使用しています。</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'security_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" aria-label="セキュリティ確認" style="width:320px;height:200px;">
  <p>ロボットではないことを確認してください (Security check)</p>
  <button type="button" aria-label="Cancel">Cancel</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'survey_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" class="obf-Dialog" style="width:320px;height:200px;">
  <p>ご意見をお聞かせください (Feedback survey)</p>
  <button type="button" aria-label="キャンセル" onclick="this.closest('[role=dialog]').remove()">キャンセル</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'login_hydration.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <p>認証済み環境を読み込んでいます。サインイン手順についてはこちらをご覧ください。</p>
</main>
</body></html>
"@
    'login_password.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Sign in</title></head><body>
<form>
  <input type="email" name="loginfmt" style="width:200px;height:30px;">
  <input type="password" name="passwd" style="width:200px;height:30px;">
</form>
</body></html>
"@
    'stop_with_esc.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
    <button type="button" aria-label="応答を停止 (Esc)" style="width:60px;height:32px;">停止</button>
  </div>
</main>
</body></html>
"@
    'identity_verify_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" aria-label="Verify your identity" style="width:320px;height:200px;">
  <p>本人確認してください。Authenticator で承認してください。</p>
  <button type="button" aria-label="閉じる" onclick="this.closest('[role=dialog]').remove()">閉じる</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'notice_general_auth.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div role="status" class="fui-MessageBar">管理者の承認が必要な機能があります。認証の設定は管理センターで確認できます。Verify your settings to approve new apps.</div>
  <div role="alert" data-testid="usage-banner">週次の使用量の上限に近づいています。You are approaching your usage limit. You've almost reached your daily limit. Rate limit: 50 messages per day.</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'notice_security_banner.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div role="alert" class="fui-MessageBar">セキュリティ確認：続行するには人間であることを確認してください。</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'notice_limit_reached_en.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
<main>
  <div role="alert" class="fui-MessageBar">You've reached your daily limit. Please come back tomorrow.</div>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
    'unclassified_dialog.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<div role="dialog" aria-label="確認" style="width:320px;height:200px;">
  <p>この操作を続行してもよろしいですか？</p>
  <button type="button" aria-label="閉じる" onclick="this.closest('[role=dialog]').remove()">閉じる</button>
</div>
<main>
  <div class="fai-BebopLiteChatInput__inputWrapper">
    <div id="m365-chat-editor-target-element" contenteditable="true" role="textbox" style="width:400px;height:40px;"></div>
  </div>
</main>
</body></html>
"@
}

foreach ($k in $fixtures.Keys) {
    [System.IO.File]::WriteAllText((Join-Path $fixtureDir $k), $fixtures[$k], (New-Object System.Text.UTF8Encoding($false)))
}

$edgePath = Get-YakuEdgePath
$cdpPort = Get-YakuTestFreePort
$edgeProc = $null
$page = $null
$partBPrevDataDir = $env:YAKULINGO_DATA_DIR
$env:YAKULINGO_DATA_DIR = (Join-Path $workDir 'data')
try {
    $edgeArgs = @(
        '--headless=new',
        "--remote-debugging-port=$cdpPort",
        '--remote-debugging-address=127.0.0.1',
        "--user-data-dir=`"$edgeProfile`"",
        '--no-first-run',
        '--no-default-browser-check',
        '--disable-extensions',
        '--hide-crash-restore-bubble',
        '--disable-session-crashed-bubble',
        '--window-size=1280,900',
        'about:blank'
    )
    $edgeProc = Start-Process -FilePath $edgePath -ArgumentList $edgeArgs -PassThru
    $dl = (Get-Date).AddSeconds(30)
    $ready = $false
    while ((Get-Date) -lt $dl) {
        try { $null = Get-YakuDevToolsVersion -Port $cdpPort -TimeoutSec 2; $ready = $true; break } catch { Start-Sleep -Milliseconds 250 }
    }
    Assert-Yaku2612 $ready "ヘッドレス Edge CDP 起動成功 (port=$cdpPort)"
    if (-not $ready) { throw 'Headless Edge did not start.' }

    $page = New-YakuCdpPage -Port $cdpPort -Url 'about:blank'
    Assert-Yaku2612 ($null -ne $page -and -not [string]::IsNullOrWhiteSpace([string]$page.webSocketDebuggerUrl)) 'テスト専用タブ作成'

    function Open-FixturePage {
        param([string]$FileName)
        $uri = ([System.Uri](Join-Path $fixtureDir $FileName)).AbsoluteUri
        $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $page) -Method 'Page.navigate' -Params @{ url = $uri } -TimeoutSeconds 15
        $waitDl = (Get-Date).AddSeconds(15)
        while ((Get-Date) -lt $waitDl) {
            try {
                $rs = Invoke-YakuCdpEval -Page $page -Expression 'document.readyState' -TimeoutSeconds 5
                if ([string]$rs -eq 'complete') { break }
            } catch {}
            Start-Sleep -Milliseconds 120
        }
    }

    function Invoke-PatchedUrlEval {
        param([string]$Body, [string]$MockUrl)
        $expr = New-YakuCopilotDomExpression -Body $Body
        $u = [System.Uri]$MockUrl
        $urlJson = $MockUrl | ConvertTo-Json -Compress
        $hostJson = $u.Host | ConvertTo-Json -Compress
        $protoJson = ($u.Scheme + ':') | ConvertTo-Json -Compress
        $patched = [regex]::Replace($expr, 'location\.href(?!\s*=(?!=))', $urlJson)
        $patched = [regex]::Replace($patched, 'location\.hostname(?!\s*=(?!=))', $hostJson)
        $patched = [regex]::Replace($patched, 'location\.protocol(?!\s*=(?!=))', $protoJson)
        return (Invoke-YakuCdpEval -Page $page -Expression $patched -TimeoutSeconds 15)
    }

    # B1: 空の /home（フィード長 > 4000）→ fresh 判定（クリック 0 回）＆ /chat は 4000 字上限維持 (X91-04)
    Open-FixturePage 'home_empty.html'
    $stHome = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stHome.inputReady -eq $true -and $stHome.responseCount -eq 0 -and $stHome.userMessageCount -eq 0 -and $stHome.tempChatOn -eq $false -and $stHome.mainTextLength -gt 4000) 'DOM B1: 空の /home で tempChatOn=false, users=0, responses=0, mainTextLength>4000' ("mainLen=$($stHome.mainTextLength)")
    # 本番 Invoke-YakuCopilotFreshChat の JS を URL だけ /home?auth=2 として評価
    $freshHomeJs = $freshJsTemplate.Replace('__BASE_URL__', '"https://m365.cloud.microsoft/home"').Replace('__CLICK_ONLY__', 'true')
    $freshHomeRes = Invoke-PatchedUrlEval -Body $freshHomeJs -MockUrl 'https://m365.cloud.microsoft/home?auth=2'
    $clicksHome = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($freshHomeRes.ok -eq $true -and $freshHomeRes.alreadyFresh -eq $true -and $clicksHome -eq '[]') 'DOM B1: 空の /home（4000字超おすすめカードあり）でクリックせず already-fresh 通過' ("ok=$($freshHomeRes.ok) reason=$($freshHomeRes.reason) clicks=$clicksHome")
    # X91-04: 旧 /chat ルートでは本文 4000 字超のとき already-fresh にしない
    $freshChatRouteRes = Invoke-PatchedUrlEval -Body $freshHomeJs -MockUrl 'https://m365.cloud.microsoft/chat/'
    Assert-Yaku2612 ($freshChatRouteRes.alreadyFresh -ne $true) 'DOM B1 (X91-04): 旧 /chat ルートは本文 4000 字超を already-fresh 通過させない' ("ok=$($freshChatRouteRes.ok) alreadyFresh=$($freshChatRouteRes.alreadyFresh) reason=$($freshChatRouteRes.reason)")

    # B2: 会話あり＋新規/一時的/ボイス/履歴 → 「新規」のみ 1 回クリック
    Open-FixturePage 'chat_with_history.html'
    $freshHistJs = $freshJsTemplate.Replace('__BASE_URL__', '"https://m365.cloud.microsoft/home"').Replace('__CLICK_ONLY__', 'true')
    $freshHistRes = Invoke-PatchedUrlEval -Body $freshHistJs -MockUrl 'https://m365.cloud.microsoft/chat/conversation/old-1'
    $clicksHist = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($freshHistRes.clickResult.clicked -eq $true -and $freshHistRes.clickResult.label -eq '新規' -and $clicksHist -eq '["新規"]') 'DOM B2: 会話ありで「新規」のみ 1 回クリック（二重発火・一時チャット/ボイス/履歴誤爆なし）' ("label=$($freshHistRes.clickResult.label) clicks=$clicksHist")

    # B3: 新規ボタン不在＋危険ボタンのみ → 誤クリック 0 件
    Open-FixturePage 'chat_no_new_button.html'
    $freshNoBtnJs = $freshJsTemplate.Replace('__BASE_URL__', '"https://m365.cloud.microsoft/home"').Replace('__CLICK_ONLY__', 'true')
    $freshNoBtnRes = Invoke-PatchedUrlEval -Body $freshNoBtnJs -MockUrl 'https://m365.cloud.microsoft/chat/conversation/old-2'
    $clicksNoBtn = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($freshNoBtnRes.clickResult.clicked -eq $false -and $freshNoBtnRes.clickResult.reason -eq 'new_chat_button_not_found' -and $clicksNoBtn -eq '[]') 'DOM B3: 新規ボタン不在時は一時チャット・履歴・haspopup を一切誤クリックしない' ("reason=$($freshNoBtnRes.clickResult.reason) clicks=$clicksNoBtn")

    # B4: 一時的なチャット ON 検知＆解除
    Open-FixturePage 'temp_chat_on.html'
    $stTemp = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stTemp.tempChatOn -eq $true) 'DOM B4: 一時的なチャット ON を検知'
    $freshTempJs = $freshJsTemplate.Replace('__BASE_URL__', '"https://m365.cloud.microsoft/home"').Replace('__CLICK_ONLY__', 'true')
    $freshTempRes = Invoke-PatchedUrlEval -Body $freshTempJs -MockUrl 'https://m365.cloud.microsoft/home'
    $stTempAfter = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($freshTempRes.ok -eq $true -and $freshTempRes.alreadyFresh -eq $false -and $stTempAfter.tempChatOn -eq $false) 'DOM B4: 一時的なチャット ON は already-fresh にせずトグル OFF へ解除' ("reason=$($freshTempRes.reason) afterTemp=$($stTempAfter.tempChatOn)")

    # B5: 送信ボタン（フィードバック除外＋コンポーザー内 Send message to Copilot 許可）
    Open-FixturePage 'send_buttons.html'
    $sendBtn = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.sendButtonInfo();') -TimeoutSeconds 10
    $sendCands = @(Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.sendButtonCandidates();') -TimeoutSeconds 10)
    $feedbackRejected = @($sendCands | Where-Object { ([string]$_.ariaLabel -match 'フィードバック|feedback') -and $_.rejected -eq $true }).Count -ge 2
    Assert-Yaku2612 ($null -ne $sendBtn -and $sendBtn.id -eq 'realSend' -and $sendBtn.inChatScope -eq $true -and $feedbackRejected) 'DOM B5: コンポーザー内 Send message to Copilot を選択しフィードバック送信を除外' ("picked=$($sendBtn.id) fbRej=$feedbackRejected")

    Open-FixturePage 'send_outside_rejected.html'
    $sendOutside = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.sendButtonInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -eq $sendOutside) 'DOM B5: コンポーザー外の Send message to Copilot とフィードバックボタンは不採用'

    # B6: 進捗パネル（cot-1-activity-panel・12s 間の推論・コーディングと実行）＋停止ボタン（共有停止除外）＋初動無応答誤打ち切り防止
    Open-FixturePage 'thinking_and_stop.html'
    $think = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.thinkingInfo();') -TimeoutSeconds 10
    $stopBtn = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'const s = YakuCopilotDom.findStopButton(); return s ? { label: s.label, selector: s.selector, fromStopSelector: s.fromStopSelector } : null;') -TimeoutSeconds 10
    $stopStrict = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'const s = YakuCopilotDom.findStopButton(true); return s ? { label: s.label, selector: s.selector } : null;') -TimeoutSeconds 10
    Assert-Yaku2612 ($think.active -eq $true) 'DOM B6: cot-1-activity-panel / 12s 間の推論 / コーディングと実行 を thinkingInfo で検知' ("sel=$($think.selector) preview=$($think.preview)")
    Assert-Yaku2612 ($null -ne $stopBtn -and $stopBtn.label -eq '応答を停止' -and $null -ne $stopStrict) 'DOM B6: fai-SendButton クラス無しの「応答を停止」を検知し「画面共有を停止」を除外' ("label=$($stopBtn.label)")
    $silentJs = $silentJsTemplate.Replace('__BASELINE_JSON__', '{"latestResponseText":"","responseCount":0}').Replace('__CONFIRM_MS__', '1000')
    $silentRes = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body $silentJs) -TimeoutSeconds 10
    $clicksStop = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($silentRes.silent -eq $false -and $clicksStop -eq '[]') 'DOM B6: 推論中・停止ボタン可視時は silent=false で継続待機し停止ボタンをクリックしない' ("silent=$($silentRes.silent) kind=$($silentRes.activity.kind) clicks=$clicksStop")

    # B6b (X91-01): フォローアップ候補チップ（「生産停止の影響を分析して」等）を停止ボタン扱い・クリックしない＆汎用停止ボタンは自動クリックしない
    Open-FixturePage 'followup_chip_stop.html'
    $chipStop = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return { found: YakuCopilotDom.findStopButton(), generating: YakuCopilotDom.generating(), clickRes: await YakuCopilotDom.clickStopButton() };') -TimeoutSeconds 10
    $chipClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($null -eq $chipStop.found -and $chipStop.generating -eq $false -and $chipStop.clickRes.ok -eq $false -and $chipClicks -eq '[]') 'DOM B6b (X91-01): フォローアップチップ「生産停止の影響を分析して」等を停止扱い・クリックしない' ("gen=$($chipStop.generating) clicks=$chipClicks")

    Open-FixturePage 'generic_composer_stop.html'
    $genStop = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'const s = YakuCopilotDom.findStopButton(); const strict = YakuCopilotDom.findStopButton(true); const clickRes = await YakuCopilotDom.clickStopButton(); return { found: s ? s.label : null, strictFound: !!strict, clickOk: !!clickRes.ok };') -TimeoutSeconds 10
    $genStopClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($genStop.found -eq '停止' -and $genStop.strictFound -eq $false -and $genStop.clickOk -eq $false -and $genStopClicks -eq '[]') 'DOM B6b (X91-01): コンポーザー内の汎用「停止」は生成中検知するが自動クリックは STOP_SELECTORS 厳密候補のみ' ("found=$($genStop.found) strict=$($genStop.strictFound) clicks=$genStopClicks")

    # R2-07: 停止ラベル末尾の (Esc) 付記を許容
    Open-FixturePage 'stop_with_esc.html'
    $escStop = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'const s = YakuCopilotDom.findStopButton(); return s ? s.label : null;') -TimeoutSeconds 10
    Assert-Yaku2612 ($escStop -eq '応答を停止 (Esc)') 'DOM B6b (R2-07): 停止ラベル末尾の (Esc) 付記を許容する' ("found=$escStop")

    # B6c (X91-07): 素の「分析」「推論」「Thinking」・ボタン内テキスト・遠方 aria-busy/progressbar で thinkingInfo が誤爆しない
    Open-FixturePage 'thinking_false_positive.html'
    $thinkFp = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.thinkingInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($thinkFp.active -eq $false) 'DOM B6c (X91-07): 素の分析/推論/Thinking・ボタン・遠方 progressbar/aria-busy で thinkingInfo が誤検知しない' ("active=$($thinkFp.active) sel=$($thinkFp.selector) preview=$($thinkFp.preview)")

    # B7: 応答本文抽出（[data-content="ai-message"]・aria-hidden 非削除・引用 sup[aria-hidden] 除外・CoT 除外・包含重複除外・DOM 順末尾）
    Open-FixturePage 'response_extraction.html'
    $latest = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.latestResponse();') -TimeoutSeconds 10
    Assert-Yaku2612 ($latest.count -eq 2 -and $latest.text.Contains('Final translated answer') -and -not $latest.text.Contains('[99]') -and -not $latest.text.Contains('内部推論') -and -not $latest.text.Contains('OLD_ANSWER')) 'DOM B7 (X91-14): aria-hidden 付き markdown-reply 本文を保持しつつ sup[aria-hidden] 引用番号・CoT を除外' ("count=$($latest.count) text=$($latest.text)")

    # B8: 上限バナー検知＆Auto 切替バナー非停止
    Open-FixturePage 'rate_limit_banner.html'
    $issueLimit = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -ne $issueLimit -and $issueLimit.errorCode -eq 'COPILOT_RATE_LIMIT') 'DOM B8: 利用上限バナーを COPILOT_RATE_LIMIT として検知' ("code=$($issueLimit.errorCode)")

    Open-FixturePage 'auto_fallback_banner.html'
    $issueAuto = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -eq $issueAuto) 'DOM B8: 週次上限による Auto 切替通知はレート制限停止扱いしない'

    # B9: セキュリティ確認は絶対クリックせず検知／ログイン系は login-required 停止／アンケート・お知らせは厳密クローズ (X91-05)
    Open-FixturePage 'security_dialog.html'
    $secDlg = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.blockingDialogInfo();') -TimeoutSeconds 10
    $secIssue = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    $secClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $secClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($secDlg.securityCheckLike -eq $true -and $secIssue.errorCode -eq 'COPILOT_SECURITY_CHECK' -and $secClose.ok -eq $false -and $secClose.reason -eq 'security-check-dialog-not-auto-closed' -and $secClicks -eq '[]') 'DOM B9: セキュリティ確認ダイアログを検知し絶対に自動クリックしない' ("reason=$($secClose.reason) clicks=$secClicks")

    Open-FixturePage 'survey_dialog.html'
    $survClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $survClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($survClose.ok -eq $true -and $survClose.reason -eq 'blocking-dialog-closed' -and $survClicks -eq '["キャンセル"]') 'DOM B9: アンケートダイアログを安全に自動クローズする' ("reason=$($survClose.reason) clicks=$survClicks")

    Open-FixturePage 'login_dialog.html'
    $loginDlg = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.blockingDialogInfo();') -TimeoutSeconds 10
    $loginClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $loginDlgClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    $loginStatePs = Invoke-PatchedUrlEval -Body 'return YakuCopilotDom.state();' -MockUrl 'https://m365.cloud.microsoft/home'
    $loginPsErr = ''
    try { $null = Close-YakuCopilotBlockingDialog -Page $page -State $loginStatePs -Stage 'test-login-dlg' } catch { $loginPsErr = $_.Exception.Message }
    Assert-Yaku2612 ($loginDlg.loginLike -eq $true -and $loginClose.ok -eq $false -and $loginClose.reason -eq 'login-dialog-not-auto-closed' -and $loginDlgClicks -eq '[]' -and $loginPsErr -match 'Reason=login-required') 'DOM B9b (X91-05): ログイン系ダイアログは自動操作せず Reason=login-required で停止' ("reason=$($loginClose.reason) clicks=$loginDlgClicks err=$loginPsErr")

    Open-FixturePage 'notice_dialog.html'
    $noticeClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $noticeClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($noticeClose.ok -eq $true -and $noticeClose.reason -eq 'blocking-dialog-closed' -and $noticeClicks -eq '["閉じる"]') 'DOM B9b (X91-05): お知らせ系ダイアログは厳密完全一致（閉じる）で安全クローズし送信を押さない' ("reason=$($noticeClose.reason) clicks=$noticeClicks")

    # B9c (R2-04): 本人確認/Verify/Authenticator 系はセキュリティ確認扱いで自動操作しない／未分類ダイアログは閉じずに WARN で続行
    Open-FixturePage 'identity_verify_dialog.html'
    $idDlg = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.blockingDialogInfo();') -TimeoutSeconds 10
    $idClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $idClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    $idStatePs = Invoke-PatchedUrlEval -Body 'return YakuCopilotDom.state();' -MockUrl 'https://m365.cloud.microsoft/home'
    $idPsErr = ''
    try { $null = Close-YakuCopilotBlockingDialog -Page $page -State $idStatePs -Stage 'test-id-dlg' } catch { $idPsErr = $_.Exception.Message }
    Assert-Yaku2612 ($idDlg.securityCheckLike -eq $true -and $idClose.ok -eq $false -and $idClose.reason -eq 'security-check-dialog-not-auto-closed' -and $idClicks -eq '[]' -and $idPsErr -match '^COPILOT_SECURITY_CHECK:') 'DOM B9c (R2-04): 本人確認/Verify/Authenticator ダイアログはセキュリティ確認扱いで自動操作せず停止' ("reason=$($idClose.reason) clicks=$idClicks err=$idPsErr")

    Open-FixturePage 'unclassified_dialog.html'
    $unDlg = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.blockingDialogInfo();') -TimeoutSeconds 10
    $unClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $unClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    $unStatePs = Invoke-PatchedUrlEval -Body 'return YakuCopilotDom.state();' -MockUrl 'https://m365.cloud.microsoft/home'
    $unPsThrew = $false
    $unAfterPs = $null
    try { $unAfterPs = Close-YakuCopilotBlockingDialog -Page $page -State $unStatePs -Stage 'test-unclassified-dlg' } catch { $unPsThrew = $true }
    Assert-Yaku2612 ($unDlg.securityCheckLike -eq $false -and $unDlg.loginLike -eq $false -and $unDlg.surveyLike -eq $false -and $unDlg.announcementLike -eq $false -and $unClose.ok -eq $false -and $unClose.reason -eq 'unclassified-dialog-not-auto-closed' -and $unClicks -eq '[]' -and -not $unPsThrew -and $unAfterPs.blockingDialogCloseFailed -eq $true) 'DOM B9c (R2-04): 未分類ダイアログは自動クローズせずクリック0回・WARNで続行する' ("reason=$($unClose.reason) clicks=$unClicks threw=$unPsThrew")

    # B9d (R3-02/R3-B): 通知・バナーは狭いセキュリティ語のみで判定し、「認証」「承認」「Verify」を含む一般のお知らせ・上限接近の警告では止めない
    Open-FixturePage 'notice_general_auth.html'
    $issueGen = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -eq $issueGen) 'DOM B9d (R3-02/R3-B): 「認証」「承認」「Verify」を含む一般のお知らせ・「上限に近づいています」「approaching / almost reached」警告バナーでは停止しない' ("issue=$(if ($issueGen) { [string]$issueGen.errorCode + ' ' + [string]$issueGen.preview } else { 'null' })")
    Open-FixturePage 'notice_security_banner.html'
    $issueSecBanner = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Open-FixturePage 'notice_limit_reached_en.html'
    $issueLimEn = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -ne $issueSecBanner -and $issueSecBanner.errorCode -eq 'COPILOT_SECURITY_CHECK' -and $issueSecBanner.source -eq 'notice' -and $null -ne $issueLimEn -and $issueLimEn.errorCode -eq 'COPILOT_RATE_LIMIT') 'DOM B9d (R3-02/R3-B): 明確なセキュリティ確認バナーは COPILOT_SECURITY_CHECK、「reached your daily limit」は COPILOT_RATE_LIMIT として検知' ("sec=$(if ($issueSecBanner) { $issueSecBanner.errorCode }) lim=$(if ($issueLimEn) { $issueLimEn.errorCode })")

    # B10: サインイン判定の分離（信頼オリジン上での実質検査＋ソフト判定 10 秒持続）(X91-06, X91-12)
    Open-FixturePage 'login_hydration.html'
    $stHyd = Invoke-PatchedUrlEval -Body 'return YakuCopilotDom.state();' -MockUrl 'https://m365.cloud.microsoft/home?auth=2'
    Assert-Yaku2612 ($stHyd.onTrustedOrigin -eq $true -and $stHyd.loginHardDetected -eq $false -and $stHyd.loginButtonDetected -eq $false -and $stHyd.loginDetected -eq $false) 'DOM B10 (X91-12): 信頼オリジン /home?auth=2 上でハイドレーション中の本文語だけでは loginDetected=false' ("trusted=$($stHyd.onTrustedOrigin) hard=$($stHyd.loginHardDetected) btn=$($stHyd.loginButtonDetected)")

    Open-FixturePage 'login_soft_button.html'
    $stSoftBtn = Invoke-PatchedUrlEval -Body 'return YakuCopilotDom.state();' -MockUrl 'https://m365.cloud.microsoft/home?auth=2'
    $readyShortJs = $readyWaitJsTemplate.Replace('__TIMEOUT_MS__', '1200')
    $readyShortRes = Invoke-PatchedUrlEval -Body $readyShortJs -MockUrl 'https://m365.cloud.microsoft/home?auth=2'
    Assert-Yaku2612 ($stSoftBtn.onTrustedOrigin -eq $true -and $stSoftBtn.loginHardDetected -eq $false -and $stSoftBtn.loginButtonDetected -eq $true -and $readyShortRes.reason -eq 'timeout') 'DOM B10 (X91-06/X91-12): 信頼オリジン上のサインインボタンを検知しつつ 10 秒未満では login-required にしない' ("btn=$($stSoftBtn.loginButtonDetected) shortReason=$($readyShortRes.reason)")

    Open-FixturePage 'login_password.html'
    $stPwd = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stPwd.loginHardDetected -eq $true -and $stPwd.loginDetected -eq $true) 'DOM B10: パスワード入力欄ありは即 loginHardDetected=true' ("hard=$($stPwd.loginHardDetected)")

    # B11 (X91-02): Enter 送信フォールバック直前ガード（フォーカス外・信頼外 URL・ダイアログありで拒否／正常時のみ許可）
    Open-FixturePage 'enter_guard.html'
    $guardUnfocused = Invoke-PatchedUrlEval -Body 'document.getElementById("otherBtn").focus(); return YakuCopilotDom.enterSendGuard();' -MockUrl 'https://m365.cloud.microsoft/home'
    Assert-Yaku2612 ($guardUnfocused.ok -eq $false -and $guardUnfocused.reason -eq 'focus-not-in-input') 'DOM B11 (X91-02): フォーカスが入力欄外のとき enterSendGuard が拒否' ("ok=$($guardUnfocused.ok) reason=$($guardUnfocused.reason)")

    $guardUntrusted = Invoke-PatchedUrlEval -Body 'document.getElementById("m365-chat-editor-target-element").focus(); return YakuCopilotDom.enterSendGuard();' -MockUrl 'https://evil.example/home'
    Assert-Yaku2612 ($guardUntrusted.ok -eq $false -and $guardUntrusted.reason -eq 'untrusted-location') 'DOM B11 (X91-02): 信頼外 URL では入力欄フォーカス中でも enterSendGuard が拒否' ("ok=$($guardUntrusted.ok) reason=$($guardUntrusted.reason)")

    $guardDialog = Invoke-PatchedUrlEval -Body 'document.getElementById("guardDialog").style.display="block"; document.getElementById("m365-chat-editor-target-element").focus(); return YakuCopilotDom.enterSendGuard();' -MockUrl 'https://m365.cloud.microsoft/home'
    Assert-Yaku2612 ($guardDialog.ok -eq $false -and $guardDialog.blockingDialogCount -ge 1) 'DOM B11 (X91-02): ブロッキングダイアログ存在時は enterSendGuard が拒否' ("ok=$($guardDialog.ok) count=$($guardDialog.blockingDialogCount) reason=$($guardDialog.reason)")

    $guardOk = Invoke-PatchedUrlEval -Body 'document.getElementById("guardDialog").style.display="none"; const f = await YakuCopilotDom.focusInput(); const g = YakuCopilotDom.enterSendGuard(); return { fOk: !!f.ok, gOk: !!g.ok, reason: g.reason };' -MockUrl 'https://m365.cloud.microsoft/home'
    Assert-Yaku2612 ($guardOk.fOk -eq $true -and $guardOk.gOk -eq $true -and $guardOk.reason -eq 'ok') 'DOM B11 (X91-02): 入力欄フォーカス＋ダイアログ0件＋信頼オリジン時のみ enterSendGuard が許可' ("fOk=$($guardOk.fOk) gOk=$($guardOk.gOk) reason=$($guardOk.reason)")

    # PS 側 Stage 3 Enter ガード: ダイアログあり/フォーカス外で Invoke-YakuCdpPressEnter を一切呼ばないことを検証
    $origAssertTrusted = (Get-Item Function:\Assert-YakuCopilotPageTrusted).ScriptBlock
    $origWaitSendBtn = (Get-Item Function:\Wait-YakuCopilotSendButton).ScriptBlock
    $origPressEnter = (Get-Item Function:\Invoke-YakuCdpPressEnter).ScriptBlock
    $script:B11EnterPressed = 0
    try {
        Set-Item Function:\Assert-YakuCopilotPageTrusted -Value { param($Page, $Stage) return [pscustomobject]@{ ok=$true; url='https://m365.cloud.microsoft/home' } }
        Set-Item Function:\Wait-YakuCopilotSendButton -Value { param($Page, $TimeoutMs) return [pscustomobject]@{ ok=$false; state=(Get-YakuCopilotState -Page $Page -TimeoutSeconds 5); sendButtonCandidates=@() } }
        Set-Item Function:\Invoke-YakuCdpPressEnter -Value { param($Page) $script:B11EnterPressed++ }
        $null = Invoke-YakuCdpEval -Page $page -Expression 'document.getElementById("guardDialog").style.display="block";' -TimeoutSeconds 5
        $b11Baseline = Get-YakuCopilotState -Page $page -TimeoutSeconds 5
        $b11SendRes = Invoke-YakuCopilotSendPrompt -Page $page -BaselineState $b11Baseline -Prompt '送信予定のプロンプト本文テキストです。Stage 3 ガード検証用の十分な長さの文字列です。'
        Assert-Yaku2612 ($b11SendRes.ok -eq $false -and $b11SendRes.enterAttempted -eq $false -and $script:B11EnterPressed -eq 0 -and ([string]$b11SendRes.reason -like 'guarded-enter-aborted-*')) 'DOM B11 (X91-02): PS Stage 3 はガード失敗時に Enter を押さず失敗を返す' ("ok=$($b11SendRes.ok) enterAttempted=$($b11SendRes.enterAttempted) pressed=$($script:B11EnterPressed) reason=$($b11SendRes.reason)")
    } finally {
        Set-Item Function:\Assert-YakuCopilotPageTrusted -Value $origAssertTrusted
        Set-Item Function:\Wait-YakuCopilotSendButton -Value $origWaitSendBtn
        Set-Item Function:\Invoke-YakuCdpPressEnter -Value $origPressEnter
        Remove-Variable -Name B11EnterPressed -Scope Script -ErrorAction SilentlyContinue
    }

    # B12 (X91-10, X91-11): DOM 由来拒否は COPILOT_REFUSAL／通知走査の出力マーカー＆role無し aria-live 除外
    Open-FixturePage 'refusal_reply.html'
    $issueRefusal = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -ne $issueRefusal -and $issueRefusal.kind -eq 'refusal' -and $issueRefusal.errorCode -eq 'COPILOT_REFUSAL') 'DOM B12 (X91-10): DOM 由来の拒否応答が COPILOT_REFUSAL として検知される' ("code=$($issueRefusal.errorCode)")

    Open-FixturePage 'live_region_marker.html'
    $issueLive = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -eq $issueLive) 'DOM B12 (X91-11): role 無し aria-live と出力マーカー付き通知はエラー検知しない' ("issue=$(if ($issueLive) { $issueLive.errorCode } else { 'null' })")
} finally {
    if ([string]::IsNullOrEmpty($partBPrevDataDir)) { Remove-Item Env:YAKULINGO_DATA_DIR -ErrorAction SilentlyContinue } else { $env:YAKULINGO_DATA_DIR = $partBPrevDataDir }
    try { $null = Clear-YakuCdpSocketCache } catch {}
    if ($null -ne $edgeProc) {
        try { if (-not $edgeProc.HasExited) { Stop-Process -Id $edgeProc.Id -Force -ErrorAction SilentlyContinue } } catch {}
    }
    try {
        $leftovers = @(Get-CimInstance Win32_Process -Filter "Name = 'msedge.exe'" -ErrorAction SilentlyContinue | Where-Object {
            $_.CommandLine -and ($_.CommandLine.IndexOf($edgeProfile, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
        })
        foreach ($proc in $leftovers) {
            try { Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue } catch {}
        }
    } catch {}
    Start-Sleep -Milliseconds 400
    if (Test-Path -LiteralPath $workDir) {
        try { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue } catch {}
    }
}

if ($script:Failures -gt 0) {
    Write-Host ("Copilot 2026-12 UI regression failed. passed={0} failures={1}" -f $script:Passed, $script:Failures) -ForegroundColor Red
    exit 1
}
Write-Host ("Copilot 2026-12 UI regression passed: {0} assertions." -f $script:Passed) -ForegroundColor Green
