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
    @{ Url = 'https://m365.cloud.microsoft/home?next=https://evil.example'; Expected = $false; Label = 'next= オープンリダイレクト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?returnUrl=//evil.example'; Expected = $false; Label = 'returnUrl=// オープンリダイレクト拒否' },
    @{ Url = 'https://m365.cloud.microsoft/home?foo=https://evil.example'; Expected = $false; Label = 'クエリ内 https:// 拒否' },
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

# A4: copilotFirstActivityTimeoutMs 既定値 45000 ＆ ユーザー設定尊重 (C91-03)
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
    [System.IO.File]::WriteAllText($uPath, '{"copilotFirstActivityTimeoutMs":12000}', (New-Object System.Text.UTF8Encoding($true)))
    $sUser = Read-YakuSettings -Root $tmpSetRoot
    Assert-Yaku2612 ([int]$sUser.copilotFirstActivityTimeoutMs -eq 12000) '利用者が明示設定した copilotFirstActivityTimeoutMs=12000 を尊重' ("actual=$($sUser.copilotFirstActivityTimeoutMs)")
} finally {
    if ([string]::IsNullOrEmpty($prevDataDir)) { Remove-Item Env:YAKULINGO_DATA_DIR -ErrorAction SilentlyContinue } else { $env:YAKULINGO_DATA_DIR = $prevDataDir }
    if (Test-Path -LiteralPath $tmpSetRoot) { Remove-Item -LiteralPath $tmpSetRoot -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $tmpDataDir) { Remove-Item -LiteralPath $tmpDataDir -Recurse -Force -ErrorAction SilentlyContinue }
}

# A5: FileTranslation.ps1 の拒否先行検知 (C91-07) と RESPONSE_END_MARKER_MISSING 分割再試行 (C91-06 #5)
$refusalErr = ''
try { $null = Parse-YakuNumberedBatchResponse -Raw '申し訳ございませんが対応できません。' -ExpectedIds @(1) -RequestId '0123456789abcdef0123456789abcdef' } catch { $refusalErr = $_.Exception.Message }
Assert-Yaku2612 ($refusalErr -match '^COPILOT_REFUSAL_OR_LOGIN:') '終端マーカーなしの拒否文が COPILOT_REFUSAL_OR_LOGIN として検知される' $refusalErr

$origInvokePrompt = (Get-Item Function:\Invoke-YakuCopilotPrompt).ScriptBlock
$script:SplitRetryCalls = 0
try {
    Set-Item Function:\Invoke-YakuCopilotPrompt -Value {
        param($Prompt, $Settings, [switch]$SkipFreshChatWait, $AnswerFormat, [switch]$PreserveEndMarker, $Warnings, $ProgressState)
        $script:SplitRetryCalls++
        if ($script:SplitRetryCalls -eq 1) {
            throw 'RESPONSE_END_MARKER_MISSING: mock truncated batch'
        }
        $m = [regex]::Match($Prompt, 'YAKULINGO_END:([a-fA-F0-9]{32})')
        $reqId = if ($m.Success) { $m.Groups[1].Value } else { '0123456789abcdef0123456789abcdef' }
        $sec = [regex]::Match($Prompt, '(?s)===INPUT_TEXT:[^=]+===(.*?)===END_INPUT_TEXT:[^=]+===')
        $bodyPart = if ($sec.Success) { $sec.Groups[1].Value } else { $Prompt }
        $ids = @([regex]::Matches($bodyPart, '(?m)^\s*\[\[ID:(\d+)\]\]\s+\1\.') | ForEach-Object { [int]$_.Groups[1].Value })
        $lines = foreach ($id in $ids) { "[[ID:$id]] $id. Translated item $id" }
        return (($lines -join "`n") + "`nYAKULINGO_END:$reqId")
    }
    $splitItems = @(
        [pscustomobject]@{ Index = 1; Text = ('売上高の推移に関する詳細な説明です。' * 15); BlockIds = @('b1') },
        [pscustomobject]@{ Index = 2; Text = ('営業利益の増減要因に関する詳細な説明です。' * 15); BlockIds = @('b2') }
    )
    $splitWarnings = New-Object System.Collections.Generic.List[object]
    $splitCtx = @{ BatchOrdinal = 0; TotalBatches = 1; UniqueTotal = 2; TranslatedSoFar = 0; CacheHits = 0; CopilotCalls = 0 }
    $splitMap = Invoke-YakuFileTranslationItems -Root $root -Items $splitItems -Settings (Read-YakuSettings -Root $root) -Direction 'to_en' -MaxChars 800 -Warnings $splitWarnings -ProgressState $null -Context $splitCtx -Depth 0
    $hasTruncWarn = (@($splitWarnings | Where-Object { $_.Category -eq 'truncated-retry' }).Count -ge 1)
    Assert-Yaku2612 ($splitMap.Count -eq 2 -and $hasTruncWarn -and $script:SplitRetryCalls -ge 2) 'RESPONSE_END_MARKER_MISSING 発生時に半減分割リトライが発動し完走する' ("count=$($splitMap.Count) calls=$script:SplitRetryCalls warn=$hasTruncWarn")
} finally {
    Set-Item Function:\Invoke-YakuCopilotPrompt -Value $origInvokePrompt
    Remove-Variable -Name SplitRetryCalls -Scope Script -ErrorAction SilentlyContinue
}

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

$clickRecorder = '<script>window.__clicks=[];document.addEventListener("click",function(e){var b=e.target.closest("button,a,[role=button],[role=link],[role=menuitem]");if(b){window.__clicks.push(b.getAttribute("aria-label")||b.textContent.trim());}},true);</script>'

$fixtures = @{
    'home_empty.html' = @"
<!doctype html><html><head><meta charset="utf-8"><title>Microsoft Copilot</title></head><body>
$clickRecorder
<nav>
  <a href="/home" aria-label="新規">新規</a>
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
      <p>Final translated answer</p>
    </div>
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
}

foreach ($k in $fixtures.Keys) {
    [System.IO.File]::WriteAllText((Join-Path $fixtureDir $k), $fixtures[$k], (New-Object System.Text.UTF8Encoding($false)))
}

$edgePath = Get-YakuEdgePath
$cdpPort = Get-YakuTestFreePort
$edgeProc = $null
$page = $null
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
        $urlJson = $MockUrl | ConvertTo-Json -Compress
        $patched = [regex]::Replace($expr, 'location\.href(?!\s*=)', $urlJson)
        return (Invoke-YakuCdpEval -Page $page -Expression $patched -TimeoutSeconds 15)
    }

    # B1: 空の /home（フィード長 > 4000）→ fresh 判定（クリック 0 回）
    Open-FixturePage 'home_empty.html'
    $stHome = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stHome.inputReady -eq $true -and $stHome.responseCount -eq 0 -and $stHome.userMessageCount -eq 0 -and $stHome.tempChatOn -eq $false -and $stHome.mainTextLength -gt 4000) 'DOM B1: 空の /home で tempChatOn=false, users=0, responses=0, mainTextLength>4000' ("mainLen=$($stHome.mainTextLength)")
    # 本番 Invoke-YakuCopilotFreshChat の JS を URL だけ /home?auth=2 として評価
    $freshHomeJs = $freshJsTemplate.Replace('__BASE_URL__', '"https://m365.cloud.microsoft/home"').Replace('__CLICK_ONLY__', 'true')
    $freshHomeRes = Invoke-PatchedUrlEval -Body $freshHomeJs -MockUrl 'https://m365.cloud.microsoft/home?auth=2'
    $clicksHome = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($freshHomeRes.ok -eq $true -and $freshHomeRes.alreadyFresh -eq $true -and $clicksHome -eq '[]') 'DOM B1: 空の /home（4000字超おすすめカードあり）でクリックせず already-fresh 通過' ("ok=$($freshHomeRes.ok) reason=$($freshHomeRes.reason) clicks=$clicksHome")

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
    $stopBtn = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'const s = YakuCopilotDom.findStopButton(); return s ? { label: s.label, selector: s.selector } : null;') -TimeoutSeconds 10
    Assert-Yaku2612 ($think.active -eq $true) 'DOM B6: cot-1-activity-panel / 12s 間の推論 / コーディングと実行 を thinkingInfo で検知' ("sel=$($think.selector) preview=$($think.preview)")
    Assert-Yaku2612 ($null -ne $stopBtn -and $stopBtn.label -eq '応答を停止') 'DOM B6: fai-SendButton クラス無しの「応答を停止」を検知し「画面共有を停止」を除外' ("label=$($stopBtn.label)")
    $silentJs = $silentJsTemplate.Replace('__BASELINE_JSON__', '{"latestResponseText":"","responseCount":0}').Replace('__CONFIRM_MS__', '1000')
    $silentRes = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body $silentJs) -TimeoutSeconds 10
    $clicksStop = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($silentRes.silent -eq $false -and $clicksStop -eq '[]') 'DOM B6: 推論中・停止ボタン可視時は silent=false で継続待機し停止ボタンをクリックしない' ("silent=$($silentRes.silent) kind=$($silentRes.activity.kind) clicks=$clicksStop")

    # B7: 応答本文抽出（[data-content="ai-message"]・aria-hidden 非削除・CoT 除外・包含重複除外・DOM 順末尾）
    Open-FixturePage 'response_extraction.html'
    $latest = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.latestResponse();') -TimeoutSeconds 10
    Assert-Yaku2612 ($latest.count -eq 2 -and $latest.text.Contains('Final translated answer') -and -not $latest.text.Contains('内部推論') -and -not $latest.text.Contains('OLD_ANSWER')) 'DOM B7: aria-hidden 付き markdown-reply 本文を保持・CoT 除外・包含重複除外・DOM 末尾採用' ("count=$($latest.count) text=$($latest.text)")

    # B8: 上限バナー検知＆Auto 切替バナー非停止
    Open-FixturePage 'rate_limit_banner.html'
    $issueLimit = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -ne $issueLimit -and $issueLimit.errorCode -eq 'COPILOT_RATE_LIMIT') 'DOM B8: 利用上限バナーを COPILOT_RATE_LIMIT として検知' ("code=$($issueLimit.errorCode)")

    Open-FixturePage 'auto_fallback_banner.html'
    $issueAuto = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    Assert-Yaku2612 ($null -eq $issueAuto) 'DOM B8: 週次上限による Auto 切替通知はレート制限停止扱いしない'

    # B9: セキュリティ確認ダイアログは絶対クリックせず検知／アンケートのみ安全クローズ
    Open-FixturePage 'security_dialog.html'
    $secDlg = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.blockingDialogInfo();') -TimeoutSeconds 10
    $secIssue = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.copilotIssueInfo();') -TimeoutSeconds 10
    $secClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $secClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($secDlg.securityCheckLike -eq $true -and $secIssue.errorCode -eq 'COPILOT_SECURITY_CHECK' -and $secClose.ok -eq $false -and $secClose.reason -eq 'security-check-dialog-not-auto-closed' -and $secClicks -eq '[]') 'DOM B9: セキュリティ確認ダイアログを検知し絶対に自動クリックしない' ("reason=$($secClose.reason) clicks=$secClicks")

    Open-FixturePage 'survey_dialog.html'
    $survClose = Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10
    $survClicks = Invoke-YakuCdpEval -Page $page -Expression 'JSON.stringify(window.__clicks)' -TimeoutSeconds 5
    Assert-Yaku2612 ($survClose.ok -eq $true -and $survClose.reason -eq 'blocking-dialog-closed' -and $survClicks -eq '["キャンセル"]') 'DOM B9: アンケートダイアログのみ安全に自動クローズする' ("reason=$($survClose.reason) clicks=$survClicks")

    # B10: サインイン判定の分離（ハイドレーション中本文誤爆防止 vs パスワード欄即検知）
    Open-FixturePage 'login_hydration.html'
    $stHyd = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stHyd.loginHardDetected -eq $false -and $stHyd.loginButtonDetected -eq $false -and $stHyd.loginDetected -eq $false) 'DOM B10: 入力欄未マウント＋本文の「認証」「サインイン」語だけでは loginDetected=false' ("hard=$($stHyd.loginHardDetected) btn=$($stHyd.loginButtonDetected)")

    Open-FixturePage 'login_password.html'
    $stPwd = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
    Assert-Yaku2612 ($stPwd.loginHardDetected -eq $true -and $stPwd.loginDetected -eq $true) 'DOM B10: パスワード入力欄ありは即 loginHardDetected=true' ("hard=$($stPwd.loginHardDetected)")
} finally {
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
