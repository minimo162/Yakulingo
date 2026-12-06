<#
.SYNOPSIS
  使いやすさの修正（エラー表示・テストモード・結果の見出し・ファイル確認）の回帰テスト。

.DESCRIPTION
  - サーバーが返すエラーの HTML を、画面にタグのまま出さないこと
  - テストモード（-UseMockTranslator）のテキスト翻訳が、今のプロンプトで契約検証を通ること
  - 結果カードの見出しに FULL / BRIEF の違いを添えること（内部名 Label は変えない）
  - ファイルを選んだら自動で確認すること
  - パス指定の誤りを、次にすべきことが分かる文で返すこと

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\tools\Test-YakuUsabilityFixes.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$toolsRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $toolsRoot
$script:Failures = 0
function Assert-YakuUx {
    param([bool]$Condition, [string]$Message)
    if ($Condition) { Write-Host ('  ok   ' + $Message) -ForegroundColor Green }
    else { Write-Host ('  FAIL ' + $Message) -ForegroundColor Red; $script:Failures++ }
}
$src = Join-Path $root 'src'
. (Join-Path $src 'Paths.ps1')
. (Join-Path $src 'Html.ps1')
. (Join-Path $src 'Settings.ps1')
. (Join-Path $src 'PromptBuilder.ps1')
. (Join-Path $src 'Translation.ps1')
. (Join-Path $src 'CopilotClient.ps1')

$appJs = Get-Content -LiteralPath (Join-Path (Join-Path (Join-Path $root 'www') 'assets') 'app.js') -Raw -Encoding UTF8
$serverPs = Get-Content -LiteralPath (Join-Path $src 'Server.ps1') -Raw -Encoding UTF8

Write-Host 'CASE 1: サーバーのエラー HTML を本文と種類に分けて表示する'
Assert-YakuUx ($appJs -match 'function yakuAlertFromHtml') 'エラー HTML を解釈する関数がある'
$responseText = [regex]::Match($appJs, '(?s)function yakuResponseText\(response\) \{.*?\n  \}').Value
Assert-YakuUx ($responseText -match 'yakuAlertFromHtml\(text\)') 'yakuResponseText がエラー HTML を解釈する'
Assert-YakuUx ($responseText -match 'error\.kind') 'エラーの種類（警告/エラー）を呼び出し側へ渡す'
$startError = [regex]::Match($appJs, '(?s)function yakuShowStartError\(error, fallback\) \{.*?\n  \}').Value
Assert-YakuUx ($startError -match "error\.kind === 'warning'") '「別の翻訳が実行中」などの警告は警告の色で出す'

Write-Host 'CASE 2: テストモードのテキスト翻訳が契約検証を通る'
$settings = Read-YakuSettings -Root $root
foreach ($case in @(
    @{ Direction = 'to_en'; Input = '売上高は ⟦#AAA⟧ 億円でした。'; Labels = @('FULL_TEXT:', 'BRIEF_TEXT:') },
    @{ Direction = 'to_jp'; Input = 'Net sales were ⟦#AAA⟧ billion yen.'; Labels = @('JAPANESE_TEXT:') }
)) {
    $requestId = [guid]::NewGuid().ToString('N')
    $prompt = New-YakuTextPrompt -Root $root -InputText ([string]$case.Input) -Settings $settings -DirectionOverride ([string]$case.Direction) -RequestId $requestId
    $mock = Invoke-YakuMockCopilotPrompt -Prompt ([string]$prompt.Prompt)
    foreach ($label in $case.Labels) { Assert-YakuUx ($mock.Contains([string]$label)) ("$($case.Direction): $label を返す") }
    Assert-YakuUx ($mock.Contains('⟦#AAA⟧')) "$($case.Direction): 伏せ字をそのまま戻す"
    $contract = Test-YakuTextResponseContract -Text $mock -Direction ([string]$case.Direction) -RequestId $requestId
    Assert-YakuUx ([bool]$contract.Valid) ("$($case.Direction): 契約検証を通る " + [string]$contract.ErrorCode)
}

Write-Host 'CASE 3: 結果カードの見出し'
$result = [pscustomobject]@{
    InputLength = 12
    Options = @(
        [pscustomobject]@{ Style='full'; Label='FULL'; Translation='Revenue was 1 oku.'; Explanation='' },
        [pscustomobject]@{ Style='brief'; Label='BRIEF'; Translation='Rev. 1 oku'; Explanation='' }
    )
}
$html = Convert-YakuTextResultToHtml -Result $result
Assert-YakuUx ($html -like '*全文訳*') 'FULL に「全文訳」を添える'
Assert-YakuUx ($html -like '*短縮訳*') 'BRIEF に「短縮訳」を添える'
Assert-YakuUx (-not ($html -like '*ユーザー入力*')) '「ユーザー入力」ではなく「入力」と書く'
$jp = Convert-YakuTextResultToHtml -Result ([pscustomobject]@{ Options = @([pscustomobject]@{ Style='jp'; Label='JAPANESE'; Translation='売上高'; Explanation='' }) })
Assert-YakuUx (($jp -like '*日本語訳*') -and -not ($jp -like '*>JAPANESE<*')) '和訳の見出しは「日本語訳」'
Assert-YakuUx ((Get-YakuResultOptionDisplay -Style 'other' -Label 'X').Title -eq 'X') '知らない種類は Label をそのまま出す'

Write-Host 'CASE 4: ファイルを選んだら自動で確認する'
$changeHandler = [regex]::Match($appJs, "(?s)fileInput\.addEventListener\('change', function \(\) \{.*?\n    \}\);").Value
Assert-YakuUx ($changeHandler -match 'yakuSubmitFileInfo\(\)') 'ファイル選択時に確認を始める'
Assert-YakuUx ($appJs -match "filePath\.addEventListener\('change'") 'パスを入力し終えたときも確認する'
$fileInfo = [regex]::Match($appJs, '(?s)function yakuSubmitFileInfo\(\) \{.*?\n  \}').Value
Assert-YakuUx ($fileInfo -match 'seq !== yakuFileInfoSeq') '選び直した後に古い確認結果で上書きしない'
Assert-YakuUx ($appJs -match 'yakuUploadedFile\.pending') '確認中に翻訳を押しても二重にアップロードしない'
Assert-YakuUx ($fileInfo -match 'sheetNames\.length \? sheetNames : null') 'シートの無い CSV を「全シート未選択」と扱わず、翻訳ボタンを押せるままにする'

Write-Host 'CASE 5: 空のまま翻訳を押したときに知らせる'
$submitText = [regex]::Match($appJs, '(?s)function yakuSubmitText\(event\) \{.*?\n  \}').Value
Assert-YakuUx ($submitText -match '翻訳するテキストを入力してください') '入力を促す文を出す'
Assert-YakuUx ($submitText -match 'input\.focus\(\)') '入力欄へ移動する'

Write-Host 'CASE 6: パス指定の誤りは次にすべきことを示す'
Assert-YakuUx (-not ($serverPs -match "throw '相対パスは使用できません。'")) '「相対パスは使用できません」だけで終わらない'
Assert-YakuUx ($serverPs -match 'パスとしてコピー') 'パスのコピー方法を案内する'
foreach ($message in @(
    'ファイルの場所は、C:\ などのドライブ名から始まるパスで入力してください（エクスプローラーでファイルを Shift+右クリックし、「パスとしてコピー」を選ぶとコピーできます）。',
    'そのパスにファイルが見つかりません。パスが正しいか、ファイルが移動・削除されていないか確認してください。'
)) {
    $friendly = Get-YakuFriendlyError -Message $message
    Assert-YakuUx ([string]$friendly.Message -eq $message) ('言い換えずにそのまま出す: ' + $message.Substring(0, 12))
}

Write-Host 'CASE 7: サーバー再起動後の古いタブ（403）は、失うものが無いときだけ 1 回自動再読み込みし、それ以外は案内してポーリングを止める（G-04・XG-01/03）'
$checkAuth = [regex]::Match($appJs, '(?s)function yakuCheckAuth\(response\) \{.*?\n  \}').Value
$onAuthLost = [regex]::Match($appJs, '(?s)function yakuOnAuthLost\(\) \{.*?\n  \}').Value
Assert-YakuUx ($checkAuth -match 'response\.status === 403' -and $checkAuth -match 'yakuOnAuthLost\(\)' -and $checkAuth -match 'error\.authLost = true') '403 を認証切れとして区別する'
Assert-YakuUx ([regex]::Match($appJs, '(?s)function yakuResponseJson\(response\) \{.*?\n  \}').Value -match 'yakuCheckAuth\(response\)' -and $responseText -match 'yakuCheckAuth\(response\)') 'JSON と HTML のどちらの応答でも 403 を判定する'
Assert-YakuUx ($onAuthLost -match "sessionStorage\.getItem\(YAKU_AUTH_RELOAD_KEY\)" -and $onAuthLost -match "sessionStorage\.setItem\(YAKU_AUTH_RELOAD_KEY, '1'\)" -and $onAuthLost -match 'location\.reload\(\)') '自動再読み込みは sessionStorage で 1 回に限る'
Assert-YakuUx ($onAuthLost -match 'clearTimeout\(yakuPollTimer\)' -and $onAuthLost -match 'clearTimeout\(yakuJobTimer\)' -and $onAuthLost -match 'YAKU_AUTH_LOST_MESSAGE' -and $onAuthLost -match 'data-yaku-reload') '2 回目はポーリングを止め、再読み込みの案内とボタンを出す'
$unsaved = [regex]::Match($appJs, '(?s)function yakuHasUnsavedWork\(\) \{.*?\n  \}').Value
Assert-YakuUx ($unsaved -match 'yakuTranslating' -and $unsaved -match "'input-text'" -and $unsaved -match 'yakuHasFileSource\(\)' -and $unsaved -match "data-yaku-dirty" -and $unsaved -match 'yakuResultByTab\.text' -and $unsaved -match 'yakuResultByTab\.file') 'XG-01：入力中の文章・ファイル・未保存の設定・翻訳中・表示中の結果を「失うもの」として判定する'
Assert-YakuUx ($onAuthLost -match 'var hadWork = yakuHasUnsavedWork\(\)' -and $onAuthLost -match "if \(!hadWork && reloaded !== '1'\)") 'XG-01：失うものがあるときは自動で再読み込みしない'
Assert-YakuUx ($appJs -match "YAKU_AUTH_LOST_MESSAGE = '[^']*コピーしてから［画面を再読み込み］[^']*ファイル翻訳で完了したファイルは出力フォルダーに残っています") 'XG-01：案内はテキスト翻訳（コピーしてから）とファイル翻訳（出力フォルダー）の両方と矛盾しない'
$finishJob = [regex]::Match($appJs, '(?s)function yakuFinishJob\(data\) \{.*?\n  \}').Value
Assert-YakuUx ($finishJob -match 'yakuClearStoredJob\(\)') 'XG-01：終端に達したジョブの ID を sessionStorage から消す'
Assert-YakuUx ($onAuthLost -match 'yakuTranslating = false' -and $onAuthLost -match "removeAttribute\('aria-busy'\)") 'XG-03：案内を出す経路で翻訳中表示と aria-busy を解除する'
$startErr = [regex]::Match($appJs, '(?s)function yakuShowStartError\(error, fallback\) \{.*?\n  \}').Value
$download = [regex]::Match($appJs, '(?s)function yakuDownload\(jobId, button\) \{.*?\n  \}').Value
$reconnect = [regex]::Match($appJs, '(?s)function yakuReconnectCopilot\(button\) \{.*?\n  \}').Value
$glossaryAdd = [regex]::Match($appJs, "(?s)yakuJsonPost\('/api/glossary/add', data\)\.then\(function \(response\) \{.*?\}\)\.finally").Value
Assert-YakuUx ($startErr -match 'if \(error && error\.authLost\) return;') 'XG-03：開始エラー表示は 403 なら何もしない（余計な再照会をしない）'
Assert-YakuUx ($download -match 'yakuCheckAuth\(response\)' -and $reconnect -match 'yakuCheckAuth\(response\)' -and $glossaryAdd -match 'yakuCheckAuth\(response\)') 'XG-03：ダウンロード・再接続・用語追加でも 403 を検知する'
Assert-YakuUx ($checkAuth -match 'yakuNoteResponseOk\(\)' -and $appJs -match "sessionStorage\.removeItem\(YAKU_AUTH_RELOAD_KEY\)") '正常応答で再読み込みの記録を消す（次の再起動でも 1 回は自動で戻る）'
$pollReady = [regex]::Match($appJs, '(?s)function yakuPollReadyState\(\) \{.*?\n  \}').Value
$pollJob = [regex]::Match($appJs, '(?s)function yakuPollJobStatus\(\) \{.*?\n  \}').Value
Assert-YakuUx ($pollReady -match 'error\.authLost\) return;' -and $pollJob -match 'error\.authLost\) return;') '認証切れの後は準備状態・ジョブ状態を再試行しない'
Assert-YakuUx ($appJs -match "matches\('\[data-yaku-reload\]'\)") '案内の［画面を再読み込み］ボタンが動く'

Write-Host 'CASE 8: 「出力フォルダを開く」の失敗を画面に出す（G-05）'
$openOutput = [regex]::Match($appJs, "(?s)if \(element\.matches\('\.open-output-button'\)\) \{.*?return;\r?\n      \}").Value
Assert-YakuUx ($openOutput -match '\.catch\(function \(error\)' -and $openOutput -match 'yakuEscape\(message\)' -and $openOutput -match 'alert-') 'open-output の Promise 連鎖に catch があり、エスケープしたエラーを表示する'

Write-Host 'CASE 9: 読み上げとコピー失敗の表示（G-12）'
$indexHtml = Get-Content -LiteralPath (Join-Path (Join-Path $root 'www') 'index.html') -Raw -Encoding UTF8
Assert-YakuUx (-not ($indexHtml -match '<div id="job-result"[^>]*aria-live')) '結果欄（#job-result）自体は aria-live にしない（進捗の role=status と入れ子にしない）'
Assert-YakuUx ($indexHtml -match '<div id="job-result-announcer" class="sr-only" role="status"') '完了の読み上げ用 status は結果欄の外に置く'
$copy = [regex]::Match($appJs, '(?s)function yakuCopy\(button\) \{.*?\n  \}').Value
Assert-YakuUx ($copy -match 'コピーできませんでした' -and $copy -match '\.catch\(failed\)' -and -not ($copy -match 'catch\(function \(\) \{\}\)')) 'クリップボードへのコピー失敗をボタンに表示する'

Write-Host 'CASE 10: 403 自動再読み込みの実挙動（ヘッドレス Edge で実画面の app.js を動かす。fetch はページ内で差し替え、サーバー・Copilot には接続しない）（XG-01/03）'
. (Join-Path $src 'Runtime.ps1')
. (Join-Path $src 'EdgeLaunch.ps1')
$uxWork = Join-Path ([IO.Path]::GetTempPath()) ('yk_ux403_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$uxFixture = Join-Path $uxWork 'fixture'
$uxProfile = Join-Path $uxWork 'edge-profile'
New-Item -ItemType Directory -Path (Join-Path $uxFixture 'assets') -Force | Out-Null
New-Item -ItemType Directory -Path $uxProfile -Force | Out-Null
$uxSavedDataDir = $env:YAKULINGO_DATA_DIR
$env:YAKULINGO_DATA_DIR = Join-Path $uxWork 'data'
$uxEdge = $null
try {
    $wwwDir = Join-Path $root 'www'
    foreach ($f in @('app.js', 'styles.css')) { Copy-Item -LiteralPath (Join-Path (Join-Path $wwwDir 'assets') $f) -Destination (Join-Path (Join-Path $uxFixture 'assets') $f) -Force }
    $stub = @'
<script>
(function () {
  window.__mark = String(Math.random());
  var loads = Number(sessionStorage.getItem('__loads') || 0) + 1;
  sessionStorage.setItem('__loads', String(loads));
  window.__deny = sessionStorage.getItem('__denyAll') === '1';
  window.__jobMode = 'running';
  window.fetch = function (url) {
    var path = String(url);
    function json(status, obj) { return Promise.resolve(new Response(JSON.stringify(obj), { status: status, headers: { 'Content-Type': 'application/json' } })); }
    function html(status, text) { return Promise.resolve(new Response(text, { status: status, headers: { 'Content-Type': 'text/html; charset=utf-8' } })); }
    if (window.__deny) { return html(403, 'Forbidden'); }
    if (path.indexOf('/api/ready-state') === 0) { return json(200, { ready: true, canTranslate: true, label: '準備完了', 'class': 'ok', mode: 'ready' }); }
    if (path.indexOf('/api/translate-text') === 0) { return html(200, '<div class="job-card" data-yaku-job-id="jobux1" data-yaku-kind="text">開始しました</div>'); }
    if (path.indexOf('/api/jobs/') === 0) {
      if (window.__jobMode === 'done') { return json(200, { mode: 'done', progress: 100, html: '<div class="result-card">RESULT_TEXT_UX</div>' }); }
      return json(200, { mode: 'running', progress: 10, label: '翻訳中', detail: 'テスト' });
    }
    return json(200, {});
  };
})();
</script>
'@
    $indexSrc = Get-Content -LiteralPath (Join-Path $wwwDir 'index.html') -Raw -Encoding UTF8
    $indexFx = $indexSrc.Replace('__YAKU_SESSION_TOKEN__', 'uxtesttoken').Replace('__YAKU_MAX_UPLOAD_BYTES__', '52428800').Replace('href="/assets/styles.css"', 'href="assets/styles.css"')
    $indexFx = [regex]::Replace($indexFx, '<script src="/assets/htmx\.min\.js" defer></script>', '')
    $indexFx = $indexFx.Replace('<script src="/assets/app.js" defer></script>', $stub + '<script src="assets/app.js" defer></script>')
    Assert-YakuUx ($indexFx.Contains('assets/app.js') -and $indexFx.Contains('window.__deny') -and -not $indexFx.Contains('__YAKU_SESSION_TOKEN__')) '実画面の index.html から検証用ページを作れる'
    $fxPath = Join-Path $uxFixture 'index.html'
    [IO.File]::WriteAllText($fxPath, $indexFx, (New-Object Text.UTF8Encoding($false)))
    $fxUri = ([Uri]$fxPath).AbsoluteUri

    $listener = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0); $listener.Start(); $uxPort = ([Net.IPEndPoint]$listener.LocalEndpoint).Port; $listener.Stop()
    $uxEdge = Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList @('--headless=new', "--remote-debugging-port=$uxPort", '--remote-debugging-address=127.0.0.1', "--user-data-dir=`"$uxProfile`"", '--no-first-run', '--no-default-browser-check', '--disable-extensions', '--window-size=1280,900', 'about:blank') -PassThru
    $dl = (Get-Date).AddSeconds(30); $ready = $false
    while ((Get-Date) -lt $dl) { try { $null = Get-YakuDevToolsVersion -Port $uxPort -TimeoutSec 2; $ready = $true; break } catch { Start-Sleep -Milliseconds 250 } }
    if (-not $ready) { throw 'Headless Edge did not start.' }
    $uxPage = New-YakuCdpPage -Port $uxPort -Url 'about:blank'

    function Invoke-UxEval([string]$Expr, [int]$Timeout = 20) { return (Invoke-YakuCdpEval -Page $uxPage -Expression $Expr -TimeoutSeconds $Timeout) }
    function Open-UxFresh {
        # sessionStorage を空にしてから開き直す（前のシナリオの記録を持ち込まない）
        try { $null = Invoke-UxEval 'try { sessionStorage.clear(); } catch (e) {} true' 5 } catch {}
        $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $uxPage) -Method 'Page.navigate' -Params @{ url = $fxUri } -TimeoutSeconds 15
        $w = (Get-Date).AddSeconds(15)
        while ((Get-Date) -lt $w) {
            try { if ([bool](Invoke-UxEval "document.readyState === 'complete' && document.getElementById('translate-button') && document.getElementById('translate-button').getAttribute('data-ready') === '1'" 5)) { return } } catch {}
            Start-Sleep -Milliseconds 150
        }
    }
    $jsHelpers = "var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); }; var until = async function (fn, ms) { var end = Date.now() + (ms || 9000); while (Date.now() < end) { var v = fn(); if (v) { return v; } await sleep(100); } return null; }; var gate = function () { return document.getElementById('startup-gate'); }; var lost = function () { return gate().getAttribute('data-yaku-gate') === 'auth-lost'; }; var typeText = function (t) { var i = document.getElementById('input-text'); i.value = t; i.dispatchEvent(new Event('input', { bubbles: true })); };"

    # A: 入力中の文章があるときは自動で再読み込みせず、案内とボタンを出す（入力は残る）
    Open-UxFresh
    $ra = Invoke-UxEval "(async function () { $jsHelpers var mark = window.__mark; typeText('残したい入力 123'); window.__deny = true; var ok = await until(lost); return JSON.stringify({ lost: !!ok, sameDoc: window.__mark === mark, input: document.getElementById('input-text').value, hasBtn: !!gate().querySelector('[data-yaku-reload]'), text: gate().textContent, flag: sessionStorage.getItem('yaku-auth-reloaded') }); })()"
    $ra = $ra | ConvertFrom-Json
    Assert-YakuUx ($ra.lost -and $ra.sameDoc -and $ra.input -eq '残したい入力 123' -and $ra.hasBtn -and ([string]$ra.text).Contains('コピーしてから') -and ([string]$ra.text).Contains('出力フォルダー') -and $ra.flag -ne '1') ('XG-01 実挙動：入力中は自動再読み込みせず、案内と［画面を再読み込み］を出す ' + ($ra | ConvertTo-Json -Compress))

    # C: 翻訳中に 403 → 自動再読み込みせず、「翻訳中」表示・aria-busy を解除する
    Open-UxFresh
    $rc = Invoke-UxEval "(async function () { $jsHelpers var mark = window.__mark; typeText('翻訳中に再起動'); document.getElementById('translate-button').click(); var busy = await until(function () { return document.getElementById('translate-button').textContent === '翻訳中' && document.getElementById('job-result').querySelector('.job-progress-line'); }); window.__deny = true; var ok = await until(lost); var r = document.getElementById('job-result'); var b = document.getElementById('translate-button'); return JSON.stringify({ wasBusy: !!busy, lost: !!ok, sameDoc: window.__mark === mark, btn: b.textContent, ariaBusy: r.getAttribute('aria-busy'), progress: !!r.querySelector('.job-progress-line'), result: r.textContent }); })()"
    $rc = $rc | ConvertFrom-Json
    Assert-YakuUx ($rc.wasBusy -and $rc.lost -and $rc.sameDoc -and $rc.btn -ne '翻訳中' -and $null -eq $rc.ariaBusy -and -not $rc.progress -and ([string]$rc.result).Contains('再起動')) ('XG-01/03 実挙動：翻訳中は自動再読み込みせず、翻訳中表示と aria-busy を解除する ' + ($rc | ConvertTo-Json -Compress))

    # D: テキスト翻訳の完了でジョブ ID を消し、表示中の結果があれば自動再読み込みしない
    Open-UxFresh
    $rd = Invoke-UxEval "(async function () { $jsHelpers var mark = window.__mark; typeText('完了後に再起動'); document.getElementById('translate-button').click(); await until(function () { return sessionStorage.getItem('yaku-job-id'); }); window.__jobMode = 'done'; var shown = await until(function () { return document.getElementById('job-result').textContent.indexOf('RESULT_TEXT_UX') >= 0; }); var jobIdAfter = sessionStorage.getItem('yaku-job-id'); typeText(''); window.__deny = true; var ok = await until(lost); return JSON.stringify({ shown: !!shown, jobIdAfter: jobIdAfter, lost: !!ok, sameDoc: window.__mark === mark, result: document.getElementById('job-result').textContent }); })()"
    $rd = $rd | ConvertFrom-Json
    Assert-YakuUx ($rd.shown -and $null -eq $rd.jobIdAfter -and $rd.lost -and $rd.sameDoc -and ([string]$rd.result).Contains('RESULT_TEXT_UX')) ('XG-01 実挙動：完了したジョブの ID を消し、表示中の訳文を残したまま案内する ' + ($rd | ConvertTo-Json -Compress))

    # B: 失うものが無ければ 1 回だけ自動で再読み込みし、再読み込み後も 403 なら案内で止まる（ループしない）
    Open-UxFresh
    $null = Invoke-UxEval "sessionStorage.setItem('__denyAll', '1'); window.__deny = true; true" 5
    $rb = $null
    $w = (Get-Date).AddSeconds(20)
    while ((Get-Date) -lt $w) {
        Start-Sleep -Milliseconds 400
        try {
            $rb = Invoke-UxEval "JSON.stringify({ loads: sessionStorage.getItem('__loads'), lost: !!document.getElementById('startup-gate') && document.getElementById('startup-gate').getAttribute('data-yaku-gate') === 'auth-lost', flag: sessionStorage.getItem('yaku-auth-reloaded') })" 5 | ConvertFrom-Json
            if ($rb.lost) { break }
        } catch {}
    }
    Start-Sleep -Milliseconds 1500
    try { $rb = Invoke-UxEval "JSON.stringify({ loads: sessionStorage.getItem('__loads'), lost: document.getElementById('startup-gate').getAttribute('data-yaku-gate') === 'auth-lost', flag: sessionStorage.getItem('yaku-auth-reloaded') })" 5 | ConvertFrom-Json } catch {}
    Assert-YakuUx ($null -ne $rb -and $rb.lost -and [string]$rb.loads -eq '2' -and $rb.flag -eq '1') ('XG-01 実挙動：失うものが無いときは 1 回だけ自動で再読み込みし、2 回目は案内で止まる ' + ($rb | ConvertTo-Json -Compress))
} catch {
    Assert-YakuUx $false ('CASE 10 を実行できませんでした: ' + $_.Exception.Message)
} finally {
    $env:YAKULINGO_DATA_DIR = $uxSavedDataDir
    try { $null = Clear-YakuCdpSocketCache } catch {}
    # 検証用 Edge を子孫プロセスごと止める（ネットワーク・ストレージ等の子は --user-data-dir を持たないため、親子関係でたどる）。
    # すべて終わるまで待ってから、ロックが外れるまで削除を繰り返す。
    try {
        $edgeProcs = @(Get-CimInstance Win32_Process -Filter "Name = 'msedge.exe'" -ErrorAction SilentlyContinue)
        $treeIds = New-Object 'System.Collections.Generic.HashSet[int]'
        if ($null -ne $uxEdge) { [void]$treeIds.Add([int]$uxEdge.Id) }
        foreach ($proc in $edgeProcs) { if ($proc.CommandLine -and $proc.CommandLine.IndexOf($uxProfile, [StringComparison]::OrdinalIgnoreCase) -ge 0) { [void]$treeIds.Add([int]$proc.ProcessId) } }
        do {
            $grew = $false
            foreach ($proc in $edgeProcs) { if ($treeIds.Contains([int]$proc.ParentProcessId) -and $treeIds.Add([int]$proc.ProcessId)) { $grew = $true } }
        } while ($grew)
        foreach ($id in $treeIds) { try { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue } catch {} }
        $edgeDl = (Get-Date).AddSeconds(15)
        while ((Get-Date) -lt $edgeDl -and @(Get-Process -Id @($treeIds) -ErrorAction SilentlyContinue).Count -gt 0) { Start-Sleep -Milliseconds 300 }
    } catch {}
    for ($i = 0; $i -lt 20 -and (Test-Path -LiteralPath $uxWork); $i++) {
        Start-Sleep -Milliseconds 500
        try { Remove-Item -LiteralPath $uxWork -Recurse -Force -ErrorAction SilentlyContinue } catch {}
    }
}

if ($script:Failures -gt 0) { throw "Usability regression failed: $($script:Failures) failure(s)." }
Write-Host 'Usability regression passed.' -ForegroundColor Green
