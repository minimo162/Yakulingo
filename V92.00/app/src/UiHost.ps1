# UiHost.ps1 — TcpListener 127.0.0.1 HTTP サーバー・認証・API ルーティング（設計書 第4章の境界契約）。

$script:YakuErrorStatus = @{
    ERR_AUTH_FORBIDDEN = 403; ERR_FILE_UNSUPPORTED_FORMAT = 400; ERR_FILE_PASSWORD_PROTECTED = 400; ERR_FILE_CORRUPT = 400; ERR_FILE_TOO_LARGE = 413
    ERR_FILE_NOT_FOUND = 404; ERR_NO_TRANSLATABLE_ITEMS = 400; ERR_JOB_ALREADY_RUNNING = 409; ERR_OUTPUT_LOCKED_BY_EXCEL = 409; ERR_REVIEW_NUMBER_MISSING = 400
    ERR_NUMERIC_MASK_LEAK = 500; ERR_COPILOT_SIGNIN_REQUIRED = 503; ERR_COPILOT_UNREACHABLE = 503; ERR_OPENXML_INTEGRITY_FAILED = 500
    ERR_COPILOT_LIMIT = 503; ERR_COPILOT_CAPTCHA = 503; ERR_COPILOT_BUSY = 503; ERR_COPILOT_ERROR = 503
    ERR_EXCEL_JUMP_UNAVAILABLE = 409; ERR_UPLOAD_LENGTH_REQUIRED = 411; ERR_PATH_NOT_ALLOWED = 400
}
$script:YakuErrorMessages = @{
    ERR_AUTH_FORBIDDEN = '画面の認証が切れました。画面を再読み込みしてください。'
    ERR_COPILOT_SIGNIN_REQUIRED = 'Copilot へのサインインが必要です。［サインイン画面を開く］からサインインしてください。'
    ERR_COPILOT_UNREACHABLE = 'Copilot に接続できませんでした。少し待ってから再試行してください。'
    ERR_COPILOT_LIMIT = 'Copilot の利用上限に達しました。しばらく時間をおいてから再試行してください。'
    ERR_COPILOT_CAPTCHA = 'Copilot 画面でセキュリティ確認が求められています。Copilot 用の Edge 画面で確認を済ませてから再試行してください。'
    ERR_COPILOT_BUSY = 'Copilot が混雑しています。少し待ってから再試行してください。'
    ERR_COPILOT_ERROR = 'Copilot 画面でエラーが表示されました。少し待ってから再試行し、続く場合は Copilot 用の Edge 画面を確認してください。'
    ERR_NUMERIC_MASK_LEAK = '数値を伏せきれなかったため、安全のため送信を中止しました。'
}

function Get-YakuBuildId {
    $p = Join-Path (Get-YakuAppRoot) 'config\build.txt'
    if (Test-Path -LiteralPath $p) { return ([IO.File]::ReadAllText($p)).Trim([char]0xFEFF, ' ', "`r", "`n") }
    return 'V92.00'
}

function Get-YakuCoreScriptPaths {
    $src = Join-Path (Get-YakuAppRoot) 'src'
    return @('Paths', 'JobObject', 'Glossary', 'MaskAndUnits', 'Audit', 'CopilotClient', 'TextTsvPipeline', 'XlsxPipeline', 'ExcelJump', 'UiHost') | ForEach-Object { Join-Path $src ($_ + '.ps1') }
}

function Get-YakuLoaderScript {
    $root = (Get-YakuAppRoot).Replace("'", "''")
    $lines = @("`$global:YakuAppRoot = '$root'")
    foreach ($p in (Get-YakuCoreScriptPaths)) { $lines += (". '" + $p.Replace("'", "''") + "'") }
    $lines += "Set-YakuAppRoot '$root'"
    $lines += 'Initialize-YakuOpenXml'
    return ($lines -join "`n")
}

function Read-YakuUserSettings {
    $defaults = [ordered]@{ direction = 'auto'; unitMode = 'oku'; overflowMode = 'wrap_and_report' }
    $o = Read-YakuJsonFile -Path (Get-YakuUserSettingsPath)
    if ($null -ne $o) {
        if ([string]$o.direction -in @('auto', 'ja_to_en', 'en_to_ja')) { $defaults.direction = [string]$o.direction }
        if ([string]$o.unitMode -in @('oku', 'bn', '100M_yen')) { $defaults.unitMode = [string]$o.unitMode }
        if ([string]$o.overflowMode -in @('wrap_and_report', 'allow_shrink_7pt')) { $defaults.overflowMode = [string]$o.overflowMode }
    }
    return $defaults
}

function New-YakuSharedState {
    param([string]$AppRoot, [switch]$UseMock)
    $bytes = New-Object byte[] 32
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($bytes) } finally { $rng.Dispose() }
    $token = (($bytes | ForEach-Object { $_.ToString('x2') }) -join '')
    $config = [IO.File]::ReadAllText((Join-Path $AppRoot 'config\settings.default.json')) | ConvertFrom-Json
    $shared = [hashtable]::Synchronized(@{})
    $shared.Token = $token
    $shared.AppRoot = $AppRoot
    $shared.BuildId = Get-YakuBuildId
    $shared.InstanceId = [guid]::NewGuid().ToString('N')
    $shared.Pid = $PID
    $shared.ProcessStartedAt = ''
    try { $shared.ProcessStartedAt = (Get-Process -Id $PID).StartTime.ToUniversalTime().ToString('o') } catch {}
    $shared.UseMock = [bool]$UseMock
    $shared.Config = $config
    $shared.MaxUploadBytes = [long]$config.maxUploadBytes
    $shared.Settings = Read-YakuUserSettings
    $shared.Copilot = $(if ($UseMock) { @{ state = 'mock'; message = 'テスト用の翻訳（モック）' } } else { @{ state = 'launching'; message = '接続を確認中…' } })
    $shared.Inspects = [hashtable]::Synchronized(@{})
    $shared.Jobs = [hashtable]::Synchronized(@{})
    $shared.Runners = [hashtable]::Synchronized(@{})
    $shared.ActiveInspectId = $null
    $shared.ActiveJobId = $null
    $shared.StopRequested = $false
    $shared.BridgeSync = [object]::new()
    $shared.CopilotPoolSize = 1
    $shared.CopilotGate = [Threading.SemaphoreSlim]::new($shared.CopilotPoolSize, $shared.CopilotPoolSize)
    # /api/jobs/file の「実行中か確認 → ジョブ作成 → 開始」を直列化する（HTTP 要求は並列に処理されるため）。
    $shared.JobStartGate = New-Object System.Threading.SemaphoreSlim(1, 1)
    $shared.Loader = Get-YakuLoaderScript
    $www = Join-Path $AppRoot 'www'
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_WWW_ROOT)) { $www = [IO.Path]::GetFullPath($env:YAKULINGO_WWW_ROOT) }
    $shared.WwwRoot = $www
    $shared.Port = 0
    return $shared
}

function Get-YakuInstanceObject {
    # GET /api/instance（認証なし）。V91.60 の引き継ぎ処理が読む snake_case も併記する。セッショントークンは含めない。
    param($Shared)
    $url = 'http://127.0.0.1:' + [string]$Shared.Port + '/'
    return [ordered]@{
        app = 'Yakulingo'; version = $Shared.BuildId
        buildId = $Shared.BuildId; instanceId = $Shared.InstanceId; pid = $Shared.Pid; processStartedAt = [string]$Shared.ProcessStartedAt; url = $url
        build_id = $Shared.BuildId; instance_id = $Shared.InstanceId; process_started_at = [string]$Shared.ProcessStartedAt
    }
}

function New-YakuServerInfoObject {
    # runtime\server.json。V92.00（camelCase）と V91.60（snake_case）の双方が読める形で書く。
    param($Shared)
    $url = 'http://127.0.0.1:' + [string]$Shared.Port + '/'
    $started = [string]$Shared.ProcessStartedAt
    $now = Get-YakuIsoNow
    return [ordered]@{
        pid = $Shared.Pid; port = $Shared.Port; url = $url; root = [string]$Shared.AppRoot
        buildId = $Shared.BuildId; version = $Shared.BuildId; instanceId = $Shared.InstanceId
        processStartedAt = $started; processStartTimeUtc = $started; sessionToken = $Shared.Token; token = $Shared.Token; startedAtIso = $now
        build_id = $Shared.BuildId; instance_id = $Shared.InstanceId; process_started_at = $started; session_token = $Shared.Token; started_at = $now
    }
}

# ---------------------------------------------------------------- 応答ユーティリティ

function ConvertTo-YakuJsonText { param($Object) return (ConvertTo-Json -InputObject $Object -Depth 40 -Compress) }

function Write-YakuHttpResponse {
    param($Stream, [int]$Status, [string]$ContentType, [byte[]]$Body, [hashtable]$Extra = @{})
    $reason = switch ($Status) { 200 { 'OK' } 204 { 'No Content' } 400 { 'Bad Request' } 403 { 'Forbidden' } 404 { 'Not Found' } 405 { 'Method Not Allowed' } 409 { 'Conflict' } 411 { 'Length Required' } 413 { 'Payload Too Large' } 500 { 'Internal Server Error' } 503 { 'Service Unavailable' } default { 'Status' } }
    if ($null -eq $Body) { $Body = New-Object byte[] 0 }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("HTTP/1.1 $Status $reason`r`n")
    if ($ContentType) { [void]$sb.Append("Content-Type: $ContentType`r`n") }
    [void]$sb.Append("Content-Length: $($Body.Length)`r`n")
    [void]$sb.Append("Cache-Control: no-store`r`nX-Content-Type-Options: nosniff`r`nReferrer-Policy: no-referrer`r`nX-Frame-Options: DENY`r`nConnection: close`r`n")
    foreach ($k in $Extra.Keys) { [void]$sb.Append("${k}: $($Extra[$k])`r`n") }
    [void]$sb.Append("`r`n")
    $head = [Text.Encoding]::ASCII.GetBytes($sb.ToString())
    $Stream.Write($head, 0, $head.Length)
    if ($Body.Length -gt 0) { $Stream.Write($Body, 0, $Body.Length) }
    $Stream.Flush()
}

function Write-YakuJson {
    param($Stream, [int]$Status, $Object)
    Write-YakuHttpResponse -Stream $Stream -Status $Status -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes((ConvertTo-YakuJsonText $Object)))
}

function Write-YakuError {
    param($Stream, [string]$Code, [string]$Message = '', [string]$Detail = '', $Meta = $null)
    $status = 500
    if ($script:YakuErrorStatus.ContainsKey($Code)) { $status = [int]$script:YakuErrorStatus[$Code] }
    if ([string]::IsNullOrWhiteSpace($Message) -and $script:YakuErrorMessages.ContainsKey($Code)) { $Message = $script:YakuErrorMessages[$Code] }
    if ($null -eq $Meta) { $Meta = @{} }
    Write-YakuJson -Stream $Stream -Status $status -Object ([ordered]@{ ok = $false; error = [ordered]@{ code = $Code; message = $Message; detail = $Detail; meta = $Meta } })
}

function Test-YakuConstantTimeEquals {
    param([string]$A, [string]$B)
    if ($null -eq $A -or $null -eq $B) { return $false }
    $x = [Text.Encoding]::UTF8.GetBytes($A); $y = [Text.Encoding]::UTF8.GetBytes($B)
    $diff = $x.Length -bxor $y.Length
    for ($i = 0; $i -lt [Math]::Max($x.Length, $y.Length); $i++) {
        $a = if ($i -lt $x.Length) { $x[$i] } else { 0 }
        $b = if ($i -lt $y.Length) { $y[$i] } else { 0 }
        $diff = $diff -bor ($a -bxor $b)
    }
    return ($diff -eq 0)
}

# ---------------------------------------------------------------- 要求の読み取り

function Read-YakuHttpRequest {
    param($Stream, [long]$MaxBodyBytes = 2097152)
    $buf = New-Object byte[] 65536
    $ms = New-Object IO.MemoryStream
    $headerEnd = -1
    while ($headerEnd -lt 0) {
        $n = $Stream.Read($buf, 0, $buf.Length)
        if ($n -le 0) { break }
        $ms.Write($buf, 0, $n)
        $arr = $ms.ToArray()
        for ($i = [Math]::Max(0, $arr.Length - $n - 3); $i -le $arr.Length - 4; $i++) {
            if ($arr[$i] -eq 13 -and $arr[$i + 1] -eq 10 -and $arr[$i + 2] -eq 13 -and $arr[$i + 3] -eq 10) { $headerEnd = $i; break }
        }
        if ($ms.Length -gt 65536 -and $headerEnd -lt 0) { return $null }
    }
    if ($headerEnd -lt 0) { return $null }
    $all = $ms.ToArray()
    $headText = [Text.Encoding]::ASCII.GetString($all, 0, $headerEnd)
    $lines = $headText -split "`r`n"
    $parts = $lines[0].Split(' ')
    if ($parts.Count -lt 2) { return $null }
    $headers = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $idx = $lines[$i].IndexOf(':')
        if ($idx -gt 0) { $headers[$lines[$i].Substring(0, $idx).Trim()] = $lines[$i].Substring($idx + 1).Trim() }
    }
    $rawPath = $parts[1]
    $path = $rawPath; $query = ''
    $q = $rawPath.IndexOf('?'); if ($q -ge 0) { $path = $rawPath.Substring(0, $q); $query = $rawPath.Substring($q + 1) }
    $len = 0L
    if ($headers.ContainsKey('Content-Length')) { [void][long]::TryParse($headers['Content-Length'], [ref]$len) }
    $already = $all.Length - ($headerEnd + 4)
    return [pscustomobject]@{ Method = $parts[0].ToUpperInvariant(); Path = [Uri]::UnescapeDataString($path); Query = $query; Headers = $headers; ContentLength = $len; Prefix = $all; PrefixOffset = ($headerEnd + 4); PrefixCount = $already }
}

function Read-YakuBodyBytes {
    param($Stream, $Request, [long]$Max)
    if ($Request.ContentLength -gt $Max) { throw (New-YakuCodedException -Code 'ERR_FILE_TOO_LARGE' -Message '送信データが大きすぎます。') }
    $out = New-Object IO.MemoryStream
    if ($Request.PrefixCount -gt 0) { $out.Write($Request.Prefix, $Request.PrefixOffset, [int][Math]::Min($Request.PrefixCount, $Request.ContentLength)) }
    $buf = New-Object byte[] 65536
    while ($out.Length -lt $Request.ContentLength) {
        $n = $Stream.Read($buf, 0, [int][Math]::Min($buf.Length, $Request.ContentLength - $out.Length))
        if ($n -le 0) { break }
        $out.Write($buf, 0, $n)
    }
    return $out.ToArray()
}

function Read-YakuJsonBody {
    param($Stream, $Request)
    $bytes = Read-YakuBodyBytes -Stream $Stream -Request $Request -Max 4194304
    $text = [Text.Encoding]::UTF8.GetString($bytes)
    if ([string]::IsNullOrWhiteSpace($text)) { return [pscustomobject]@{} }
    try { return ($text | ConvertFrom-Json) } catch { throw (New-YakuCodedException -Code 'ERR_FILE_CORRUPT' -Message '要求の形式が正しくありません。' -Detail 'invalid JSON') }
}

function Save-YakuUploadBody {
    param($Stream, $Request, $Shared)
    $max = [long]$Shared.MaxUploadBytes
    # 長さ不明（chunked・Content-Length なし）は途中切断を判定できないため受け付けない。
    $te = ''; if ($Request.Headers.ContainsKey('Transfer-Encoding')) { $te = [string]$Request.Headers['Transfer-Encoding'] }
    if (-not $Request.Headers.ContainsKey('Content-Length') -or -not [string]::IsNullOrWhiteSpace($te)) { throw (New-YakuCodedException -Code 'ERR_UPLOAD_LENGTH_REQUIRED' -Message 'ファイルを受け取れませんでした。画面を再読み込みしてから、もう一度ファイルを選んでください。' -Detail 'length required') }
    if ($Request.ContentLength -le 0) { throw (New-YakuCodedException -Code 'ERR_FILE_CORRUPT' -Message 'ファイルが空です（0 バイト）。Excel で開けるか確認し、保存し直してから選んでください。' -Detail 'empty upload') }
    if ($Request.ContentLength -gt $max) { throw (New-YakuCodedException -Code 'ERR_FILE_TOO_LARGE' -Message 'ファイルが大きすぎます（上限 100MB）。') }
    $nameRaw = ''
    if ($Request.Headers.ContainsKey('X-Yaku-File-Name')) { $nameRaw = [Uri]::UnescapeDataString($Request.Headers['X-Yaku-File-Name']) }
    $name = New-YakuSafeFileName -FileName $nameRaw
    $ext = [IO.Path]::GetExtension($name).ToLowerInvariant()
    if ($ext -notin @('.xlsx', '.xlsm')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message 'この形式は翻訳できません。Excel で .xlsx（マクロ付きは .xlsm）に保存し直してください。' -Detail $name) }
    $id = 'up_' + [guid]::NewGuid().ToString('N').Substring(0, 16)
    $dir = Join-Path (Get-YakuStagingDir) $id
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $path = Join-Path $dir $name
    $written = 0L
    $complete = $false
    try {
        $fs = New-Object IO.FileStream($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try {
            if ($Request.PrefixCount -gt 0) { $n0 = [int][Math]::Min($Request.PrefixCount, $Request.ContentLength); $fs.Write($Request.Prefix, $Request.PrefixOffset, $n0); $written += $n0 }
            $buf = New-Object byte[] 262144
            while ($written -lt $Request.ContentLength) {
                $n = $Stream.Read($buf, 0, [int][Math]::Min($buf.Length, $Request.ContentLength - $written))
                if ($n -le 0) { break }
                $fs.Write($buf, 0, $n); $written += $n
            }
        } finally { $fs.Dispose() }
        $complete = ($written -eq $Request.ContentLength -and $written -gt 0)
    } finally {
        # 途中切断（受信量が Content-Length 未満）や読み取り例外では、半端なファイルを staging に残さない。
        if (-not $complete) { try { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue } catch {} }
    }
    if (-not $complete) { throw (New-YakuCodedException -Code 'ERR_FILE_CORRUPT' -Message 'ファイルの受け取りが途中で途切れました。もう一度ファイルを選んでください。' -Detail ("received $written of " + $Request.ContentLength + ' bytes')) }
    $lm = Get-Date
    if ($Request.Headers.ContainsKey('X-Yaku-Last-Modified')) { try { $lm = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$Request.Headers['X-Yaku-Last-Modified']).LocalDateTime } catch {} }
    $iso = ConvertTo-YakuIso $lm
    Write-YakuAtomicJson -Path (Join-Path $dir 'meta.json') -Object ([ordered]@{ uploadId = $id; originalName = $name; storedName = $name; lastModifiedIso = $iso; receivedAtIso = (Get-YakuIsoNow) })
    return [ordered]@{ ok = $true; source = [ordered]@{ kind = 'staged_upload'; uploadId = $id; originalName = $name; lastModifiedIso = $iso } }
}

# ---------------------------------------------------------------- ブート注入

function Get-YakuBootObject {
    param($Shared)
    $activeJob = $null; $activeInspect = $null
    if ($Shared.ActiveJobId) { $j = Get-YakuJob -Shared $Shared -JobId $Shared.ActiveJobId; if ($null -ne $j -and [string]$j.status -notin @('cancelled')) { $activeJob = ConvertTo-YakuJobView $j } }
    if ($Shared.ActiveInspectId -and $Shared.Inspects.ContainsKey($Shared.ActiveInspectId)) { $activeInspect = $Shared.Inspects[$Shared.ActiveInspectId].View }
    $stage = 's1'
    if ($null -ne $activeJob) {
        # failed も S3（エラー表示）で復元する（画面側も failed は S3 に描画）。
        if ([string]$activeJob.status -in $script:YakuActiveStatuses -or [string]$activeJob.status -eq 'failed') { $stage = 's3' }
        elseif ([string]$activeJob.status -in @('completed', 'completed_incomplete')) { $stage = 's4' }
        elseif ($null -ne $activeInspect) { $stage = 's2' }
    } elseif ($null -ne $activeInspect) { $stage = 's2' }
    $copilot = $Shared.Copilot
    $resumable = Get-YakuResumableJob -Shared $Shared
    if ($null -ne $resumable -and $null -ne $activeJob -and [string]$resumable.jobId -eq [string]$activeJob.jobId -and [string]$activeJob.status -ne 'paused') { $resumable = $null }
    return [ordered]@{
        token = $Shared.Token; version = $Shared.BuildId; initialTab = 'file'; initialStage = $stage; maxUploadBytes = [long]$Shared.MaxUploadBytes
        copilot = [ordered]@{ state = [string]$copilot.state; message = [string]$copilot.message }
        settings = [ordered]@{ direction = [string]$Shared.Settings.direction; unitMode = [string]$Shared.Settings.unitMode; overflowMode = [string]$Shared.Settings.overflowMode }
        activeInspect = $activeInspect; activeJob = $activeJob; resumableJob = $resumable; recentJobs = @(Get-YakuRecentJobs -Max ([int]$Shared.Config.maxRecentJobs))
    }
}

function Get-YakuIndexHtml {
    param($Shared)
    $index = Join-Path $Shared.WwwRoot 'index.html'
    if (-not (Test-Path -LiteralPath $index -PathType Leaf)) { return $null }
    $html = [IO.File]::ReadAllText($index, [Text.Encoding]::UTF8)
    $json = (ConvertTo-YakuJsonText (Get-YakuBootObject -Shared $Shared)).Replace('</', '<\/').Replace([string][char]0x2028, '\u2028').Replace([string][char]0x2029, '\u2029')
    return $html.Replace('/*__YAKU_BOOT_INJECT__*/', ('window.__YAKU_BOOT__ = ' + $json + ';'))
}

function Get-YakuStaticFile {
    param($Shared, [string]$Path)
    $rel = $Path.TrimStart('/').Replace('/', '\')
    if ($rel -eq '' -or $rel -match '(^|\\)\.\.(\\|$)' -or $rel.Contains(':')) { return $null }
    $root = [IO.Path]::GetFullPath($Shared.WwwRoot).TrimEnd('\') + '\'
    $full = [IO.Path]::GetFullPath((Join-Path $root $rel))
    if (-not $full.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { return $null }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { return $null }
    $types = @{ '.css' = 'text/css; charset=utf-8'; '.js' = 'text/javascript; charset=utf-8'; '.svg' = 'image/svg+xml'; '.png' = 'image/png'; '.ico' = 'image/x-icon'; '.woff2' = 'font/woff2'; '.json' = 'application/json; charset=utf-8'; '.txt' = 'text/plain; charset=utf-8'; '.map' = 'application/json; charset=utf-8' }
    $ext = [IO.Path]::GetExtension($full).ToLowerInvariant()
    if (-not $types.ContainsKey($ext)) { return $null }
    return [pscustomobject]@{ Bytes = [IO.File]::ReadAllBytes($full); Type = $types[$ext] }
}

# ---------------------------------------------------------------- ネイティブダイアログ（STA）

function Show-YakuFileDialog {
    param([bool]$Multi = $true)
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_TEST_PICK)) { return @(([string]$env:YAKULINGO_TEST_PICK).Split('|')) }
    Add-Type -AssemblyName System.Windows.Forms
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true; $owner.ShowInTaskbar = $false; $owner.WindowState = 'Minimized'
    try {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'Excel ブック (*.xlsx;*.xlsm)|*.xlsx;*.xlsm'
        $dlg.Multiselect = $Multi
        $dlg.Title = '翻訳する Excel ファイルを選択'
        if ($dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { return @($dlg.FileNames) }
        return @()
    } finally { $owner.Dispose() }
}

function Show-YakuFolderDialog {
    param([string]$InitialDir)
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_TEST_PICK_FOLDER)) { return [string]$env:YAKULINGO_TEST_PICK_FOLDER }
    Add-Type -AssemblyName System.Windows.Forms
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true; $owner.ShowInTaskbar = $false; $owner.WindowState = 'Minimized'
    try {
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = '保存先のフォルダを選択'
        if (-not [string]::IsNullOrWhiteSpace($InitialDir) -and (Test-Path -LiteralPath $InitialDir)) { $dlg.SelectedPath = $InitialDir }
        if ($dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
        return $null
    } finally { $owner.Dispose() }
}

# ---------------------------------------------------------------- バックグラウンド実行

function Start-YakuBackgroundScript {
    param($Shared, [string]$Script, [object[]]$Arguments = @(), [string]$Key = '')
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions = 'ReuseThread'
    $rs.Open()
    $ps = [PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Shared.Loader + "`n" + $Script)
    foreach ($a in $Arguments) { [void]$ps.AddArgument($a) }
    $handle = $ps.BeginInvoke()
    if ($Key) { $Shared.Runners[$Key] = @{ PS = $ps; Handle = $handle; Runspace = $rs } }
    return $handle
}

function Complete-YakuRunner {
    param($Shared, $Key)
    $r = $Shared.Runners[$Key]
    if (!$r -or !$r.Handle.IsCompleted) { return }
    $Shared.Runners.Remove($Key)
    try {
        [void]$r.PS.EndInvoke($r.Handle)
        foreach ($e in $r.PS.Streams.Error) { Write-YakuLog ("runner error: " + $e) 'WARN' }
    } catch { Write-YakuLog ('runner failed: ' + $_.Exception.Message) 'WARN' }
    finally { $r.PS.Dispose(); $r.Runspace.Dispose() }
}

function Start-YakuCopilotSignin {
    param($Shared)
    $key = 'copilot-signin'
    $pending = @{ state = 'signin_required'; message = 'Edge ウィンドウでサインインしてください'; signing = $true }
    [Threading.Monitor]::Enter($Shared.Runners.SyncRoot)
    try {
        Complete-YakuRunner $Shared $key
        if ($Shared.StopRequested) { throw (ConvertTo-YakuCopilotBridgeError 'cancelled') }
        if (!$Shared.Runners.ContainsKey($key)) {
            $Shared.Copilot = $pending
            try {
                $null = Start-YakuBackgroundScript -Shared $Shared -Key $key -Script 'Invoke-YakuCopilotSignin -Shared $args[0]' -Arguments @($Shared)
            } catch {
                $Shared.Copilot = @{ state = 'error'; message = '接続エラー' }
                throw
            }
        }
        return $pending
    } finally { [Threading.Monitor]::Exit($Shared.Runners.SyncRoot) }
}

function Start-YakuCopilotReconnect {
    param($Shared)
    $key = 'copilot-reconnect'
    [Threading.Monitor]::Enter($Shared.Runners.SyncRoot)
    try {
        Complete-YakuRunner $Shared $key
        if ($Shared.StopRequested) { throw (ConvertTo-YakuCopilotBridgeError 'cancelled') }
        $current = $Shared.Copilot
        if ($current.code -eq 'ERR_COPILOT_CAPTCHA') { return Start-YakuCopilotSignin -Shared $Shared }
        if ($current.signing -or $Shared.Runners.ContainsKey($key)) { return $current }

        $pending = @{ state = 'launching'; message = '接続を確認中…'; reconnecting = $true }
        $Shared.Copilot = $pending
        $script = {
            $s, $pending = $args
            while (!$s.CopilotGate.Wait(250)) {
                if ($s.StopRequested) { return }
            }
            try {
                if ($s.StopRequested -or ![object]::ReferenceEquals($s.Copilot, $pending)) { return }
                $status = Get-YakuCopilotStatus -Shared $s
                [Threading.Monitor]::Enter($s.SyncRoot)
                try {
                    if ([object]::ReferenceEquals($s.Copilot, $pending)) { $s.Copilot = $status }
                } finally { [Threading.Monitor]::Exit($s.SyncRoot) }
            } finally { [void]$s.CopilotGate.Release() }
        }.ToString()
        try {
            $null = Start-YakuBackgroundScript -Shared $Shared -Key $key -Script $script -Arguments @($Shared, $pending)
        } catch {
            $Shared.Copilot = @{ state = 'error'; message = '接続エラー' }
            throw
        }
        return $pending
    } finally { [Threading.Monitor]::Exit($Shared.Runners.SyncRoot) }
}

function Start-YakuJobRunner {
    param($Shared, [string]$JobId)
    $Shared.ActiveJobId = $JobId
    $Shared.ActiveInspectId = $null
    $job = $Shared.Jobs[$JobId]
    $job.runningInProcess = $true
    $null = Start-YakuBackgroundScript -Shared $Shared -Key $JobId -Script 'Invoke-YakuFileJobRun -Shared $args[0] -JobId $args[1]' -Arguments @($Shared, $JobId)
}

function Get-YakuKnownOutputPaths {
    # このデータフォルダのジョブが出力したブック（メモリ上のジョブ＋jobs\*\job.json）。
    param($Shared)
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $add = {
        param($Outputs)
        foreach ($o in @($Outputs)) {
            if ($null -eq $o) { continue }
            $p = [string]$o.outputPath
            if ([string]::IsNullOrWhiteSpace($p)) { continue }
            try { [void]$set.Add([IO.Path]::GetFullPath($p)) } catch {}
        }
    }
    foreach ($k in @($Shared.Jobs.Keys)) { $j = $Shared.Jobs[$k]; if ($null -ne $j) { & $add $j['outputs'] } }
    foreach ($d in @(Get-ChildItem -LiteralPath (Get-YakuJobsDir) -Directory -ErrorAction SilentlyContinue)) {
        $j = Read-YakuJsonFile -Path (Join-Path $d.FullName 'job.json')
        if ($null -ne $j) { & $add $j.outputs }
    }
    return ,$set
}

function Assert-YakuKnownOutputPath {
    <#
      /api/excel/open・/api/excel/jump は、ジョブが出力したブック（.xlsx/.xlsm）と、その保存先フォルダだけを開く。
      任意パスの実行（.exe・.lnk・.bat 等）を防ぐ多層防御。拡張子の確認は Open-YakuExcelPath / Invoke-YakuExcelJump でも行う。
    #>
    param($Shared, [string]$Path, [bool]$AllowFolder = $false)
    if ([string]::IsNullOrWhiteSpace($Path)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ファイルが見つかりません。') }
    $full = ''
    try { $full = [IO.Path]::GetFullPath($Path) } catch { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ファイルが見つかりません。' -Detail $Path) }
    $known = Get-YakuKnownOutputPaths -Shared $Shared
    if ($known.Contains($full)) { return $full }
    if ($AllowFolder -and (Test-Path -LiteralPath $full -PathType Container)) {
        foreach ($k in $known) { if ([string]::Equals([IO.Path]::GetDirectoryName($k).TrimEnd('\'), $full.TrimEnd('\'), [StringComparison]::OrdinalIgnoreCase)) { return $full } }
    }
    throw (New-YakuCodedException -Code 'ERR_PATH_NOT_ALLOWED' -Message 'このファイルは Yakulingo から開けません。翻訳結果のブックは、完了画面の［Excel で開く］から開いてください。' -Detail $Path)
}

function Test-YakuJobRunning {
    param($Shared)
    if (-not $Shared.ActiveJobId) { return $false }
    $j = $Shared.Jobs[$Shared.ActiveJobId]
    return ($null -ne $j -and ([string]$j.status -in $script:YakuActiveStatuses -or [bool]$j.runningInProcess))
}

# ---------------------------------------------------------------- ルーティング

function Assert-YakuApiSecurity {
    param($Shared, $Request)
    $expectedHost = '127.0.0.1:' + $Shared.Port
    $h = ''; if ($Request.Headers.ContainsKey('Host')) { $h = $Request.Headers['Host'] }
    if ($h -ne $expectedHost) { throw (New-YakuCodedException -Code 'ERR_AUTH_FORBIDDEN' -Message $script:YakuErrorMessages.ERR_AUTH_FORBIDDEN -Detail 'host mismatch') }
    $tok = ''; if ($Request.Headers.ContainsKey('X-Yaku-Session')) { $tok = $Request.Headers['X-Yaku-Session'] }
    if (-not (Test-YakuConstantTimeEquals -A $tok -B $Shared.Token)) { throw (New-YakuCodedException -Code 'ERR_AUTH_FORBIDDEN' -Message $script:YakuErrorMessages.ERR_AUTH_FORBIDDEN -Detail 'session token mismatch') }
    if ($Request.Headers.ContainsKey('Sec-Fetch-Site')) {
        $sfs = $Request.Headers['Sec-Fetch-Site']
        if ($sfs -ne 'same-origin' -and $sfs -ne 'none') { throw (New-YakuCodedException -Code 'ERR_AUTH_FORBIDDEN' -Message $script:YakuErrorMessages.ERR_AUTH_FORBIDDEN -Detail 'cross-site request') }
    }
    if ($Request.Method -eq 'POST') {
        $o = ''; if ($Request.Headers.ContainsKey('Origin')) { $o = $Request.Headers['Origin'] }
        if ($o -ne ('http://' + $expectedHost)) { throw (New-YakuCodedException -Code 'ERR_AUTH_FORBIDDEN' -Message $script:YakuErrorMessages.ERR_AUTH_FORBIDDEN -Detail 'origin mismatch') }
    }
}

function Invoke-YakuHttpConnection {
    param($Client, $Shared)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $stream = $null; $req = $null; $status = 0
    try {
        $Client.ReceiveTimeout = 30000
        $Client.SendTimeout = 30000
        $stream = $Client.GetStream()
        $req = Read-YakuHttpRequest -Stream $stream
        if ($null -eq $req) { return }
        $status = Invoke-YakuRoute -Shared $Shared -Request $req -Stream $stream
    } catch {
        $code = Get-YakuErrorCode $_
        if ([string]::IsNullOrWhiteSpace($code)) { $code = 'ERR_INTERNAL'; Write-YakuLog ("unhandled: " + $_.Exception.Message + ' ' + $_.ScriptStackTrace) 'ERROR' }
        $meta = $null; $msg = ''; $detail = ''
        $ex = $_.Exception
        while ($null -ne $ex) { if ($ex.Data.Contains('YakuCode')) { $meta = $ex.Data['YakuMeta']; $msg = [string]$ex.Data['YakuMessage']; $detail = [string]$ex.Data['YakuDetail']; break }; $ex = $ex.InnerException }
        if ($code -eq 'ERR_INTERNAL') { $msg = '処理中に問題が発生しました。'; $detail = $_.Exception.Message }
        try { if ($null -ne $stream) { Write-YakuError -Stream $stream -Code $code -Message $msg -Detail $detail -Meta $meta } } catch {}
        $status = if ($script:YakuErrorStatus.ContainsKey($code)) { $script:YakuErrorStatus[$code] } else { 500 }
    } finally {
        try { if ($null -ne $stream) { $stream.Dispose() } } catch {}
        try { $Client.Close() } catch {}
        if ($null -ne $req) { Write-YakuLog ('{0} {1} -> {2} ({3} ms)' -f $req.Method, $req.Path, $status, $sw.ElapsedMilliseconds) 'DEBUG' }
    }
}

function Invoke-YakuRoute {
    param($Shared, $Request, $Stream)
    $m = $Request.Method; $p = $Request.Path
    if ($m -eq 'GET' -and $p -eq '/api/instance') {
        Write-YakuJson -Stream $Stream -Status 200 -Object (Get-YakuInstanceObject -Shared $Shared)
        return 200
    }
    if ($p.StartsWith('/api/') -or $p -eq '/shutdown') {
        Assert-YakuApiSecurity -Shared $Shared -Request $Request
        $r = Invoke-YakuApi -Shared $Shared -Request $Request -Stream $Stream
        return $r
    }
    # 静的ファイル：DNS リバインディング対策として Host を必ず照合する。
    $h = ''; if ($Request.Headers.ContainsKey('Host')) { $h = $Request.Headers['Host'] }
    if ($h -ne ('127.0.0.1:' + $Shared.Port)) { Write-YakuError -Stream $Stream -Code 'ERR_AUTH_FORBIDDEN' -Detail 'host mismatch'; return 403 }
    if ($m -ne 'GET') { Write-YakuHttpResponse -Stream $Stream -Status 405 -ContentType 'text/plain' -Body ([Text.Encoding]::UTF8.GetBytes('Method Not Allowed')); return 405 }
    if ($p -eq '/' -or $p -eq '/index.html') {
        $html = Get-YakuIndexHtml -Shared $Shared
        if ($null -eq $html) { Write-YakuHttpResponse -Stream $Stream -Status 503 -ContentType 'text/plain; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes('画面ファイル（www\index.html）が見つかりません。')); return 503 }
        $csp = "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"
        Write-YakuHttpResponse -Stream $Stream -Status 200 -ContentType 'text/html; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($html)) -Extra @{ 'Content-Security-Policy' = $csp }
        return 200
    }
    $f = Get-YakuStaticFile -Shared $Shared -Path $p
    if ($null -eq $f) {
        if ($p -eq '/favicon.ico') { Write-YakuHttpResponse -Stream $Stream -Status 204 -ContentType $null -Body $null; return 204 }
        Write-YakuHttpResponse -Stream $Stream -Status 404 -ContentType 'text/plain' -Body ([Text.Encoding]::UTF8.GetBytes('Not Found')); return 404
    }
    Write-YakuHttpResponse -Stream $Stream -Status 200 -ContentType $f.Type -Body $f.Bytes
    return 200
}

function Invoke-YakuApi {
    param($Shared, $Request, $Stream)
    $m = $Request.Method; $p = $Request.Path
    $ok = { param($o) Write-YakuJson -Stream $Stream -Status 200 -Object $o; return 200 }
    if ($m -eq 'GET' -and $p -eq '/api/health') {
        $copilot = $Shared.Copilot
        return (& $ok ([ordered]@{ ok = $true; copilot = [ordered]@{ state = [string]$copilot.state; message = [string]$copilot.message }; activeJobId = $Shared.ActiveJobId }))
    }
    if ($m -eq 'GET' -and $p -match '^/api/jobs/(job_[0-9_]+_[0-9a-f]{8})$') {
        $job = Get-YakuJob -Shared $Shared -JobId $Matches[1]
        if ($null -eq $job) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ジョブが見つかりません。') }
        return (& $ok ([ordered]@{ ok = $true; job = (ConvertTo-YakuJobView $job) }))
    }
    if ($m -ne 'POST') { Write-YakuError -Stream $Stream -Code 'ERR_FILE_NOT_FOUND' -Message '見つかりません。' -Detail "$m $p"; return 404 }

    if ($p -eq '/api/files/upload') { return (& $ok (Save-YakuUploadBody -Stream $Stream -Request $Request -Shared $Shared)) }
    $body = Read-YakuJsonBody -Stream $Stream -Request $Request
    switch -Regex ($p) {
        '^/api/copilot/(signin|reconnect)$' {
            if ($Shared.UseMock) { return (& $ok ([ordered]@{ ok = $true; copilot = [ordered]@{ state = 'mock'; message = 'テスト用の翻訳（モック）' } })) }
            $st = if ($Matches[1] -eq 'reconnect') { Start-YakuCopilotReconnect -Shared $Shared } else { Start-YakuCopilotSignin -Shared $Shared }
            return (& $ok ([ordered]@{ ok = $true; copilot = [ordered]@{ state = [string]$st.state; message = [string]$st.message } }))
        }
        '^/api/window/focus$' {
            $h = Find-YakuWindowByTitle -TitlePrefix 'Yakulingo'
            if ($h -ne [IntPtr]::Zero) { $null = Show-YakuWindow -Hwnd $h }
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/api/settings$' {
            $s = $Shared.Settings
            $new = [ordered]@{ direction = [string]$s.direction; unitMode = [string]$s.unitMode; overflowMode = [string]$s.overflowMode }
            if ($body.PSObject.Properties.Name -contains 'direction') { if ([string]$body.direction -notin @('auto', 'ja_to_en', 'en_to_ja')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message '翻訳方向の指定が正しくありません。') }; $new.direction = [string]$body.direction }
            if ($body.PSObject.Properties.Name -contains 'unitMode') { if ([string]$body.unitMode -notin @('oku', 'bn', '100M_yen')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message '単位の指定が正しくありません。') }; $new.unitMode = [string]$body.unitMode }
            if ($body.PSObject.Properties.Name -contains 'overflowMode') { if ([string]$body.overflowMode -notin @('wrap_and_report', 'allow_shrink_7pt')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message '収まらない時の指定が正しくありません。') }; $new.overflowMode = [string]$body.overflowMode }
            $Shared.Settings = $new
            Write-YakuAtomicJson -Path (Get-YakuUserSettingsPath) -Object $new
            return (& $ok ([ordered]@{ ok = $true; settings = $new }))
        }
        '^/api/session/reset-view$' {
            $Shared.ActiveInspectId = $null
            if (-not (Test-YakuJobRunning -Shared $Shared)) { $Shared.ActiveJobId = $null }
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/(api/)?shutdown$' {
            $force = [bool]($body.PSObject.Properties.Name -contains 'force' -and $body.force)
            if ((Test-YakuJobRunning -Shared $Shared) -and -not $force) { throw (New-YakuCodedException -Code 'ERR_JOB_ALREADY_RUNNING' -Message '翻訳を実行中です。中断して終了する場合は［中断して終了］を選んでください。') }
            if (Test-YakuJobRunning -Shared $Shared) { $null = Stop-YakuFileJob -Shared $Shared -JobId $Shared.ActiveJobId }
            $Shared.StopRequested = $true
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/api/files/pick$' {
            $multi = $true; if ($body.PSObject.Properties.Name -contains 'multi') { $multi = [bool]$body.multi }
            $paths = @(Show-YakuFileDialog -Multi $multi | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            return (& $ok ([ordered]@{ ok = $true; cancelled = ($paths.Count -eq 0); sources = @($paths | ForEach-Object { [ordered]@{ kind = 'local_path'; path = $_ } }) }))
        }
        '^/api/folders/pick$' {
            $dir = Show-YakuFolderDialog -InitialDir ([string]$body.initialDir)
            return (& $ok ([ordered]@{ ok = $true; cancelled = [string]::IsNullOrWhiteSpace($dir); folderPath = $dir }))
        }
        '^/api/files/inspect$' {
            $override = $null; if ($body.PSObject.Properties.Name -contains 'outputDirOverride') { $override = [string]$body.outputDirOverride }
            $idir = 'auto'; if ($body.PSObject.Properties.Name -contains 'direction' -and -not [string]::IsNullOrWhiteSpace([string]$body.direction)) { $idir = [string]$body.direction }
            return (& $ok (Invoke-YakuInspect -Shared $Shared -Sources @($body.sources) -OutputDirOverride $override -Direction $idir))
        }
        '^/api/jobs/file$' {
            $busyMessage = 'ほかのファイルを翻訳中です。完了してから開始してください。'
            $gate = $Shared.JobStartGate
            if ($null -ne $gate -and -not $gate.Wait(0)) { throw (New-YakuCodedException -Code 'ERR_JOB_ALREADY_RUNNING' -Message $busyMessage -Detail 'job start in progress') }
            try {
                if (Test-YakuJobRunning -Shared $Shared) { throw (New-YakuCodedException -Code 'ERR_JOB_ALREADY_RUNNING' -Message $busyMessage) }
                $job = New-YakuFileJob -Shared $Shared -Request $body
                Start-YakuJobRunner -Shared $Shared -JobId $job.jobId
            } finally { if ($null -ne $gate) { [void]$gate.Release() } }
            return (& $ok ([ordered]@{ ok = $true; jobId = $job.jobId }))
        }
        '^/api/jobs/(job_[0-9_]+_[0-9a-f]{8})/cancel$' {
            $id = $Matches[1]
            $job = Stop-YakuFileJob -Shared $Shared -JobId $id
            return (& $ok ([ordered]@{ ok = $true; status = [string]$job.status; resumable = [bool]$job.resumable }))
        }
        '^/api/jobs/(job_[0-9_]+_[0-9a-f]{8})/discard$' {
            $null = Remove-YakuFileJob -Shared $Shared -JobId $Matches[1]
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/api/jobs/(job_[0-9_]+_[0-9a-f]{8})/review-action$' { return (& $ok (Invoke-YakuReviewAction -Shared $Shared -JobId $Matches[1] -Body $body)) }
        '^/api/jobs/(job_[0-9_]+_[0-9a-f]{8})/publish-pending$' { return (& $ok (Invoke-YakuPublishPending -Shared $Shared -JobId $Matches[1] -Body $body)) }
        '^/api/excel/open$' {
            $reveal = [bool]($body.PSObject.Properties.Name -contains 'revealInExplorer' -and $body.revealInExplorer)
            $target = Assert-YakuKnownOutputPath -Shared $Shared -Path ([string]$body.path) -AllowFolder $reveal
            Open-YakuExcelPath -Path $target -RevealInExplorer $reveal
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/api/excel/jump$' {
            $target = Assert-YakuKnownOutputPath -Shared $Shared -Path ([string]$body.path)
            Invoke-YakuExcelJump -Path $target -SheetName ([string]$body.sheetName) -TargetKind ([string]$body.targetKind) -Address ([string]$body.address)
            return (& $ok ([ordered]@{ ok = $true }))
        }
        '^/api/translate/text$' {
            $dir = if ($body.PSObject.Properties.Name -contains 'direction') { [string]$body.direction } else { 'auto' }
            $unit = if ($body.PSObject.Properties.Name -contains 'unitMode') { [string]$body.unitMode } else { [string]$Shared.Settings.unitMode }
            if ($unit -notin @('oku', 'bn', '100M_yen')) { $unit = 'oku' }
            $reg = if ($body.PSObject.Properties.Name -contains 'register') { [string]$body.register } else { 'auto' }
            $prev = $null; if ($body.PSObject.Properties.Name -contains 'previousTranslation') { $prev = $body.previousTranslation }
            $text = [string]$body.text
            if ([string]::IsNullOrWhiteSpace($text)) { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message '翻訳する文章を入力してください。') }
            return (& $ok (Invoke-YakuTextTranslation -Shared $Shared -Text $text -Direction $dir -UnitMode $unit -Register $reg -Shorten ([bool]$body.shorten) -PreviousTranslation $prev))
        }
    }
    Write-YakuError -Stream $Stream -Code 'ERR_FILE_NOT_FOUND' -Message '見つかりません。' -Detail "$m $p"
    return 404
}

# ---------------------------------------------------------------- サーバー本体

function Start-YakuUiHost {
    <#
      127.0.0.1 の TcpListener で待ち受け、各接続を STA RunspacePool に渡す（長い処理でも他の要求を止めない）。
      $Shared.StopRequested が立つまで戻らない。-OnStarted は待受開始直後に 1 回呼ばれる。
    #>
    param($Shared, [int]$Port = 0, [scriptblock]$OnStarted = $null, [scriptblock]$OnTick = $null)
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $listener.Start()
    $Shared.Port = ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $pool = [runspacefactory]::CreateRunspacePool(1, 8, $iss, $Host)
    $pool.ApartmentState = 'STA'
    $pool.ThreadOptions = 'ReuseThread'
    $pool.Open()
    $pending = New-Object System.Collections.Generic.List[object]
    $dispatch = 'param($c, $s) if (-not (Get-Command Invoke-YakuHttpConnection -ErrorAction SilentlyContinue)) { Invoke-Expression $s.Loader }; Invoke-YakuHttpConnection -Client $c -Shared $s'
    if ($OnStarted) { & $OnStarted $Shared }
    $lastTick = [DateTime]::UtcNow
    try {
        while (-not [bool]$Shared.StopRequested) {
            if ($listener.Pending()) {
                $client = $listener.AcceptTcpClient()
                $ps = [PowerShell]::Create()
                $ps.RunspacePool = $pool
                [void]$ps.AddScript($dispatch).AddArgument($client).AddArgument($Shared)
                $pending.Add(@{ PS = $ps; Handle = $ps.BeginInvoke() })
            } else { Start-Sleep -Milliseconds 10 }
            for ($i = $pending.Count - 1; $i -ge 0; $i--) {
                if ($pending[$i].Handle.IsCompleted) {
                    try { [void]$pending[$i].PS.EndInvoke($pending[$i].Handle) } catch { Write-YakuLog ('worker error: ' + $_.Exception.Message) 'WARN' }
                    $pending[$i].PS.Dispose(); $pending.RemoveAt($i)
                }
            }
            [Threading.Monitor]::Enter($Shared.Runners.SyncRoot)
            try {
                foreach ($k in @($Shared.Runners.Keys)) { Complete-YakuRunner $Shared $k }
            } finally { [Threading.Monitor]::Exit($Shared.Runners.SyncRoot) }
            if ($OnTick -and ([DateTime]::UtcNow - $lastTick).TotalSeconds -ge 2) { $lastTick = [DateTime]::UtcNow; try { & $OnTick $Shared } catch {} }
        }
        # 応答中の要求（shutdown の応答など）を送り切ってから閉じる。
        $dl = New-YakuDeadline -Seconds 5
        while ($pending.Count -gt 0 -and -not (Test-YakuDeadlineExpired -Deadline $dl)) {
            for ($i = $pending.Count - 1; $i -ge 0; $i--) { if ($pending[$i].Handle.IsCompleted) { $pending[$i].PS.Dispose(); $pending.RemoveAt($i) } }
            Start-Sleep -Milliseconds 20
        }
    } finally {
        try { $listener.Stop() } catch {}
        $Shared.StopRequested = $true
        # signin の HTTP 待機を解除してから Runspace を停止する。
        if (!$Shared.UseMock) {
            try { Stop-YakuCopilotEdge -Shared $Shared } catch { Write-YakuLog $_.Exception.Message 'WARN' }
        }
        foreach ($k in @($Shared.Runners.Keys)) {
            try { $Shared.Runners[$k].PS.Stop() } catch { Write-YakuLog $_.Exception.Message 'WARN' }
            Complete-YakuRunner $Shared $k
        }
        try { $pool.Close(); $pool.Dispose() } catch {}
    }
}

function Start-YakuCopilotMonitor {
    # Copilot 状態の定期確認（翻訳ターン実行中は health を取得しない）。
    param($Shared)
    if ($Shared.UseMock) { return }
    $script = @'
$s = $args[0]
$first = $true
while (-not [bool]$s.StopRequested) {
    try {
        if ($s.CopilotGate.Wait(0)) {
            try {
                $before = $s.Copilot
                if (!$before.sticky -and !$before.signing -and !$before.reconnecting) {
                    $status = Get-YakuCopilotStatus -Shared $s -NoLaunch:(-not $first)
                    [Threading.Monitor]::Enter($s.SyncRoot)
                    try {
                        if ([object]::ReferenceEquals($before, $s.Copilot)) { $s.Copilot = $status }
                    } finally { [Threading.Monitor]::Exit($s.SyncRoot) }
                }
            } finally { [void]$s.CopilotGate.Release() }
            $first = $false
        }
    } catch {}
    for ($i = 0; $i -lt 40 -and -not [bool]$s.StopRequested; $i++) { Start-Sleep -Milliseconds 250 }
}
'@
    $null = Start-YakuBackgroundScript -Shared $Shared -Key 'copilot-monitor' -Script $script -Arguments @($Shared)
}
