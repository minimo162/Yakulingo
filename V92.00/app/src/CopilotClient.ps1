# CopilotClient.ps1 — Copilot Bridge /v2・応答契約検証・モック翻訳。

function New-YakuCodedException {
    param([string]$Code, [string]$Message, [string]$Detail = '')
    $ex = New-Object System.InvalidOperationException(($Code + ': ' + $Message))
    $ex.Data['YakuCode'] = $Code
    $ex.Data['YakuDetail'] = $Detail
    $ex.Data['YakuMessage'] = $Message
    return $ex
}

function Get-YakuErrorCode {
    param($ErrorRecord)
    $ex = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($null -ne $ex) {
        if ($ex.Data -and $ex.Data.Contains('YakuCode')) { return [string]$ex.Data['YakuCode'] }
        if ($ex.Message -match '^(ERR_[A-Z_]+):') { return $Matches[1] }
        $ex = $ex.InnerException
    }
    return ''
}

# ---------------------------------------------------------------- Edge と設定

function Get-YakuEdgePath {
    foreach ($p in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe", "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe")) {
        if (-not [string]::IsNullOrWhiteSpace($p) -and (Test-Path -LiteralPath $p -PathType Leaf)) { return $p }
    }
    return 'msedge.exe'
}

function Get-YakuDefaultConfig {
    if ($null -ne $script:YakuDefaultConfigCache) { return $script:YakuDefaultConfigCache }
    try {
        $p = Join-Path (Get-YakuAppRoot) 'config\settings.default.json'
        if ([System.IO.File]::Exists($p)) {
            $script:YakuDefaultConfigCache = ([IO.File]::ReadAllText($p) | ConvertFrom-Json)
            return $script:YakuDefaultConfigCache
        }
    } catch {}
    return $null
}

function Get-YakuEdgeProfileDir {
    # Copilot 用 Edge のプロファイル。データフォルダ（既定 %USERPROFILE%\.yakulingo-ps、テストは YAKULINGO_DATA_DIR）配下に統一。
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_EDGE_PROFILE)) { return [string]$env:YAKULINGO_EDGE_PROFILE }
    return (Join-Path (Get-YakuDataDir) 'edge-profile')
}

function ConvertFrom-YakuCopilotReplyText {
    # ゼロ幅制御文字（U+200B..U+200F, U+2060, U+FEFF）・NBSP・防御的 Markdown バックスラッシュエスケープを正規化する。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $t = [regex]::Replace($t, '[\u200B-\u200F\u2060\uFEFF]', '')
    $t = $t.Replace([char]0x00A0, ' ')
    $t = [regex]::Replace($t, '\\([\\`*_{}\[\]()#+\-.!|<>~])', '$1')
    $t = $t.Replace("`r`n", "`n").Replace("`r", "`n")
    return $t
}

function Get-YakuCompactText {
    param([AllowNull()][string]$Text)
    return ([regex]::Replace([string]$Text, '[\s\u00A0\u200B-\u200F\u2060\uFEFF]+', ''))
}

function Test-YakuPromptEcho {
    param([AllowNull()][string]$NormalizedText, [AllowNull()][string]$SentPrompt = '')
    $t = [string]$NormalizedText
    if ([string]::IsNullOrWhiteSpace($t)) { return $false }
    if (-not [string]::IsNullOrEmpty($SentPrompt)) {
        $c1 = Get-YakuCompactText $t
        $c2 = Get-YakuCompactText $SentPrompt
        if ($c2.Length -gt 0 -and [string]::Equals($c1, $c2, [StringComparison]::Ordinal)) { return $true }
    }
    $hasOutFmt = [regex]::IsMatch($t, '(?m)^\s*(?:OUTPUT FORMAT|出力形式)\s*$')
    if ($hasOutFmt) {
        if ([regex]::IsMatch($t, '(?m)^\s*(?:ABSOLUTE RULES|絶対ルール|CURRENT TRANSLATION|PAIRS)\s*$') -or
            $t.Contains('After the last item, output this line exactly:') -or
            $t.Contains('最後の項目の後に、次の 1 行をそのまま出力してください')) {
            return $true
        }
    }
    return $false
}

function Get-YakuReplyBody {
    # 単独行の終端マーカー YAKULINGO_END:<request_id> までを返す。無ければ $null。プロンプトエコーは除外する。
    # 行頭・行末の軽い装飾（引用記号・括弧・句読点・注番号）は許容し、文中埋め込みや別 ID 接頭辞一致は拒否する（X92-04）。
    param([AllowNull()][string]$Text, [string]$RequestId, [AllowNull()][string]$SentPrompt = '')
    if ([string]::IsNullOrWhiteSpace($RequestId)) { return $null }
    $t = ConvertFrom-YakuCopilotReplyText $Text
    if (Test-YakuPromptEcho -NormalizedText $t -SentPrompt $SentPrompt) { return $null }
    $marker = 'YAKULINGO_END:' + $RequestId
    $lead = '[ \t>*_`"' + "'" + '「『（(\[【•・\-]*'
    $trail = '(?:[ \t*_`"' + "'" + '」』）)\]】。.．、，,!:;！：；¹²³⁴⁵⁶⁷⁸⁹⁰]|\[[0-9]{1,3}\]|\([0-9]{1,3}\))*'
    $pat = '(?m)^' + $lead + [regex]::Escape($marker) + $trail + '$'
    $ms = [regex]::Matches($t, $pat)
    if ($ms.Count -eq 0) {
        $idx = $t.IndexOf($marker, [StringComparison]::Ordinal)
        if ($idx -ge 0) {
            $s = [Math]::Max(0, $idx - 20)
            $e = [Math]::Min($t.Length, $idx + $marker.Length + 20)
            $snippet = $t.Substring($s, $e - $s).Replace("`r", '\r').Replace("`n", '\n')
            if ($script:YakuLastRejectedMarkerSnippet -ne $snippet) {
                $script:YakuLastRejectedMarkerSnippet = $snippet
                Write-YakuLog ("Get-YakuReplyBody: marker rejected around=[$snippet]") 'WARN'
            }
        }
        return $null
    }
    $lastMatch = $ms[$ms.Count - 1]
    $body = $t.Substring(0, $lastMatch.Index).TrimEnd()
    if (Test-YakuPromptEcho -NormalizedText $body -SentPrompt $SentPrompt) { return $null }
    return $body
}

# BridgeCommon の StrictMode を呼び出し側へ漏らさない。
$script:YakuBridgeClientModule = New-Module -ArgumentList (Join-Path $PSScriptRoot '..\copilot-bridge\CopilotBridgeClient.ps1') -ScriptBlock {
    param($clientPath)
    . $clientPath
    Export-ModuleMember -Function Connect-CopilotBridge, Disconnect-CopilotBridge, Initialize-CopilotBridge,
        Read-BridgeText, Start-CopilotBridgeJob, Get-CopilotBridgeJob, Stop-CopilotBridgeJob,
        Invoke-BridgeHttp, Test-BridgeProcess
} | Import-Module -Scope Local -PassThru

$script:YakuBridgeStandalone = [hashtable]::Synchronized(@{ CopilotPoolSize = 1; BridgeSync = [object]::new() })

function Get-YakuCopilotBridgeStateDir {
    param([string]$EdgeProfileDir)
    # Bridge v0.2.2 は discovery 時にプロファイルを照合しない。
    $key = [IO.Path]::GetFullPath($EdgeProfileDir).TrimEnd('\').ToLowerInvariant()
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hash = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($key)) }
    finally { $sha.Dispose() }
    $suffix = [BitConverter]::ToString($hash, 0, 8).Replace('-', '').ToLowerInvariant()
    return Join-Path (Join-Path (Get-YakuDataDir) 'copilot-bridge') $suffix
}

function Get-YakuCopilotBridgeConnection {
    param($Shared, [switch]$NoLaunch, [switch]$ForSignin)
    if ($null -eq $Shared) { $Shared = $script:YakuBridgeStandalone }
    [Threading.Monitor]::Enter($Shared.BridgeSync)
    try {
        if ($Shared.StopRequested) { throw 'cancelled' }
        $connection = $Shared.CopilotBridge
        $profileDir = Get-YakuEdgeProfileDir
        $stateDir = Get-YakuCopilotBridgeStateDir $profileDir
        if ($connection -and (Test-BridgeProcess $connection.pid $connection.startTimeUtc)) {
            if ($connection.StateDir -eq $stateDir) { return $connection }
            if ($NoLaunch) { return }
            Stop-YakuCopilotEdge -Shared $Shared
        }
        $Shared.CopilotBridge = $null
        if ($NoLaunch) { return }
        $transport = if ($Shared.CopilotBridgeTransport) { $Shared.CopilotBridgeTransport } else { 'cdp' }
        $size = $Shared.CopilotPoolSize
        $connection = Connect-CopilotBridge -ClientName 'yakulingo-v92' -StateDir $stateDir -EdgeProfileDir $profileDir -Transport $transport -PoolSize $size
        $Shared.CopilotBridge = $connection
        try {
            if ($Shared.StopRequested) { throw 'cancelled' }
            # signin 自身がブラウザーを初期化する。warmup と同じスロットを競合させない。
            if (!$ForSignin) { $null = Initialize-CopilotBridge -Connection $connection -TargetReadyTabs $size }
            if ($Shared.StopRequested) { throw 'cancelled' }
        }
        catch {
            Stop-YakuCopilotEdge -Shared $Shared
            throw
        }
        return $connection
    } finally { [Threading.Monitor]::Exit($Shared.BridgeSync) }
}

function Stop-YakuCopilotEdge {
    param($Shared)
    if ($null -eq $Shared) { $Shared = $script:YakuBridgeStandalone }
    # 借用ホストは lease 解放後も応答待ちが続くため、ロック待ちより先に中断する。
    $signin = $Shared.CopilotSigninRequest
    if ($signin) { $signin.Abort() }
    [Threading.Monitor]::Enter($Shared.BridgeSync)
    try {
        $connection = $Shared.CopilotBridge
        if (!$connection) { return }
        if (Test-BridgeProcess $connection.pid $connection.startTimeUtc) {
            $process = Get-Process -Id $connection.pid
            try {
                # 最後の lease を解放すると非常駐ホストは自動終了することがある。
                try { Disconnect-CopilotBridge $connection }
                finally {
                    if ($connection.owned -and !$process.WaitForExit(250)) {
                        try { $null = Invoke-BridgeHttp $connection POST shutdown @{} }
                        catch { if (!$process.WaitForExit(5000)) { throw } }
                        if (!$process.WaitForExit(5000)) { throw 'bridge_shutdown_timeout' }
                    }
                }
            } finally { $process.Dispose() }
        }
        $Shared.CopilotBridge = $null
    } finally { [Threading.Monitor]::Exit($Shared.BridgeSync) }
}

function ConvertTo-YakuCopilotBridgeError {
    param([string]$Reason)
    $detail = $Reason
    switch ($Reason) {
        { $_ -in 'signin_required','signin_timeout','Bridge HTTP 423' } {
            $code = 'ERR_COPILOT_SIGNIN_REQUIRED'; $message = 'サインインが必要です'; break
        }
        'security_check' { $code = 'ERR_COPILOT_CAPTCHA'; $message = 'Copilot 画面でセキュリティ確認が必要です' }
        'edge_missing' { $code = 'ERR_COPILOT_ERROR'; $message = 'Microsoft Edge が見つかりません。' }
        'profile_in_use' { $code = 'ERR_COPILOT_ERROR'; $message = 'Copilot 用の Edge プロファイルが使用中です。' }
        'untrusted_origin' { $code = 'ERR_COPILOT_ERROR'; $message = '許可されていない接続先です。' }
        'Bridge HTTP 403' { $code = 'ERR_COPILOT_ERROR'; $message = 'Bridge へのアクセスが拒否されました（HTTP 403）。' }
        'refused' { $code = 'ERR_COPILOT_ERROR'; $message = 'Copilot が回答を拒否しました。' }
        'model_unavailable' { $code = 'ERR_COPILOT_ERROR'; $message = '指定された Copilot モデルを利用できません。' }
        'model_limit' { $code = 'ERR_COPILOT_LIMIT'; $message = 'Copilot の利用上限に達しました。' }
        'service_busy' { $code = 'ERR_COPILOT_BUSY'; $message = 'Copilot が混雑しています。' }
        'cancelled' { $code = 'ERR_JOB_CANCELLED'; $message = '中断しました。' }
        { $_ -in 'cdp_error','worker_error','internal_error' } {
            $code = 'ERR_COPILOT_ERROR'; $message = 'Copilot との通信でエラーが発生しました。'; break
        }
        default {
            $code = 'ERR_COPILOT_UNREACHABLE'
            $message = 'Copilot に接続できませんでした。'
            if ($Reason -in 'truncated','incomplete_output_stopped') {
                $detail = 'incomplete_output_stopped'
                $message = '終端マーカーが届く前に応答が停止しました。'
            } elseif ($Reason -in 'timeout','stall_timeout') { $message = 'Copilot の応答が時間内に完了しませんでした。' }
        }
    }
    return (New-YakuCodedException -Code $code -Message $message -Detail $detail)
}

function New-YakuCopilotBridgeRequest {
    param([string]$Prompt, [string]$RequestId, [int]$TimeoutSeconds, [int]$IncompleteStopSeconds)
    return @{
        prompt = $Prompt
        promptMode = 'raw'
        completion = @{
            endMarker = 'YAKULINGO_END:' + $RequestId
            appendEndMarkerInstruction = $false
            timeouts = @{ totalSec = $TimeoutSeconds; incompleteStopSec = $IncompleteStopSeconds }
        }
    }
}

function Invoke-YakuCopilotTurn {
    param([string]$Prompt, [string]$RequestId, [int]$TimeoutSeconds = 240,
        [scriptblock]$ShouldCancel = $null, [int]$IncompleteStopSeconds = 45, $Shared)
    $stopPending = $false
    $request = New-YakuCopilotBridgeRequest $Prompt $RequestId $TimeoutSeconds $IncompleteStopSeconds
    try {
        $connection = Get-YakuCopilotBridgeConnection -Shared $Shared
        if (($ShouldCancel -and (& $ShouldCancel)) -or $Shared.StopRequested) { throw 'cancelled' }
        $job = Start-CopilotBridgeJob -Connection $connection -Request $request
        $stopPending = $true
        $deadline = New-YakuDeadline -Seconds $TimeoutSeconds
        do {
            $cancel = $Shared.StopRequested -or ($ShouldCancel -and (& $ShouldCancel))
            if ($cancel -or (Test-YakuDeadlineExpired -Deadline $deadline -ExpectedTickSeconds 0.5)) {
                if ($cancel) { throw 'cancelled' }
                throw 'timeout'
            }
            $result = Get-CopilotBridgeJob -Connection $connection -JobId $job.jobId -WaitMs 500
        } while ($result.status -in 'queued','running')
        $reason = [string]$result.error.code
        $stopPending = $result.status -ne 'cancelled' -and $reason -in 'timeout','stall_timeout'
        if ($result.status -eq 'cancelled') { throw 'cancelled' }
        if ($stopPending) { throw $reason }
        if ($result.status -ne 'succeeded' -and ![string]::IsNullOrWhiteSpace($reason)) { throw $reason }
        if ($result.completionInfo.truncated) { throw 'truncated' }
        if ($result.status -ne 'succeeded') { throw 'internal_error' }
        if (!$result.completionInfo.endMarkerMatched) { throw 'truncated' }
        return ([string]$result.replyText + [char]10 + $request.completion.endMarker)
    } catch {
        if ($stopPending) {
            try { $null = Stop-CopilotBridgeJob -Connection $connection -JobId $job.jobId }
            catch { Write-YakuLog ("Bridge job stop failed: " + $_.Exception.Message) 'WARN' }
        }
        if (Get-YakuErrorCode $_) { throw }
        throw (ConvertTo-YakuCopilotBridgeError $_.Exception.Message)
    }
}

function Get-YakuCopilotStatus {
    param([switch]$NoLaunch, $Shared)
    try {
        $connection = Get-YakuCopilotBridgeConnection -Shared $Shared -NoLaunch:$NoLaunch
        if (!$connection) { return @{ state = 'error'; message = '接続エラー' } }
        $health = Invoke-BridgeHttp $connection GET health
        switch ($health.state) {
            'signin_required' { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
            { $_ -in 'idle','ready','warming' } {
                if ($health.pool.warm -ge 1 -or $health.pool.busy -gt 0) { return @{ state = 'ready'; message = '準備完了' } }
                if ($health.state -ne 'warming') {
                    $null = Invoke-BridgeHttp $connection POST warmup @{ targetReadyTabs = $health.pool.total }
                }
                return @{ state = 'launching'; message = '接続を確認中…' }
            }
            { $_ -in 'error','untrusted_origin' } { return @{ state = 'error'; message = '接続エラー' } }
            default { return @{ state = 'ready'; message = '準備完了' } }
        }
    } catch {
        $msg = $_.Exception.Message
        $now = [DateTime]::UtcNow
        if ($script:YakuStatusLastErrMsg -ne $msg -or $null -eq $script:YakuStatusLastErrUtc -or ($now - [DateTime]$script:YakuStatusLastErrUtc).TotalSeconds -ge 10) {
            $script:YakuStatusLastErrMsg = $msg
            $script:YakuStatusLastErrUtc = $now
            Write-YakuLog ("Get-YakuCopilotStatus error: " + $msg) 'WARN'
        }
        return @{ state = 'error'; message = '接続エラー' }
    }
}

function Invoke-YakuCopilotBridgeSigninRequest {
    param($Connection, $Shared)
    # 同梱関数が解決する HTTP 処理を、この子スコープでだけ差し替える。
    & $script:YakuBridgeClientModule {
        param($Connection, $Shared, $send)
        function Invoke-BridgeHttp($Connection, $Method, $Route, $Body) {
            & $send $Connection $Method $Route $Body $Shared
        }
        Invoke-CopilotBridgeSignin $Connection -TimeoutSec 300
    } $Connection $Shared ${function:Invoke-YakuCopilotCancelableBridgeHttp}
}

function Invoke-YakuCopilotCancelableBridgeHttp {
    param($Connection, $Method, $Route, $Body, $Shared)
    if (!(Test-BridgeProcess $Connection.pid $Connection.startTimeUtc)) { throw 'host_unavailable' }
    $token = Read-BridgeText ([IO.Path]::Combine($Connection.StateDir, 'bridge.token'))
    if ($token -notmatch '^[a-f0-9]{64}$') { throw 'invalid_token' }
    $data = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $Body -Depth 16 -Compress))
    $request = [Net.HttpWebRequest]::Create("http://127.0.0.1:$([int]$Connection.port)/v2/$Route")
    $request.Method = $Method
    $request.AllowAutoRedirect = $false
    $request.Proxy = $null
    $request.Timeout = ($Body.timeoutSec + 30) * 1000
    $request.ReadWriteTimeout = $request.Timeout
    $request.KeepAlive = $false
    $request.ServicePoint.Expect100Continue = $false
    $request.Headers['Authorization'] = 'Bearer ' + $token
    $request.ContentType = 'application/json; charset=utf-8'
    $request.ContentLength = $data.Length
    $Shared.CopilotSigninRequest = $request
    try {
        if ($Shared.StopRequested) { $request.Abort(); throw 'cancelled' }
        $stream = $request.GetRequestStream()
        try { $stream.Write($data, 0, $data.Length) } finally { $stream.Dispose() }
        $response = $request.GetResponse()
        try {
            $reader = [IO.StreamReader]::new($response.GetResponseStream(), [Text.Encoding]::UTF8)
            try { ConvertFrom-Json -InputObject $reader.ReadToEnd() -ErrorAction Stop }
            finally { $reader.Dispose() }
        } finally { $response.Dispose() }
    } catch [Net.WebException] {
        $failure = $_.Exception
        if ($failure.Response) {
            $status = [int]$failure.Response.StatusCode
            $failure.Response.Dispose()
        }
        if ($Shared.StopRequested -or $failure.Status -eq [Net.WebExceptionStatus]::RequestCanceled) { throw 'cancelled' }
        if (!$failure.Response) { throw 'host_unavailable' }
        if ($status -eq 408) { throw 'signin_timeout' }
        throw "Bridge HTTP $status"
    } finally { $Shared.CopilotSigninRequest = $null }
}

function Invoke-YakuCopilotSignin {
    param($Shared)
    try {
        $connection = Get-YakuCopilotBridgeConnection -Shared $Shared -ForSignin
        $null = Invoke-YakuCopilotBridgeSigninRequest -Connection $connection -Shared $Shared
        $st = @{ state = 'ready'; message = '準備完了' }
    } catch {
        $failure = ConvertTo-YakuCopilotBridgeError $_.Exception.Message
        if ($failure.Data['YakuCode'] -eq 'ERR_COPILOT_SIGNIN_REQUIRED') {
            $st = @{ state = 'signin_required'; message = 'Edge ウィンドウでサインインしてください' }
        } else { $st = @{ state = 'error'; message = '接続エラー' } }
    }
    if (!$Shared.StopRequested) { $Shared.Copilot = $st }
}

# ---------------------------------------------------------------- モック翻訳（-UseMockTranslator）

function Get-YakuMockWord {
    param([string]$Text)
    $md5 = [Security.Cryptography.MD5]::Create()
    try { $h = $md5.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text)) } finally { $md5.Dispose() }
    $words = @('Sales','Profit','Cost','Market','Volume','Plan','Result','Impact','Factor','Region','Model','Change','Review','Target','Outlook','Trend')
    return $words[$h[0] % $words.Count] + ' ' + $words[$h[1] % $words.Count].ToLowerInvariant()
}

function ConvertTo-YakuMockEnglish {
    param([string]$Text)
    $g = Get-YakuGlossary
    $out = [string]$Text
    # 用語集の日本語→英語（最長一致）。
    $terms = New-Object System.Collections.Generic.List[object]
    foreach ($k in $g.Exact.Keys) { if ((Test-YakuHasJapanese $k) -and $k.Length -ge 2) { $terms.Add([pscustomobject]@{ K = $k; V = [string]$g.Exact[$k] }) } }
    foreach ($t in @($terms | Sort-Object { $_.K.Length } -Descending)) { if ($out.Contains($t.K)) { $out = $out.Replace($t.K, ' ' + $t.V + ' ') } }
    $out = $out.Replace('、', ', ').Replace('。', '. ').Replace('：', ': ').Replace('「', '"').Replace('」', '"')
    $out = [regex]::Replace($out, '[぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ々〆ー]+', { param($m) ' ' + (Get-YakuMockWord $m.Value) + ' ' })
    $out = [regex]::Replace($out, '[ ]{2,}', ' ')
    $out = [regex]::Replace($out, ' +([,.:;)\]])', '$1')
    $out = [regex]::Replace($out, '([(\[]) +', '$1')
    $lines = $out -split "`n" | ForEach-Object { $_.Trim() }
    return ($lines -join "`n")
}

function Invoke-YakuMockReorderTags {
    # 語順が逆転する日→英を模擬：最初のタグ付きスパンを文末へ移す。
    param([string]$Text)
    $m = [regex]::Match($Text, '⟪s(\d+)⟫.*?⟪/s\1⟫')
    if (-not $m.Success -or $Text.Contains("`n")) { return $Text }
    $rest = ($Text.Remove($m.Index, $m.Length)).Trim()
    if ($rest -eq '') { return $Text }
    return ($rest.TrimEnd('.') + ' ' + $m.Value).Trim()
}

function Add-YakuMockLog {
    param([string]$Kind, [string[]]$Ids)
    $log = [string]$env:YAKULINGO_MOCK_LOG
    if ([string]::IsNullOrWhiteSpace($log)) { return }
    $line = (@{ kind = $Kind; ids = @($Ids); at = (Get-Date).ToString('o') } | ConvertTo-Json -Compress)
    $fs = New-Object IO.FileStream($log, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
    try { $b = [Text.Encoding]::UTF8.GetBytes($line + "`n"); $fs.Write($b, 0, $b.Length) } finally { $fs.Dispose() }
}

function Invoke-YakuMockTranslator {
    <#
      決定論的なモック。応答契約（[[ID:n]] / AUDIT_ALL_OK / [[FIX:n]] / YAKULINGO_END）を実 Copilot と同じ形で返す。
      故障注入（テスト専用）：MOCKDROP=伏せ字を常に落とす / MOCKFLAKY=初回だけ落とす / MOCKTAGBREAK=閉じタグを落とす /
                             MOCKAUDITFIX=Pass 2 で修正提案を返す / MOCKCUT=短縮で否定と数値を落とす
    #>
    param([string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en')
    $delay = 0
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_MOCK_DELAY_MS)) { $delay = [int]$env:YAKULINGO_MOCK_DELAY_MS }
    if ($delay -gt 0) { Start-Sleep -Milliseconds $delay }
    if ($null -eq $script:YakuMockSeen) { $script:YakuMockSeen = @{} }
    $sb = New-Object System.Text.StringBuilder
    if ($Kind -eq 'audit') {
        $fixes = New-Object System.Collections.Generic.List[string]
        foreach ($m in [regex]::Matches($Prompt, '(?ms)^\[\[ID:(\d+)\]\]\s*SOURCE:\s*(.*?)\r?\n\s*TRANSLATION:\s*(.*?)(?=^\[\[ID:|\z)')) {
            if ($m.Groups[2].Value -match 'MOCKAUDITFIX') { $fixes.Add(('[[FIX:{0}]] type=omission || {1} (reviewed)' -f $m.Groups[1].Value, $m.Groups[3].Value.Trim())) }
        }
        Add-YakuMockLog -Kind 'audit' -Ids @([regex]::Matches($Prompt, '\[\[ID:(\d+)\]\]') | ForEach-Object { $_.Groups[1].Value })
        if ($fixes.Count -eq 0) { [void]$sb.AppendLine('AUDIT_ALL_OK') } else { foreach ($f in $fixes) { [void]$sb.AppendLine($f) } }
        [void]$sb.Append('YAKULINGO_END:' + $RequestId)
        return $sb.ToString()
    }
    if ($Kind -eq 'shorten') {
        $cur = [regex]::Match($Prompt, '(?ms)CURRENT TRANSLATION\r?\n(.*?)\r?\n\r?\nOUTPUT FORMAT').Groups[1].Value.Trim()
        $short = $cur
        foreach ($pair in @(@('Variable Profit','VP'),@('Operating Profit','OP'),@(' per ','/'),@('Vehicle','Veh.'),@('excluding','excl.'),@('including','incl.'),@('approximately','approx.'),@('Environmental Regulation','Env. Reg.'),@(' the ',' '))) { $short = $short.Replace($pair[0], $pair[1]) }
        if ($short -eq $cur -and $cur.Length -gt 12) { $short = [regex]::Replace($cur, '\s*\([^()⟦⟧]*\)\s*$', '') }
        if ($cur -match 'MOCKCUT') { $short = [regex]::Replace([regex]::Replace($cur, '(?i)\bnot\s+', ''), '\(?⟦#[A-Z]{3}⟧\)?\s*', '') }
        Add-YakuMockLog -Kind 'shorten' -Ids @('1')
        [void]$sb.AppendLine('[[ID:1]] ' + $short)
        [void]$sb.Append('YAKULINGO_END:' + $RequestId)
        return $sb.ToString()
    }
    $ids = New-Object System.Collections.Generic.List[string]
    $itemsSection = $Prompt
    $cut = $Prompt.IndexOf("`nOUTPUT FORMAT")
    if ($cut -lt 0) { $cut = $Prompt.IndexOf("`n出力形式") }
    if ($cut -gt 0) { $itemsSection = $Prompt.Substring(0, $cut) }
    foreach ($m in [regex]::Matches($itemsSection, '(?ms)^\[\[ID:(\d+)\]\]\s*\[[^\]\r\n]*\]\s?(.*?)(?=^\[\[ID:|\z)')) {
        $id = $m.Groups[1].Value
        $src = $m.Groups[2].Value.TrimEnd("`r", "`n", ' ')
        $ids.Add($id)
        if ($Direction -eq 'en_to_ja') {
            $t = $src
            $g = Get-YakuGlossary
            foreach ($k in @($g.Reverse.Keys | Sort-Object Length -Descending)) { if ($k.Length -ge 3) { $t = [regex]::Replace($t, '(?i)(?<![A-Za-z])' + [regex]::Escape($k) + '(?![A-Za-z])', [string]$g.Reverse[$k]) } }
            $t = [regex]::Replace($t, '\((⟦#[A-Z]{3}⟧)\)\s*oku', '▲$1億円')
            $t = [regex]::Replace($t, '(⟦#[A-Z]{3}⟧)\s*oku', '$1億円')
            $t = '（訳）' + $t
        } else {
            $t = ConvertTo-YakuMockEnglish -Text $src
            $t = Invoke-YakuMockReorderTags -Text $t
            if ($t -match '^[a-z]') { $t = $t.Substring(0, 1).ToUpperInvariant() + $t.Substring(1) }
        }
        $key = $src.GetHashCode().ToString()
        if ($src -match 'MOCKDROP' -or ($src -match 'MOCKFLAKY' -and -not $script:YakuMockSeen.ContainsKey($key))) { $t = [regex]::Replace($t, '⟦#[A-Z]{3}⟧', '') }
        if ($src -match 'MOCKTAGBREAK') { $t = [regex]::Replace($t, '⟪/s\d+⟫', '') }
        $script:YakuMockSeen[$key] = $true
        $t = $t.Replace('MOCKDROP', 'MOCKDROP').Replace("`r", '')
        [void]$sb.AppendLine('[[ID:' + $id + ']] ' + $t)
    }
    Add-YakuMockLog -Kind 'translate' -Ids @($ids.ToArray())
    [void]$sb.Append('YAKULINGO_END:' + $RequestId)
    return $sb.ToString()
}

# ---------------------------------------------------------------- 翻訳ターン（モック／実 Copilot・再試行上限）

function New-YakuRequestId { return ('r' + [guid]::NewGuid().ToString('N').Substring(0, 10)) }

function Invoke-YakuTranslatorTurn {
    <#
      1 ターン送受信。実 Copilot は「チャットリセット → 再送 → bridge 再接続」の最大 3 回で打ち切り、
      失敗時は ERR_COPILOT_UNREACHABLE / ERR_COPILOT_SIGNIN_REQUIRED / ERR_COPILOT_LIMIT / ERR_COPILOT_CAPTCHA 等を投げる（無限ループしない）。
    #>
    param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
    $useMock = $false
    if ($null -ne $Shared -and $Shared.ContainsKey('UseMock')) { $useMock = [bool]$Shared.UseMock }
    if ([string]$env:YAKULINGO_USE_MOCK -eq '1') { $useMock = $true }
    if ($useMock) { return (Invoke-YakuMockTranslator -Prompt $Prompt -RequestId $RequestId -Kind $Kind -Direction $Direction) }
    $cfg = if ($null -ne $Shared -and $Shared.ContainsKey('Config')) { $Shared.Config } else { Get-YakuDefaultConfig }
    $timeout = 240
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'responseTimeoutSeconds') {
        $parsedT = 0
        if ([int]::TryParse([string]$cfg.responseTimeoutSeconds, [ref]$parsedT) -and $parsedT -ge 10) { $timeout = $parsedT }
    }
    $incompleteStopSec = 45
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'incompleteStopTimeoutSeconds') {
        $parsedIs = 0
        if ([int]::TryParse([string]$cfg.incompleteStopTimeoutSeconds, [ref]$parsedIs) -and $parsedIs -gt 0) { $incompleteStopSec = $parsedIs }
    }
    $gate = $null
    if ($null -ne $Shared -and $Shared.ContainsKey('CopilotGate')) { $gate = $Shared.CopilotGate }
    while ($gate -and !$gate.Wait(200)) {
        if ($Shared.StopRequested -or ($ShouldCancel -and (& $ShouldCancel))) { throw (ConvertTo-YakuCopilotBridgeError 'cancelled') }
    }
    try {
        $lastErr = $null
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            if ($Shared.StopRequested -or ($ShouldCancel -and (& $ShouldCancel))) { throw (ConvertTo-YakuCopilotBridgeError 'cancelled') }
            if ($Shared.Copilot.sticky) { $Shared.Copilot = @{ state = 'launching'; message = '接続を確認中…' } }
            try {
                $r = Invoke-YakuCopilotTurn -Prompt $Prompt -RequestId $RequestId -TimeoutSeconds $timeout -ShouldCancel $ShouldCancel -Shared $Shared -IncompleteStopSeconds $incompleteStopSec
                if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'ready'; message = '準備完了' } }
                return $r
            } catch {
                $lastErr = $_
                $code = Get-YakuErrorCode $_
                Write-YakuLog ("Copilot turn failed attempt=$attempt code=$code " + $_.Exception.Message) 'WARN'
                $detail = [string]$_.Exception.Data['YakuDetail']
                if ($code -eq 'ERR_JOB_CANCELLED') { throw }
                if ($code -eq 'ERR_COPILOT_SIGNIN_REQUIRED') {
                    if ($Shared) { $Shared.Copilot = @{ state = 'signin_required'; message = 'サインインが必要です' } }
                    throw
                }
                if ($code -in 'ERR_COPILOT_LIMIT','ERR_COPILOT_CAPTCHA','ERR_COPILOT_ERROR' -or $detail -in 'incomplete_output_stopped','truncated') {
                    if ($Shared) { $Shared.Copilot = @{ state = 'error'; message = $_.Exception.Data['YakuMessage']; code = $code; sticky = $true } }
                    throw
                }
                if ($attempt -eq 3) { break }
                if ($attempt -eq 2 -and $detail -in 'cdp_disconnected','host_unavailable' -and
                    $Shared.CopilotPoolSize -lt 2 -and !$Shared.Copilot.signing) {
                    try { Stop-YakuCopilotEdge -Shared $Shared } catch { Write-YakuLog $_.Exception.Message 'WARN' }
                }
            }
        }
        $lastCode = if ($null -ne $lastErr) { Get-YakuErrorCode $lastErr } else { '' }
        if ($lastCode -eq 'ERR_COPILOT_BUSY') {
            $lastMsg = [string]$lastErr.Exception.Data['YakuMessage']
            if ([string]::IsNullOrWhiteSpace($lastMsg)) { $lastMsg = 'Copilot との通信でエラーが発生しました。' }
            if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = $lastMsg; sticky = $true } }
            throw $lastErr
        }
        if ($lastCode -eq 'ERR_COPILOT_UNREACHABLE' -and $null -ne $lastErr -and [string]$lastErr.Exception.Data['YakuDetail'] -in 'timeout','stall_timeout') {
            $failureMessage = [string]$lastErr.Exception.Data['YakuMessage']
            if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = $failureMessage; sticky = $true } }
            throw $lastErr
        }
        if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = '接続エラー'; sticky = $true } }
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot に接続できませんでした。' -Detail ([string]$lastErr.Exception.Message))
    } finally { if ($null -ne $gate) { [void]$gate.Release() } }
}

# ---------------------------------------------------------------- プロンプト構築・応答契約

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
        $ctxParts = @('sheet=' + [string]$it.CtxSheet, 'addr=' + [string]$it.Addr, 'role=' + [string]$it.Role)
        if (-not [string]::IsNullOrWhiteSpace([string]$it.CtxText)) { $ctxParts += ('ctx="' + [string]$it.CtxText + '"') }
        [void]$itemsSb.AppendLine(('[[ID:{0}]] [{1}] {2}' -f $it.Id, ($ctxParts -join ' | '), [string]$it.Masked))
        [void]$allText.AppendLine([string]$it.Masked)
    }
    $itemsBlock = $itemsSb.ToString().TrimEnd()
    if ($Corrections.Count -gt 0) { $itemsBlock = $itemsBlock + "`n`nCORRECTIONS REQUIRED (previous attempt failed):`n" + ($Corrections -join "`n") }
    Assert-YakuNumericMaskClean -Text $itemsBlock -Location 'pass1'
    $gl = New-Object System.Text.StringBuilder
    foreach ($m in (Get-YakuPromptGlossaryMatches -Text $allText.ToString() -Direction $Direction -Limit $GlossaryLimit -UnitMode $UnitMode)) { [void]$gl.AppendLine(('- {0} => {1}' -f $m.Source, $m.Target)) }
    if ($gl.Length -eq 0) { [void]$gl.AppendLine('- (none)') }
    return $tpl.Replace('{{UNIT_RULE}}', (Get-YakuUnitRuleText $UnitMode)).Replace('{{GLOSSARY}}', $gl.ToString().TrimEnd()).Replace('{{ITEMS}}', $itemsBlock).Replace('{{REQUEST_ID}}', $RequestId)
}

# Pass 2 の 1 ペア＝ 1 行契約のための可逆改行トークン（' / ' は原文中のスラッシュと区別できず復元できない）。
$script:YakuAuditNewlineToken = '⏎'

function ConvertTo-YakuAuditLine {
    param([AllowNull()][string]$Text)
    return ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", $script:YakuAuditNewlineToken)
}

function ConvertFrom-YakuAuditLine {
    param([AllowNull()][string]$Text)
    return ([string]$Text).Replace($script:YakuAuditNewlineToken, "`n")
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
    return $tpl.Replace('{{PAIRS}}', $block).Replace('{{REQUEST_ID}}', $RequestId)
}

function New-YakuShortenPrompt {
    # 英→日は日本語の短縮指示（shorten_formal_ja）、日→英は英語の短縮指示（shorten_formal）。
    param([string]$MaskedSource, [string]$MaskedCurrent, [string]$Role, [string]$RequestId, [string]$Direction = 'ja_to_en')
    Assert-YakuNumericMaskClean -Text ($MaskedSource + "`n" + $MaskedCurrent) -Location 'shorten'
    $tplName = if ($Direction -eq 'en_to_ja') { 'shorten_formal_ja' } else { 'shorten_formal' }
    $tpl = Get-YakuPromptTemplate $tplName
    return $tpl.Replace('{{ROLE}}', $Role).Replace('{{SOURCE}}', $MaskedSource).Replace('{{CURRENT}}', $MaskedCurrent).Replace('{{REQUEST_ID}}', $RequestId)
}

function Test-YakuShortenCandidate {
    <#
      短縮案の合否（ファイル S4・テキスト共通）。まず通常訳と同じ決定論的監査（NG 語・未訳・空訳・伏せ字・符号）を通し、
      合格した正規化後の訳文で Test-YakuShortenPreservesLogic（否定・条件・比較が落ちていないか）を判定する。
      戻り値：Ok / Text（NG 自動正規化後）/ Reason
    #>
    param([string]$MaskedSource, [string]$Previous, [AllowNull()][string]$Candidate, [string]$Direction = 'ja_to_en', [string[]]$StyleIds = @())
    $audit = Test-YakuTranslationAudit -MaskedSource $MaskedSource -Translation $Candidate -Direction $Direction -StyleIds $StyleIds
    if (-not $audit.Ok) { return [pscustomobject]@{ Ok = $false; Text = $audit.Text; Reason = ('audit:' + ((@($audit.Issues) | ForEach-Object { $_.Code }) -join ',')) } }
    $chk = Test-YakuShortenPreservesLogic -Previous $Previous -Shortened $audit.Text -MaskedSource $MaskedSource -Direction $Direction
    return [pscustomobject]@{ Ok = [bool]$chk.Ok; Text = $audit.Text; Reason = [string]$chk.Reason }
}

function ConvertFrom-YakuItemResponse {
    # [[ID:n]] <訳文>（複数行可）＋ YAKULINGO_END。戻り値：FramingOk / Items(@{id=text}) / Duplicates
    param([AllowNull()][string]$Text, [string]$RequestId)
    $body = Get-YakuReplyBody -Text $Text -RequestId $RequestId
    $items = @{}; $dups = New-Object System.Collections.Generic.List[string]
    if ($null -eq $body) { return [pscustomobject]@{ FramingOk = $false; Items = $items; Duplicates = @() } }
    $body = [regex]::Replace($body, '(?m)^\s*```[a-z]*\s*$', '')
    foreach ($m in [regex]::Matches($body, '(?ms)^\s*\[\[ID:(\d+)\]\][ \t]?(.*?)(?=^\s*\[\[ID:\d+\]\]|\z)')) {
        $id = $m.Groups[1].Value
        $t = ($m.Groups[2].Value -replace "`r", '').Trim("`n", ' ', "`t")
        if ($items.ContainsKey($id)) { $dups.Add($id) } else { $items[$id] = $t }
    }
    return [pscustomobject]@{ FramingOk = ($items.Count -gt 0); Items = $items; Duplicates = @($dups.ToArray()) }
}

function ConvertFrom-YakuAuditResponse {
    param([AllowNull()][string]$Text, [string]$RequestId)
    $body = Get-YakuReplyBody -Text $Text -RequestId $RequestId
    if ($null -eq $body) { return [pscustomobject]@{ FramingOk = $false; AllOk = $false; Fixes = @{} } }
    $fixes = @{}
    foreach ($m in [regex]::Matches($body, '(?m)^\s*\[\[FIX:(\d+)\]\]\s*type=([a-z]+)\s*\|\|\s*(.*)$')) { $fixes[$m.Groups[1].Value] = [pscustomobject]@{ Type = $m.Groups[2].Value; Text = (ConvertFrom-YakuAuditLine ($m.Groups[3].Value.Trim())) } }
    $allOk = $body -match '(?m)^\s*AUDIT_ALL_OK\s*$'
    return [pscustomobject]@{ FramingOk = ($allOk -or $fixes.Count -gt 0); AllOk = [bool]$allOk; Fixes = $fixes }
}

# ---------------------------------------------------------------- 2 パス翻訳エンジン（ファイル／テキスト共通）

function Split-YakuBatches {
    param([object[]]$Items, [int]$MaxItems = 50, [int]$MaxChars = 2800)
    $batches = New-Object System.Collections.Generic.List[object]
    $cur = New-Object System.Collections.Generic.List[object]; $chars = 0; $sheet = $null
    foreach ($it in $Items) {
        $len = ([string]$it.Masked).Length
        if ($cur.Count -gt 0 -and ($cur.Count -ge $MaxItems -or ($chars + $len) -gt $MaxChars -or ($null -ne $sheet -and [string]$it.GroupKey -ne $sheet -and $cur.Count -ge [Math]::Max(1, [int]($MaxItems / 2))))) {
            $batches.Add($cur.ToArray()); $cur = New-Object System.Collections.Generic.List[object]; $chars = 0
        }
        $cur.Add($it); $chars += $len; $sheet = [string]$it.GroupKey
    }
    if ($cur.Count -gt 0) { $batches.Add($cur.ToArray()) }
    return ,$batches
}

function Invoke-YakuBatchTurn {
    param([object[]]$Items, [scriptblock]$Turn, [string[]]$Corrections = @(), [switch]$SplitInvalidFrame)
    try {
        $parsed = & $Turn $Items $Corrections
        if ($parsed.FramingOk -or !$SplitInvalidFrame -or $Items.Count -le 1) {
            return @{ Items = $Items; Parsed = $parsed }
        }
    } catch {
        if ($_.Exception.Data['YakuDetail'] -notin 'incomplete_output_stopped','truncated') { throw }
        if ($Items.Count -le 1) {
            return @{ Items = $Items; Parsed = (& $Turn $Items $Corrections) }
        }
    }
    # 形式破損の分割は従来どおり一段。途中停止だけは各部分でも件数で判断する。
    $half = [int][Math]::Ceiling($Items.Count / 2)
    foreach ($indices in @(@(0..($half - 1)), @($half..($Items.Count - 1)))) {
        $notes = @()
        if ($Corrections.Count) { $notes = @($Corrections[$indices]) }
        Invoke-YakuBatchTurn -Items $Items[$indices] -Turn $Turn -Corrections $notes
    }
}

function Invoke-YakuPass1Batch {
    <#
      1 バッチの Pass 1 と再試行（設計 5-4-A-3）。
        Attempt 1：フレーミング破損時のみ半分割して 1 回再送
        Attempt 2：不合格項目だけを最大 10 件/回のミニバッチで、失敗理由を添えて再送
        Attempt 3：なお不合格の項目をシートあたり最大 5 件まで単一リトライ
      戻り値：@{ id = @{ Text; Status(ok|kept_source|style_fallback); Issues; Attempts } }
    #>
    param($Shared, [object[]]$Batch, [string]$Direction, [string]$UnitMode, [hashtable]$SingleRetryBudget, [scriptblock]$ShouldCancel = $null)
    $results = @{}
    $byId = @{}; foreach ($it in $Batch) { $byId[[string]$it.Id] = $it }
    $runTurn = {
        param([object[]]$items, [string[]]$corr)
        $rid = New-YakuRequestId
        $prompt = New-YakuTranslatePrompt -Items $items -Direction $Direction -UnitMode $UnitMode -RequestId $rid -Corrections $corr
        $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt $prompt -RequestId $rid -Kind 'translate' -Direction $Direction -ShouldCancel $ShouldCancel
        return (ConvertFrom-YakuItemResponse -Text $raw -RequestId $rid)
    }
    $evaluate = {
        param($parsed, [object[]]$items, [int]$attempt)
        $failed = New-Object System.Collections.Generic.List[object]
        foreach ($it in $items) {
            $id = [string]$it.Id
            if ($parsed.Duplicates -contains $id -or -not $parsed.Items.ContainsKey($id)) { $failed.Add([pscustomobject]@{ Item = $it; Reason = "[[ID:$id]] missing or duplicated item"; Audit = $null }); continue }
            $audit = Test-YakuTranslationAudit -MaskedSource $it.Masked -Translation ([string]$parsed.Items[$id]) -Direction $Direction -StyleIds @($it.StyleIds)
            if ($audit.Ok) { $results[$id] = [pscustomobject]@{ Text = $audit.Text; Status = 'ok'; Issues = @(); Attempts = $attempt } }
            else { $failed.Add([pscustomobject]@{ Item = $it; Reason = ("[[ID:$id]] " + (($audit.Issues | ForEach-Object { $_.Message }) -join '; ')); Audit = $audit; Candidate = [string]$parsed.Items[$id] }) }
        }
        return ,$failed
    }
    # Attempt 1
    $failed = New-Object System.Collections.Generic.List[object]
    foreach ($part in (Invoke-YakuBatchTurn $Batch $runTurn -SplitInvalidFrame)) {
        foreach ($f in (& $evaluate $part.Parsed $part.Items 1)) { $failed.Add($f) }
    }
    # Attempt 2：失敗理由つきミニバッチ（最大 10 件）
    $f2 = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $failed.Count; $i += 10) {
        $chunk = @($failed[$i..([Math]::Min($i + 9, $failed.Count - 1))])
        $parts = Invoke-YakuBatchTurn @($chunk | ForEach-Object { $_.Item }) $runTurn @($chunk | ForEach-Object { $_.Reason })
        foreach ($part in $parts) {
            foreach ($f in (& $evaluate $part.Parsed $part.Items 2)) {
                $prev = $chunk | Where-Object { [string]$_.Item.Id -eq [string]$f.Item.Id } | Select-Object -First 1
                if ($null -eq $f.Audit -and $null -ne $prev.Audit) { $f = $prev }
                $f2.Add($f)
            }
        }
    }
    # Attempt 3：シートあたり最大 5 件の単一リトライ
    $final = New-Object System.Collections.Generic.List[object]
    foreach ($f in $f2) {
        $gk = [string]$f.Item.GroupKey
        if (-not $SingleRetryBudget.ContainsKey($gk)) { $SingleRetryBudget[$gk] = 5 }
        if ([int]$SingleRetryBudget[$gk] -le 0) { $final.Add($f); continue }
        $SingleRetryBudget[$gk] = [int]$SingleRetryBudget[$gk] - 1
        $p = (Invoke-YakuBatchTurn @($f.Item) $runTurn @($f.Reason)).Parsed
        foreach ($x in (& $evaluate $p @($f.Item) 3)) { if ($null -eq $x.Audit -and $null -ne $f.Audit) { $x = $f }; $final.Add($x) }
    }
    # ハード打ち切り：数値・符号・未訳が通らなければ原文維持。タグ崩れだけならタグ除去フォールバック。
    foreach ($f in $final) {
        $id = [string]$f.Item.Id
        if ($null -ne $f.Audit -and (Test-YakuNumericSafetyOnly -Audit $f.Audit)) {
            $plain = [regex]::Replace([string]$f.Audit.Text, '⟪/?s\d+⟫', '')
            $results[$id] = [pscustomobject]@{ Text = $plain; Status = 'style_fallback'; Issues = @($f.Audit.Issues); Attempts = 3 }
        } else {
            $results[$id] = [pscustomobject]@{ Text = $null; Status = 'kept_source'; Issues = @($(if ($f.Audit) { $f.Audit.Issues } else { @([pscustomobject]@{ Code = 'missing'; Message = $f.Reason }) })); Attempts = 3 }
        }
    }
    return $results
}

function Test-YakuNeedsPass2 {
    # 数値・符号を含む／否定・条件・比較語を含む／原文 8 文字以上 → Pass 2 対象。
    param($Item)
    $src = [string]$Item.Masked
    if ($src -match '⟦#') { return $true }
    if (Test-YakuHasNegationTrigger $src) { return $true }
    $plain = [regex]::Replace($src, '⟪/?s\d+⟫|\s', '')
    return ($plain.Length -ge 8)
}

function Invoke-YakuPass2Audit {
    <#
      別ターン（Fresh Chat）完全性監査。最大 60 ペア／3,600 文字ずつ。問題なしは AUDIT_ALL_OK。
      FramingOk=$false のときは半分割して 1 回再試行し、なお失敗したバッチは WARN 記録の上で全項目を要確認（audit_unverified）にする。
      [[FIX:n]] は決定論的監査に合格すれば採用（Pass 3 なし）。不合格なら 1 回だけ再要求し、
      なお不合格なら Pass 1 訳を維持して audit_flagged_manual_check を立てる。
      戻り値：@{ id = @{ Text; AutoFixed; Flagged; FixType; Note } }
    #>
    param($Shared, [object[]]$Pairs, [string]$Direction, [int]$MaxPairs = 60, [int]$MaxChars = 3600, [scriptblock]$ShouldCancel = $null)
    $out = @{}
    $batches = New-Object System.Collections.Generic.List[object]
    $cur = New-Object System.Collections.Generic.List[object]; $chars = 0
    foreach ($p in $Pairs) {
        $len = ([string]$p.Masked).Length + ([string]$p.Translation).Length
        if ($cur.Count -gt 0 -and ($cur.Count -ge $MaxPairs -or ($chars + $len) -gt $MaxChars)) { $batches.Add($cur.ToArray()); $cur = New-Object System.Collections.Generic.List[object]; $chars = 0 }
        $cur.Add($p); $chars += $len
    }
    if ($cur.Count -gt 0) { $batches.Add($cur.ToArray()) }
    $auditTurn = {
        param([object[]]$pairs)
        $rid = New-YakuRequestId
        $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs $pairs -RequestId $rid) -RequestId $rid -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
        return (ConvertFrom-YakuAuditResponse -Text $raw -RequestId $rid)
    }
    $applyFixes = {
        param($parsed, [object[]]$sub)
        $byId = @{}; foreach ($p in $sub) { $byId[[string]$p.Id] = $p }
        foreach ($id in @($parsed.Fixes.Keys)) {
            if (-not $byId.ContainsKey($id)) { continue }
            $p = $byId[$id]
            $fix = $parsed.Fixes[$id]
            $audit = Test-YakuTranslationAudit -MaskedSource $p.Masked -Translation $fix.Text -Direction $Direction -StyleIds @($p.StyleIds)
            if (-not $audit.Ok) {
                $parsed2 = (Invoke-YakuBatchTurn @($p) $auditTurn).Parsed
                if ($parsed2.Fixes.ContainsKey($id)) { $audit = Test-YakuTranslationAudit -MaskedSource $p.Masked -Translation $parsed2.Fixes[$id].Text -Direction $Direction -StyleIds @($p.StyleIds) }
                elseif ($parsed2.AllOk) { continue }
            }
            if ($audit.Ok) { $out[$id] = [pscustomobject]@{ Text = $audit.Text; AutoFixed = $true; Flagged = $false; FixType = $fix.Type } }
            else { $out[$id] = [pscustomobject]@{ Text = $null; AutoFixed = $false; Flagged = $true; FixType = $fix.Type; Note = $fix.Text } }
        }
    }
    $flagUnverified = {
        param([object[]]$sub)
        Write-YakuLog ("Pass 2 audit framing invalid; flagging " + $sub.Count + " item(s) as audit_unverified") 'WARN'
        foreach ($p in $sub) {
            $out[[string]$p.Id] = [pscustomobject]@{ Text = $null; AutoFixed = $false; Flagged = $true; FixType = 'audit_unverified'; Note = '別パス監査の応答形式を確認できなかったため手動確認が必要です' }
        }
    }
    foreach ($b in $batches) {
        foreach ($part in (Invoke-YakuBatchTurn $b $auditTurn -SplitInvalidFrame)) {
            if ($part.Parsed.FramingOk) { & $applyFixes $part.Parsed $part.Items }
            else { & $flagUnverified $part.Items }
        }
    }
    return $out
}
