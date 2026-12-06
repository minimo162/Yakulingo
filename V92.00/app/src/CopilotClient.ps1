# CopilotClient.ps1 — M365 Copilot /home 対応 CDP 制御・タブ管理・応答契約検証・モック翻訳。
# V91.60 の全滅原因（B1〜B5）を設計書 第7章の規則で根絶する。DOM 依存はすべて selectors.json に外出し。

$script:YakuCdpNextId = 1

# ---------------------------------------------------------------- 設定・URL 判定

function Get-YakuSelectors {
    # 優先順：%USERPROFILE%\.yakulingo-ps\config\selectors.override.json → 共有ルート selectors.override.json → 同梱。
    $bundled = Join-Path (Get-YakuAppRoot) 'config\selectors.json'
    $sel = [IO.File]::ReadAllText($bundled) | ConvertFrom-Json
    $candidates = @((Join-Path (Get-YakuSubDir 'config') 'selectors.override.json'))
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_SHARED_ROOT)) {
        try { $candidates += [System.IO.Path]::Combine([string]$env:YAKULINGO_SHARED_ROOT, 'selectors.override.json') } catch {}
    }
    foreach ($p in $candidates) {
        try {
            if (-not [System.IO.File]::Exists($p)) { continue }
            $o = [IO.File]::ReadAllText($p) | ConvertFrom-Json
            foreach ($prop in $o.PSObject.Properties) { $sel | Add-Member -NotePropertyName $prop.Name -NotePropertyValue $prop.Value -Force }
            Write-YakuLog "selectors override loaded: $p"
            break
        } catch { Write-YakuLog "selectors override ignored: $p $($_.Exception.Message)" 'WARN' }
    }
    return $sel
}

function Test-YakuCopilotUrl {
    # 許可ホスト＋許可パス（^/(home|chat)(/.*)?$）。?auth=2 等のクエリは正常として許可する（B1）。
    param([AllowNull()][string]$Url, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Url, [UriKind]::Absolute, [ref]$u)) { return $false }
    if ($u.Scheme -ne 'https') { return $false }
    $hostOk = $false
    foreach ($h in @($Selectors.allowedHosts)) { if ($u.Host -ieq [string]$h) { $hostOk = $true; break } }
    if (-not $hostOk) { return $false }
    return [regex]::IsMatch($u.AbsolutePath, [string]$Selectors.allowedPathRegex, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

function Test-YakuAuthUrl {
    param([AllowNull()][string]$Url, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Url, [UriKind]::Absolute, [ref]$u)) { return $false }
    foreach ($h in @($Selectors.authHosts)) { if ($u.Host -ieq [string]$h -or $u.Host.EndsWith('.' + [string]$h, [StringComparison]::OrdinalIgnoreCase)) { return $true } }
    return $false
}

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

# ---------------------------------------------------------------- Edge 起動・タブ管理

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

function Get-YakuCdpPort {
    param($Config = $null)
    $p = 9433
    $cfg = if ($null -ne $Config) { $Config } else { Get-YakuDefaultConfig }
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'cdpPort') {
        $parsedCfg = 0
        if ([int]::TryParse([string]$cfg.cdpPort, [ref]$parsedCfg) -and $parsedCfg -ge 1024 -and $parsedCfg -le 65535) { $p = $parsedCfg }
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_CDP_PORT)) {
        $parsedEnv = 0
        if ([int]::TryParse([string]$env:YAKULINGO_CDP_PORT, [ref]$parsedEnv) -and $parsedEnv -ge 1024 -and $parsedEnv -le 65535) {
            $p = $parsedEnv
        } else {
            Write-YakuLog ("invalid YAKULINGO_CDP_PORT ignored: " + [string]$env:YAKULINGO_CDP_PORT) 'WARN'
        }
    }
    return $p
}

function Invoke-YakuCdpHttp {
    param([int]$Port, [string]$Path, [string]$Method = 'GET', [int]$TimeoutMs = 3000)
    $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$Port$Path")
    $req.Method = $Method
    $req.Timeout = $TimeoutMs
    $req.Proxy = $null
    $resp = $req.GetResponse()
    try { $sr = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8); return $sr.ReadToEnd() } finally { $resp.Close() }
}

function Test-YakuCdpAlive {
    param([int]$Port = (Get-YakuCdpPort))
    try { $null = Invoke-YakuCdpHttp -Port $Port -Path '/json/version' -TimeoutMs 1500; return $true } catch { return $false }
}

function Get-YakuEdgeProfileDir {
    # Copilot 用 Edge のプロファイル。データフォルダ（既定 %USERPROFILE%\.yakulingo-ps、テストは YAKULINGO_DATA_DIR）配下に統一。
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_EDGE_PROFILE)) { return [string]$env:YAKULINGO_EDGE_PROFILE }
    return (Join-Path (Get-YakuDataDir) 'edge-profile')
}

function Test-YakuEdgeCommandLineMatchesProfile {
    param([AllowNull()][string]$CommandLine, [string]$ProfileDir, [int]$Port = 0)
    if ([string]::IsNullOrWhiteSpace($CommandLine) -or [string]::IsNullOrWhiteSpace($ProfileDir)) { return $false }
    $normCmd = $CommandLine.Replace('/', '\')
    $normProf = $ProfileDir.Replace('/', '\').TrimEnd('\')
    try { $normProf = [IO.Path]::GetFullPath($ProfileDir).Replace('/', '\').TrimEnd('\') } catch {}
    if ([string]::IsNullOrWhiteSpace($normProf)) { return $false }
    if ($normCmd.IndexOf($normProf, [StringComparison]::OrdinalIgnoreCase) -lt 0) { return $false }
    if ($Port -gt 0) {
        return [regex]::IsMatch($normCmd, ('--remote-debugging-port=' + $Port + '(?:\s|$|")'), [Text.RegularExpressions.RegexOptions]::IgnoreCase)
    }
    return ($normCmd.IndexOf('--remote-debugging-port', [StringComparison]::OrdinalIgnoreCase) -ge 0)
}

function Start-YakuCopilotEdge {
    # Copilot 用 Edge（edge-profile：V91.60 のログイン済みプロファイルを継承）を最小化で起動する。
    param([int]$Port = (Get-YakuCdpPort), [switch]$Show, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    if (Test-YakuCdpAlive -Port $Port) { if ($Show) { Show-YakuCopilotEdgeWindow -Port $Port }; return $true }
    $profile = Get-YakuEdgeProfileDir
    $edgeArgs = @(
        "--remote-debugging-port=$Port", '--remote-debugging-address=127.0.0.1', "--user-data-dir=`"$profile`"", '--no-first-run',
        '--no-default-browser-check', '--disable-sync',
        '--disable-background-timer-throttling', '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding',
        '--disable-features=CalculateNativeWinOcclusion,msEdgeTranslate', [string]$Selectors.entryUrl
    )
    $style = if ($Show) { 'Normal' } else { 'Minimized' }
    Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList $edgeArgs -WindowStyle $style | Out-Null
    $dl = New-YakuDeadline -Seconds 20
    while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
        if (Test-YakuCdpAlive -Port $Port) { return $true }
        Start-Sleep -Milliseconds 300
    }
    return $false
}

function Show-YakuCopilotEdgeWindow {
    param([int]$Port = (Get-YakuCdpPort))
    try {
        $profile = Get-YakuEdgeProfileDir
        $pids = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop | Where-Object { Test-YakuEdgeCommandLineMatchesProfile -CommandLine ([string]$_.CommandLine) -ProfileDir $profile -Port $Port } | ForEach-Object { [int]$_.ProcessId })
        if ($pids.Count -gt 0) {
            $h = Find-YakuWindowByProcessIds -ProcessIds $pids
            if ($h -ne [IntPtr]::Zero) { return (Show-YakuWindow -Hwnd $h) }
        }
    } catch {}
    # Win32 で見つからない場合は CDP Browser.setWindowBounds にフォールバックする。
    try {
        $ver = Invoke-YakuCdpHttp -Port $Port -Path '/json/version' -TimeoutMs 1500 | ConvertFrom-Json
        $t = Select-YakuCopilotTarget -Port $Port -NoCreate
        if ($null -ne $t -and -not [string]::IsNullOrWhiteSpace([string]$t.id) -and -not [string]::IsNullOrWhiteSpace([string]$ver.webSocketDebuggerUrl)) {
            $ws = Connect-YakuWebSocket -Url ([string]$ver.webSocketDebuggerUrl) -TimeoutSeconds 5
            try {
                $win = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Browser.getWindowForTarget' -Params @{ targetId = [string]$t.id } -TimeoutSeconds 5
                if ($null -ne $win -and $null -ne $win.result -and $null -ne $win.result.windowId) {
                    $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Browser.setWindowBounds' -Params @{ windowId = [int]$win.result.windowId; bounds = @{ windowState = 'normal' } } -TimeoutSeconds 5
                    return $true
                }
            } finally { try { $ws.Dispose() } catch {} }
        }
    } catch {}
    return $false
}

function Stop-YakuCopilotEdge {
    param([int]$Port = (Get-YakuCdpPort), [int]$WaitSeconds = 5)
    try {
        $ver = Invoke-YakuCdpHttp -Port $Port -Path '/json/version' | ConvertFrom-Json
        $ws = Connect-YakuWebSocket -Url ([string]$ver.webSocketDebuggerUrl)
        try { $null = Send-YakuCdpRequest -WebSocket $ws -Method 'Browser.close' } finally { try { $ws.Dispose() } catch {} }
    } catch {}
    $dl = New-YakuDeadline -Seconds ([Math]::Max(1, $WaitSeconds))
    while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
        if (-not (Test-YakuCdpAlive -Port $Port)) { return }
        Start-Sleep -Milliseconds 200
    }
    # 期限内に終了しなかった場合のみ、自プロファイル＋当該ポートに厳密一致する msedge.exe を停止する。
    try {
        $profile = Get-YakuEdgeProfileDir
        $pids = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop | Where-Object { Test-YakuEdgeCommandLineMatchesProfile -CommandLine ([string]$_.CommandLine) -ProfileDir $profile -Port $Port } | ForEach-Object { [int]$_.ProcessId })
        foreach ($procId in $pids) { try { Stop-Process -Id $procId -Force -ErrorAction SilentlyContinue } catch {} }
    } catch {}
}

function Get-YakuCdpTargets {
    param([int]$Port = (Get-YakuCdpPort))
    $raw = Invoke-YakuCdpHttp -Port $Port -Path '/json/list'
    # Windows PowerShell 5.1 の ConvertFrom-Json は JSON 配列を 1 個のオブジェクトとして返すため、明示的に展開する。
    $parsed = $raw | ConvertFrom-Json
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($t in $parsed) { $list.Add($t) }
    return $list.ToArray()
}

function Select-YakuCopilotTarget {
    <#
      B2：type=page かつ許可ホストの既存タブを 1 枚だけ再利用し、余剰の同一オリジンタブは閉じる。
      再利用判定と掃除判定は同じ Test-YakuCopilotTargetCandidate を使う。/json/new の連発はしない。
    #>
    param([int]$Port = (Get-YakuCdpPort), $Selectors = $null, [switch]$NoCreate)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $targets = Get-YakuCdpTargets -Port $Port
    $candidates = @($targets | Where-Object { Test-YakuCopilotTargetCandidate -Target $_ -Selectors $Selectors })
    if ($NoCreate) {
        # 状態確認専用：通常ページが 1 枚でもあればタブを作らず・閉じず、Copilot タブ → サインイン画面 →
        # その他の通常ページ（外部 IdP/MFA）の順に既存タブを返す。通常ページが 0 枚のときだけ下の作成処理へ進む。
        if ($candidates.Count -gt 0) { return $candidates[0] }
        $pages = @($targets | Where-Object { Test-YakuUserPageTarget -Target $_ })
        $auth = @($pages | Where-Object { Test-YakuAuthUrl -Url ([string]$_.url) -Selectors $Selectors })
        if ($auth.Count -gt 0) { return $auth[0] }
        if ($pages.Count -gt 0) { return $pages[0] }
    }
    if ($candidates.Count -gt 0) {
        $keep = $candidates[0]
        foreach ($extra in @($candidates | Select-Object -Skip 1)) {
            try { $null = Invoke-YakuCdpHttp -Port $Port -Path ('/json/close/' + [string]$extra.id) } catch {}
        }
        return $keep
    }
    # 既存タブが無い：サインイン画面のタブがあればそれを使う。なければ 1 枚だけ作る。
    $auth = @($targets | Where-Object { [string]$_.type -eq 'page' -and (Test-YakuAuthUrl -Url ([string]$_.url) -Selectors $Selectors) })
    if ($auth.Count -gt 0) { return $auth[0] }
    $entryUrl = [string]$Selectors.entryUrl
    $uriPath = [Uri]::EscapeUriString($entryUrl)
    $created = $null
    try { $created = Invoke-YakuCdpHttp -Port $Port -Path "/json/new?$uriPath" -Method 'PUT' | ConvertFrom-Json } catch {
        try { $created = Invoke-YakuCdpHttp -Port $Port -Path "/json/new?$uriPath" | ConvertFrom-Json } catch {
            try { $created = Invoke-YakuCdpHttp -Port $Port -Path '/json/new?about:blank' -Method 'PUT' | ConvertFrom-Json } catch {
                $created = Invoke-YakuCdpHttp -Port $Port -Path '/json/new?about:blank' | ConvertFrom-Json
            }
        }
    }
    if ($null -ne $created -and ([string]$created.url -eq '' -or [string]$created.url -eq 'about:blank') -and [string]$created.webSocketDebuggerUrl -match '^ws://(127\.0\.0\.1|localhost):') {
        try { $null = Invoke-YakuCdpNavigate -WsUrl ([string]$created.webSocketDebuggerUrl) -Url $entryUrl -TimeoutSeconds 15 } catch {}
    }
    return $created
}

function Test-YakuUserPageTarget {
    # type=page かつ Edge 内部ページ（edge:// ・ devtools:// ・ chrome:// ・ 拡張機能）以外。
    param($Target)
    if ([string]$Target.type -ne 'page') { return $false }
    $u = [string]$Target.url
    return -not ($u -match '^(?i)(edge|devtools|chrome|chrome-extension|extension):')
}

function Test-YakuCopilotTargetCandidate {
    param($Target, $Selectors)
    if ([string]$Target.type -ne 'page') { return $false }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Target.url, [UriKind]::Absolute, [ref]$u)) { return $false }
    foreach ($h in @($Selectors.allowedHosts)) { if ($u.Host -ieq [string]$h) { return $true } }
    return $false
}

# ---------------------------------------------------------------- CDP WebSocket

function Connect-YakuWebSocket {
    param([Parameter(Mandatory=$true)][string]$Url, [int]$TimeoutSeconds = 15)
    $ws = New-Object System.Net.WebSockets.ClientWebSocket
    try { $ws.Options.Proxy = $null } catch {}
    $cts = New-Object System.Threading.CancellationTokenSource
    $cts.CancelAfter([TimeSpan]::FromSeconds($TimeoutSeconds))
    try { $null = $ws.ConnectAsync([Uri]$Url, $cts.Token).GetAwaiter().GetResult() }
    catch { try { $ws.Dispose() } catch {}; throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Edge に接続できません。' -Detail $_.Exception.Message) }
    finally { $cts.Dispose() }
    return $ws
}

function Get-YakuWsRecvState {
    param($WebSocket)
    if (-not ($WebSocket.PSObject.Properties.Name -contains '_yakuRecv') -or $null -eq $WebSocket._yakuRecv) {
        $st = @{
            Pending = $null
            Buf     = (New-Object byte[] 65536)
            Acc     = (New-Object IO.MemoryStream)
        }
        $WebSocket | Add-Member -NotePropertyName '_yakuRecv' -NotePropertyValue $st -Force
    }
    return $WebSocket._yakuRecv
}

function Receive-YakuWsMessage {
    # PS 5.1 (.NET Framework) の ClientWebSocket は ReceiveAsync の CancellationToken を取り消すと
    # ソケット自体が Aborted になり再利用できなくなる（X92-01）。
    # そのため CancellationToken.None で 1 本の ReceiveAsync Task を保留し、Task.Wait(ms) で周回をまたいで待つ。
    param($WebSocket, [int]$TimeoutMs = 3000, [int]$TimeoutSeconds = 0)
    if ($TimeoutSeconds -gt 0) { $TimeoutMs = $TimeoutSeconds * 1000 }
    $st = Get-YakuWsRecvState -WebSocket $WebSocket
    $deadline = [DateTime]::UtcNow.AddMilliseconds([Math]::Max(1, $TimeoutMs))
    while ($true) {
        if ($null -eq $st.Pending) {
            if ($WebSocket.State -ne [System.Net.WebSockets.WebSocketState]::Open -and $WebSocket.State -ne [System.Net.WebSockets.WebSocketState]::CloseSent) {
                throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が切断されました。' -Detail ("WebSocket state=" + [string]$WebSocket.State))
            }
            $seg = New-Object 'System.ArraySegment[byte]' (,$st.Buf)
            $st.Pending = $WebSocket.ReceiveAsync($seg, [System.Threading.CancellationToken]::None)
        }
        $left = [int][Math]::Max(0, [Math]::Ceiling(($deadline - [DateTime]::UtcNow).TotalMilliseconds))
        $done = $false
        try {
            $done = $st.Pending.Wait($left)
        } catch {
            $st.Pending = $null
            $st.Acc.SetLength(0)
            $baseMsg = $_.Exception.GetBaseException().Message
            throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が切断されました。' -Detail $baseMsg)
        }
        if (-not $done) { return $null }
        $res = $null
        try {
            $res = $st.Pending.GetAwaiter().GetResult()
        } catch {
            $st.Pending = $null
            $st.Acc.SetLength(0)
            $baseMsg = $_.Exception.GetBaseException().Message
            throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が切断されました。' -Detail $baseMsg)
        }
        $st.Pending = $null
        if ($res.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) {
            $st.Acc.SetLength(0)
            throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が閉じられました。')
        }
        if ($res.Count -gt 0) { $st.Acc.Write($st.Buf, 0, $res.Count) }
        if ($res.EndOfMessage) {
            $text = [Text.Encoding]::UTF8.GetString($st.Acc.GetBuffer(), 0, [int]$st.Acc.Length)
            $st.Acc.SetLength(0)
            return $text
        }
    }
}

function Send-YakuCdpRequest {
    param($WebSocket, [string]$Method, [hashtable]$Params = @{})
    if ($WebSocket.State -ne [System.Net.WebSockets.WebSocketState]::Open) {
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が使えない状態です。' -Detail ("Send $Method state=" + [string]$WebSocket.State))
    }
    $id = $script:YakuCdpNextId; $script:YakuCdpNextId++
    $payload = @{ id = $id; method = $Method; params = $Params } | ConvertTo-Json -Depth 30 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
    $seg = New-Object 'System.ArraySegment[byte]' (,$bytes)
    try {
        $t = $WebSocket.SendAsync($seg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, [System.Threading.CancellationToken]::None)
        if (-not $t.Wait(15000)) {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 送信がタイムアウトしました。' -Detail "CDP send timeout: $Method")
        }
        $null = $t.GetAwaiter().GetResult()
    } catch {
        if (-not [string]::IsNullOrEmpty((Get-YakuErrorCode $_))) { throw }
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 送信に失敗しました。' -Detail ($Method + ': ' + $_.Exception.GetBaseException().Message))
    }
    return $id
}

function Invoke-YakuCdpOnSocket {
    param($WebSocket, [string]$Method, [hashtable]$Params = @{}, [int]$TimeoutSeconds = 30, [scriptblock]$OnEvent = $null, [scriptblock]$ShouldCancel = $null)
    $id = Send-YakuCdpRequest -WebSocket $WebSocket -Method $Method -Params $Params
    $dl = New-YakuDeadline -Seconds $TimeoutSeconds
    while (-not (Test-YakuDeadlineExpired -Deadline $dl -ExpectedTickSeconds 1.0)) {
        if ($ShouldCancel -and (& $ShouldCancel)) {
            throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。')
        }
        $remMs = [int][Math]::Ceiling(([DateTime]$dl.DeadlineUtc - [DateTime]::UtcNow).TotalMilliseconds)
        if ($remMs -le 0) { break }
        $msg = Receive-YakuWsMessage -WebSocket $WebSocket -TimeoutMs ([Math]::Min(1000, $remMs))
        if ($null -eq $msg) { continue }
        $obj = $null
        try { $obj = $msg | ConvertFrom-Json } catch { continue }
        if ($obj.PSObject.Properties.Name -contains 'id' -and [int]$obj.id -eq $id) { return $obj }
        if ($null -ne $OnEvent -and $obj.PSObject.Properties.Name -contains 'method') { & $OnEvent $obj }
        elseif (($obj.PSObject.Properties.Name -contains 'method') -and [string]$obj.method -eq 'Page.javascriptDialogOpening') {
            $null = Send-YakuCdpRequest -WebSocket $WebSocket -Method 'Page.handleJavaScriptDialog' -Params @{ accept = $true }
        }
    }
    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答がありません。' -Detail "CDP timeout: $Method")
}

function Invoke-YakuCdp {
    param([string]$WsUrl, [string]$Method, [hashtable]$Params = @{}, [int]$TimeoutSeconds = 30)
    $ws = Connect-YakuWebSocket -Url $WsUrl
    try {
        return (Invoke-YakuCdpOnSocket -WebSocket $ws -Method $Method -Params $Params -TimeoutSeconds $TimeoutSeconds)
    } finally { try { $ws.Dispose() } catch {} }
}

function Invoke-YakuCdpNavigate {
    # 単一 WebSocket 上で Page.enable → Page.navigate → Page.javascriptDialogOpening 自動承認を行う。
    # beforeunload ダイアログで Page.navigate がフリーズする既知問題を回避する（Page.enable が返らない場合のみ再接続フォールバック）。
    param([string]$WsUrl, [string]$Url, [int]$TimeoutSeconds = 30, [int]$EnableTimeoutSeconds = 5)
    $ws = Connect-YakuWebSocket -Url $WsUrl
    try {
        $sock = $ws
        $onDialog = {
            param($evt)
            if ([string]$evt.method -eq 'Page.javascriptDialogOpening') {
                Write-YakuLog ("Page.navigate dialog auto-accepted type=" + [string]$evt.params.type) 'WARN'
                $null = Send-YakuCdpRequest -WebSocket $sock -Method 'Page.handleJavaScriptDialog' -Params @{ accept = $true }
            }
        }
        $enOk = $false
        try {
            $enResp = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Page.enable' -TimeoutSeconds $EnableTimeoutSeconds -OnEvent $onDialog
            $enOk = ($null -ne $enResp -and -not $enResp.error)
        } catch { $enOk = $false }
        if (-not $enOk) {
            Write-YakuLog 'Page.enable did not respond; falling back to plain Page.navigate' 'WARN'
            try { $ws.Dispose() } catch {}
            $ws = $null
            return (Invoke-YakuCdp -WsUrl $WsUrl -Method 'Page.navigate' -Params @{ url = $Url } -TimeoutSeconds $TimeoutSeconds)
        }
        return (Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Page.navigate' -Params @{ url = $Url } -TimeoutSeconds $TimeoutSeconds -OnEvent $onDialog)
    } finally { if ($null -ne $ws) { try { $ws.Dispose() } catch {} } }
}

function Invoke-YakuCdpEvalOnSocket {
    param($WebSocket, [string]$Expression, [int]$TimeoutSeconds = 30)
    $resp = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Runtime.evaluate' -Params @{ expression = $Expression; awaitPromise = $true; returnByValue = $true; userGesture = $true } -TimeoutSeconds $TimeoutSeconds
    if ($resp.error) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面を操作できません。' -Detail ($resp.error | ConvertTo-Json -Compress)) }
    if ($resp.result.exceptionDetails) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面の操作に失敗しました。' -Detail ($resp.result.exceptionDetails | ConvertTo-Json -Compress -Depth 6)) }
    return $resp.result.result.value
}

function Invoke-YakuCdpEval {
    param([string]$WsUrl, [string]$Expression, [int]$TimeoutSeconds = 30)
    $resp = Invoke-YakuCdp -WsUrl $WsUrl -Method 'Runtime.evaluate' -Params @{ expression = $Expression; awaitPromise = $true; returnByValue = $true; userGesture = $true } -TimeoutSeconds $TimeoutSeconds
    if ($resp.error) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面を操作できません。' -Detail ($resp.error | ConvertTo-Json -Compress)) }
    if ($resp.result.exceptionDetails) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面の操作に失敗しました。' -Detail ($resp.result.exceptionDetails | ConvertTo-Json -Compress -Depth 6)) }
    return $resp.result.result.value
}

# ---------------------------------------------------------------- DOM ライブラリ（selectors.json 駆動）

function Get-YakuShortHash {
    param([AllowNull()][string]$Text)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $h = $sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$Text))
        return (($h[0..7] | ForEach-Object { $_.ToString('x2') }) -join '')
    } finally { $sha.Dispose() }
}

function Get-YakuCopilotDomLibrary {
    param($Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $json = $Selectors | ConvertTo-Json -Depth 6 -Compress
    $js = @'
(function(S){
  if (window.__yakuDom && window.__yakuDom.v === S.__v) return window.__yakuDom;
  var WS_RE=/[\s\u00A0\u200B-\u200F\u2060\uFEFF]+/g;
  var PROTO_RE=/\[\[ID:\d+\]\]|\[\[FIX:\d+\]\]|AUDIT_ALL_OK|YAKULINGO_END:/i;
  var DEF={
    assistantBodySelectors:["[data-testid='markdown-reply']",".fai-CopilotMessage__content","[data-testid='copilot-message-reply']","[data-testid='chatOutput']"],
    assistantExcludeSelectors:["[id*='activity-panel']","[data-testid*='chain-of-thought']","[data-testid*='reasoning']","[role='toolbar']"],
    sendButtonPrimarySelectors:["button.fai-SendButton","button[data-testid*='send' i]","button[type='submit']"],
    generatingSelectors:["[aria-busy='true']","[data-state='streaming']","[data-testid='loading-message']",".fai-SendButton__stopBackground"],
    progressPanelSelectors:["[id*='activity-panel']","[data-testid*='chain-of-thought']","[data-testid*='reasoning']"],
    limitNoticeRegex:"上限に達し(?!そう|かけ)|制限に達し(?!そう|かけ)|上限に到達し(?!そう)|上限を超え(?!そう)|制限を超え(?!そう)|(?<!almost |nearly |close to |approaching )reached (your|the) (daily |weekly |monthly |usage |message |chat |conversation )?(limit|cap)|(limit|cap|quota) (has been |was )?(reached|exceeded)|exceeded (your|the) (daily |weekly |monthly |usage |message )?(limit|quota|cap)|too many requests",
    busyNoticeRegex:"混み合って|混雑して|一時的に利用できません|high demand|at capacity|service (is )?busy|try again later|temporarily unavailable",
    errorNoticeRegex:"問題が発生しました|エラーが発生しました|応答できません|回答を生成できません|Something went wrong|I can't respond|couldn't generate|unable to respond|an error occurred",
    captchaNoticeRegex:"ロボットではない|人間であることを確認|セキュリティ確認|セキュリティチェック|チャレンジを完了|verify you are human|human verification|security check|complete the (security )?challenge|captcha|turnstile|arkose"
  };
  var cfg=function(k){return (S&&S[k]!==undefined&&S[k]!==null)?S[k]:DEF[k];};
  var parentAcross=function(el){
    if(!el)return null;
    if(el.parentElement)return el.parentElement;
    var rn=el.getRootNode?el.getRootNode():null;
    return (rn&&rn.host)?rn.host:null;
  };
  var closestAcross=function(el,sel){
    if(!el||!sel)return null;
    var cur=el;
    while(cur){
      if(cur.nodeType===1){try{if(cur.matches(sel))return cur;}catch(_){}}
      cur=parentAcross(cur);
    }
    return null;
  };
  var containsAcross=function(anc,node){
    if(!anc||!node)return false;
    try{if(anc.contains&&anc.contains(node))return true;}catch(_){}
    var cur=node;
    while(cur){if(cur===anc)return true;cur=parentAcross(cur);}
    return false;
  };
  var deepActive=function(doc){
    var ae=doc?doc.activeElement:null,guard=0;
    while(ae&&ae.shadowRoot&&ae.shadowRoot.activeElement&&guard<10){
      ae=ae.shadowRoot.activeElement;guard++;
    }
    return ae;
  };
  var hitPointIn=function(el,cx,cy){
    if(!el||el.ownerDocument!==document||!(cx>0)||!(cy>0))return false;
    try{
      var h=document.elementFromPoint(cx,cy),guard=0;
      while(h&&h.shadowRoot&&typeof h.shadowRoot.elementFromPoint==='function'&&guard<10){
        var ih=h.shadowRoot.elementFromPoint(cx,cy);
        if(!ih||ih===h)break;
        h=ih;guard++;
      }
      return !!(h&&(h===el||containsAcross(el,h)));
    }catch(_){return false;}
  };
  var vis=function(e,mode){
    if(!e||!e.isConnected)return false;
    var checkOpacity=(mode==='opacity'||mode===true);
    var d=e.ownerDocument,w=d&&d.defaultView;if(!w)return false;
    if(typeof e.checkVisibility==='function'){
      try{if(!e.checkVisibility({checkOpacity:checkOpacity,checkVisibilityCSS:true}))return false;}catch(_){}
    }
    var cur=e;
    while(cur){
      if(cur.nodeType===1){
        if(cur.hasAttribute('hidden')||cur.getAttribute('aria-hidden')==='true'||cur.hasAttribute('inert'))return false;
        var cw=(cur.ownerDocument&&cur.ownerDocument.defaultView)||w;
        var cs=cw.getComputedStyle(cur);
        if(!cs||cs.display==='none'||cs.visibility==='hidden'||cs.visibility==='collapse')return false;
        if(checkOpacity&&parseFloat(cs.opacity)===0)return false;
      }
      cur=parentAcross(cur);
    }
    var r=e.getBoundingClientRect();
    if(r.width>0&&r.height>0)return true;
    if(d.visibilityState==='hidden'||w.innerWidth===0||w.innerHeight===0){
      if(checkOpacity){
        var ecs=w.getComputedStyle(e);
        if(ecs&&ecs.overflow==='hidden'&&ecs.width==='0px'&&ecs.height==='0px')return false;
      }
      return true;
    }
    return false;
  };
  var _rootsCache=null,_rootsTs=0;
  var resetRoots=function(){_rootsCache=null;_rootsTs=0;};
  var roots=function(){
    var now=Date.now();
    if(_rootsCache&&(now-_rootsTs)<150)return _rootsCache;
    var out=[];
    var seen=typeof Set==='function'?new Set():null;
    var add=function(r){
      if(!r)return false;
      if(seen){if(seen.has(r))return false;seen.add(r);}
      else{if(out.indexOf(r)>=0)return false;}
      out.push(r);return true;
    };
    add(document);
    var MAX_NODES=25000,scanned=0;
    for(var i=0;i<out.length&&scanned<MAX_NODES;i++){
      var root=out[i],nodes;
      try{nodes=root.querySelectorAll('*');}catch(e){continue;}
      for(var j=0;j<nodes.length&&scanned<MAX_NODES;j++){
        scanned++;
        var el=nodes[j];
        if(el.shadowRoot){add(el.shadowRoot);}
        if(el.tagName==='IFRAME'){try{if(el.contentDocument)add(el.contentDocument);}catch(e){}}
      }
    }
    _rootsCache=out;_rootsTs=Date.now();
    return out;
  };
  var all=function(sel){
    var out=[],rs=roots();
    for(var i=0;i<rs.length;i++){
      try{
        var nl=rs[i].querySelectorAll(sel);
        for(var j=0;j<nl.length;j++){if(out.indexOf(nl[j])<0)out.push(nl[j]);}
      }catch(e){}
    }
    return out;
  };
  var first=function(sels){for(var i=0;i<sels.length;i++){var c=all(sels[i]);for(var j=0;j<c.length;j++){if(vis(c[j]))return c[j];}}return null;};
  var labelsOf=function(el){var a=[(el.getAttribute('aria-label')||''),(el.getAttribute('title')||''),(el.innerText||el.textContent||'')];return a.map(function(x){return String(x).replace(/\s+/g,' ').trim();});};
  var exact=function(el,list){var ls=labelsOf(el);for(var i=0;i<ls.length;i++){if(!ls[i])continue;for(var j=0;j<list.length;j++){if(ls[i].toLowerCase()===String(list[j]).toLowerCase())return ls[i];}}return null;};
  var excluded=function(el,re){if(!re)return false;var r=new RegExp(re,'i');var ls=labelsOf(el);for(var i=0;i<ls.length;i++){if(r.test(ls[i]))return true;}return false;};
  var enabled=function(el){return !el.disabled&&el.getAttribute('aria-disabled')!=='true';};
  var clickables=function(){return all('button,a,[role="button"],[role="menuitem"]').filter(function(e){return vis(e);});};
  var composer=function(){return first(S.composerSelectors||[]);};
  var compText=function(c){if(!c)return '';var v=(c.value!==undefined&&c.tagName==='TEXTAREA')?c.value:(c.innerText||c.textContent||'');return String(v);};
  var isUserNode=function(el){
    if(!el||el.nodeType!==1)return false;
    var uSels=(S.userMessageSelectors||[]).concat(["[data-content='user-message']","[data-message-author-role='user']"]);
    for(var i=0;i<uSels.length;i++){
      try{if(el.matches(uSels[i])||closestAcross(el,uSels[i]))return true;}catch(_){}
    }
    return false;
  };
  var collectNodes=function(sels,excludeUser){
    var rs=roots(),items=[],seen=[];
    for(var rIdx=0;rIdx<rs.length;rIdx++){
      for(var si=0;si<sels.length;si++){
        var nl;
        try{nl=rs[rIdx].querySelectorAll(sels[si]);}catch(_){continue;}
        for(var j=0;j<nl.length;j++){
          var el=nl[j];
          if(seen.indexOf(el)>=0)continue;
          if(excludeUser&&isUserNode(el))continue;
          seen.push(el);
          items.push({el:el,rootIdx:rIdx});
        }
      }
    }
    var outer=items.filter(function(it){
      for(var k=0;k<items.length;k++){
        if(items[k].el!==it.el&&containsAcross(items[k].el,it.el))return false;
      }
      return true;
    });
    outer.sort(function(a,b){
      if(a.rootIdx!==b.rootIdx)return a.rootIdx-b.rootIdx;
      try{
        var pos=a.el.compareDocumentPosition(b.el);
        if(pos&Node.DOCUMENT_POSITION_FOLLOWING)return -1;
        if(pos&Node.DOCUMENT_POSITION_PRECEDING)return 1;
      }catch(_){}
      return 0;
    });
    return outer.map(function(x){return x.el;});
  };
  var extractNodeText=function(node,exclSel){
    if(!node)return '';
    var hasExcl=false;
    if(exclSel){try{hasExcl=!!node.querySelector(exclSel);}catch(_){}}
    if(!hasExcl){
      var rendered=String(node.innerText||'');
      if(rendered.replace(WS_RE,'').length>0)return rendered;
      return String(node.textContent||'');
    }
    var cl=node.cloneNode(true);
    try{
      var rm=cl.querySelectorAll(exclSel);
      for(var i=0;i<rm.length;i++){if(rm[i].parentNode)rm[i].parentNode.removeChild(rm[i]);}
    }catch(_){}
    var doc=node.ownerDocument||document;
    var brs=cl.querySelectorAll('br');
    for(var bi=0;bi<brs.length;bi++){if(brs[bi].parentNode)brs[bi].parentNode.replaceChild(doc.createTextNode('\n'),brs[bi]);}
    var blks=cl.querySelectorAll('p,div,li,tr,pre,blockquote,h1,h2,h3,h4,h5,h6');
    for(var ki=0;ki<blks.length;ki++){
      var bk=blks[ki];
      if(bk.parentNode)bk.parentNode.insertBefore(doc.createTextNode('\n'),bk.nextSibling);
    }
    return String(cl.textContent||'').replace(/\r\n/g,'\n').replace(/\r/g,'\n').replace(/^\n+|\n+$/g,'');
  };
  var turnStats=function(){
    var a=collectNodes(S.assistantMessageSelectors||[],true);
    var u=collectNodes(S.userMessageSelectors||[],false);
    return {a:a,u:u,total:a.length+u.length};
  };
  var stopBtn=function(){var bs=clickables();for(var i=0;i<bs.length;i++){if(exact(bs[i],S.stopGeneratingLabels||[]))return bs[i];}return null;};
  var isGenerating=function(aNodes,knownStop){
    if(knownStop===true)return true;
    if(knownStop===undefined&&stopBtn())return true;
    var gs=cfg('generatingSelectors')||[];
    var lastA=(aNodes&&aNodes.length)?aNodes[aNodes.length-1]:null;
    for(var i=0;i<gs.length;i++){
      var gsel=String(gs[i]||'');
      var isStopBg=/stopBackground/i.test(gsel);
      var isAriaBusy=/aria-busy/i.test(gsel);
      var nl=all(gsel);
      for(var j=0;j<nl.length;j++){
        var el=nl[j];
        if(!vis(el,'opacity'))continue;
        if(isStopBg){
          var btn=closestAcross(el,'button,[role="button"]');
          if(!btn||!exact(btn,S.stopGeneratingLabels||[]))continue;
          return true;
        }
        if(isAriaBusy){
          if(!lastA)continue;
          if(el===document.body||el===document.documentElement)continue;
          if(el===lastA||containsAcross(lastA,el)||containsAcross(el,lastA))return true;
          continue;
        }
        return true;
      }
    }
    return false;
  };
  var hasProgress=function(aNodes){
    var ps=cfg('progressPanelSelectors')||[];
    for(var i=0;i<ps.length;i++){var nl=all(ps[i]);for(var j=0;j<nl.length;j++){if(vis(nl[j]))return true;}}
    var progRx=/コーディングと実行|(?:\d+\s*(?:s|秒))\s*間の推論|推論中|Thinking|Reasoning|Working on it|Analyzing/i;
    var checkEls=all('[role="status"],[role="progressbar"],[id*="activity"],[data-testid*="progress"]');
    if(aNodes&&aNodes.length)checkEls.push(aNodes[aNodes.length-1]);
    for(var k=0;k<checkEls.length;k++){
      var el=checkEls[k];if(!vis(el))continue;
      var tx=String(el.innerText||el.textContent||'').slice(0,400);
      if(progRx.test(tx))return true;
    }
    return false;
  };
  var tempChatState=function(){
    var rx=/一時的なチャット|一時チャット|temporary chat/i;
    var toggleSel='button,[role="button"],[role="switch"],[role="checkbox"],[role="menuitemcheckbox"],[role="tab"],[aria-pressed],[aria-checked]';
    var isOn=function(e){return e.getAttribute('aria-pressed')==='true'||e.getAttribute('aria-checked')==='true'||e.getAttribute('aria-selected')==='true';};
    var toggles=[],pressed=[],banners=[];
    var ts=all(toggleSel);
    for(var i=0;i<ts.length;i++){
      var e=ts[i];if(!vis(e))continue;
      var l=labelsOf(e).join(' ').replace(/\s+/g,' ').trim();
      if(!l||l.length>120||!rx.test(l))continue;
      var t={el:e,label:l.slice(0,60),on:isOn(e)};
      toggles.push(t);
      if(t.on)pressed.push(t);
    }
    if(pressed.length>0){
      return {on:true,el:pressed[0].el,label:pressed[0].label};
    }
    // トグルが存在して未押下なら、説明バナーの文言による誤検知を避けるためバナー判定を無視する（X92-08）。
    if(toggles.length>0){
      return {on:false,el:null,label:''};
    }
    var bannerSel='[data-testid*="temporary" i],[data-testid*="tempchat" i],[data-testid*="temp-chat" i],[class*="temporarychat" i],[class*="temporary-chat" i],[class*="tempchat" i],[role="status"],[role="note"],[role="banner"],[role="alert"]';
    var bs=all(bannerSel);
    for(var j=0;j<bs.length;j++){
      var b=bs[j];if(!vis(b))continue;
      try{if(b.matches(toggleSel))continue;}catch(_){}
      var bl=labelsOf(b).join(' ').replace(/\s+/g,' ').trim();
      if(!bl||bl.length>200||!rx.test(bl)||/オフ|無効|\boff\b|disabled/i.test(bl))continue;
      banners.push(bl.slice(0,60));
    }
    return {on:(banners.length>0),el:null,label:(banners[0]||'')};
  };
  var isInvalidSend=function(b,c){
    if(excluded(b,S.sendButtonExcludeRegex))return true;
    var dlg=closestAcross(b,'[role="dialog"],[aria-modal="true"]');
    if(dlg&&(!c||!containsAcross(dlg,c)))return true;
    if(closestAcross(b,'[class*="feedback" i],[data-testid*="feedback" i]'))return true;
    return false;
  };
  var findSendInList=function(list,c){
    var exactLabels=S.sendButtonExactLabels||[];
    var primarySels=cfg('sendButtonPrimarySelectors')||[];
    for(var i=0;i<list.length;i++){
      var b=list[i];if(!vis(b)||isInvalidSend(b,c))continue;
      var l=exact(b,exactLabels);
      if(l)return {el:b,label:l};
    }
    for(var j=0;j<list.length;j++){
      var b2=list[j];if(!vis(b2)||isInvalidSend(b2,c))continue;
      for(var pi=0;pi<primarySels.length;pi++){
        var matched=false;
        try{matched=b2.matches(primarySels[pi]);}catch(_){}
        if(matched){
          var ls=labelsOf(b2);
          return {el:b2,label:(ls[0]||ls[1]||ls[2]||'send')};
        }
      }
    }
    return null;
  };
  var sendBtnInfo=function(){
    var c=composer();
    if(c){
      var anc=parentAcross(c),depth=0;
      while(anc&&depth<8&&anc!==document.body&&anc!==document.documentElement){
        var near=[];
        try{near=Array.prototype.slice.call(anc.querySelectorAll('button,a,[role="button"],[role="menuitem"]'));}catch(_){}
        if(anc.shadowRoot){try{near=near.concat(Array.prototype.slice.call(anc.shadowRoot.querySelectorAll('button,a,[role="button"],[role="menuitem"]')));}catch(_){}}
        var hit=findSendInList(near,c);
        if(hit)return hit;
        anc=parentAcross(anc);depth++;
      }
    }
    return findSendInList(clickables(),c);
  };
  var newChatBtn=function(){
    var bs=clickables();
    for(var i=0;i<bs.length;i++){
      var b=bs[i];
      var l=exact(b,S.newChatExactLabels||[]);
      if(!l)continue;
      if(excluded(b,S.newChatExcludeRegex))continue;
      if(!enabled(b))continue;
      if(b.hasAttribute('aria-pressed')||b.hasAttribute('aria-checked')||b.hasAttribute('aria-haspopup'))continue;
      var role=(b.getAttribute('role')||'').toLowerCase();
      if(role==='switch'||role==='checkbox'||role==='menuitemcheckbox'||role==='menuitemradio')continue;
      if(closestAcross(b,'[role="tree"],[role="treeitem"],[role="listitem"],[role="option"],[role="dialog"]'))continue;
      if(b.tagName==='A'&&/\/(chats?|conversations?)\/[a-z0-9_-]{6,}/i.test(b.getAttribute('href')||''))continue;
      return {el:b,label:l};
    }
    return null;
  };
  var signinDom=function(){var s=S.signinDomSelectors||[];for(var i=0;i<s.length;i++){var c=all(s[i]);for(var j=0;j<c.length;j++){if(vis(c[j]))return s[i];}}return '';};
  // minTurn：assistant ターンのうち、この番号より前（送信前から存在した古いターン）の内側にある通知は除外する。
  // 送信前の state() は全ターンを除外し（R3-01）、待機中の readReply(n) は送信時点のターン数 n 以降のみを見る。
  var detectNotices=function(replyText,aNodes,uNodes,minTurn){
    var prio={captcha:4,limit:3,busy:2,error:1};
    var minT=(typeof minTurn==='number'&&minTurn>0)?minTurn:0;
    var items=[],seen={};
    var addHit=function(h){
      if(!h||!h.kind)return;
      var src=h.source||'dom';
      var key=h.kind+'|'+src+'|'+h.text;
      if(seen[key])return;
      seen[key]=true;
      items.push({kind:h.kind,text:h.text,source:src});
    };
    var capFrames=all('iframe[src*="captcha" i],iframe[src*="arkose" i],iframe[src*="turnstile" i],iframe[src*="recaptcha" i],iframe[src*="hcaptcha" i]');
    for(var fi=0;fi<capFrames.length;fi++){if(vis(capFrames[fi])){addHit({kind:'captcha',text:'captcha_iframe',source:'dom'});break;}}
    var capRe=new RegExp(cfg('captchaNoticeRegex'),'i');
    var limRe=new RegExp(cfg('limitNoticeRegex'),'i');
    var busRe=new RegExp(cfg('busyNoticeRegex'),'i');
    var errRe=new RegExp(cfg('errorNoticeRegex'),'i');
    var classify=function(tx,src){
      if(!tx)return null;
      if(capRe.test(tx))return {kind:'captcha',text:tx.slice(0,160),source:src};
      if(limRe.test(tx))return {kind:'limit',text:tx.slice(0,160),source:src};
      if(busRe.test(tx))return {kind:'busy',text:tx.slice(0,160),source:src};
      if(errRe.test(tx))return {kind:'error',text:tx.slice(0,160),source:src};
      return null;
    };
    var comp=composer();
    var bodySels=cfg('assistantBodySelectors')||[];
    var bodySelStr=bodySels.join(',');
    var aBodyNodes=[];
    if(aNodes){
      for(var ai=0;ai<aNodes.length;ai++){
        var an=aNodes[ai],foundB=false;
        if(bodySelStr){
          try{
            if(an.matches&&an.matches(bodySelStr)){aBodyNodes.push(an);foundB=true;}
            else{
              var bList=an.querySelectorAll(bodySelStr);
              if(bList&&bList.length>0){
                for(var bi=0;bi<bList.length;bi++){aBodyNodes.push(bList[bi]);}
                foundB=true;
              }
            }
          }catch(_){}
        }
        if(!foundB)aBodyNodes.push(an);
      }
    }
    // 推論・ツール活動パネル（引用文を含みうる）の内側は通知として扱わない（R3-03）。
    var panelSels=[].concat(cfg('assistantExcludeSelectors')||[],cfg('progressPanelSelectors')||[]);
    var panelSel=panelSels.join(',');
    var isExcludedNode=function(n){
      if(comp&&(n===comp||containsAcross(comp,n)||containsAcross(n,comp)))return true;
      if(panelSel&&closestAcross(n,panelSel))return true;
      if(aBodyNodes.length){for(var abi=0;abi<aBodyNodes.length;abi++){if(n===aBodyNodes[abi]||containsAcross(aBodyNodes[abi],n)||containsAcross(n,aBodyNodes[abi]))return true;}}
      if(uNodes){for(var ui=0;ui<uNodes.length;ui++){if(n===uNodes[ui]||containsAcross(uNodes[ui],n)||containsAcross(n,uNodes[ui]))return true;}}
      if(aNodes&&minT>0){
        for(var ti=0;ti<aNodes.length&&ti<minT;ti++){
          if(n===aNodes[ti]||containsAcross(aNodes[ti],n)||containsAcross(n,aNodes[ti]))return true;
        }
      }
      return false;
    };
    var ns=all('[role="alert"],[role="status"],[role="dialog"],[aria-live="assertive"],[class*="Banner" i],[class*="Toast" i],[class*="Error" i],[class*="Alert" i],[data-testid*="error" i],[data-testid*="banner" i],[data-testid*="captcha" i],[data-testid*="challenge" i]');
    for(var i=0;i<ns.length;i++){
      var n=ns[i];if(!vis(n))continue;
      if(isExcludedNode(n))continue;
      var hasPanel=false;
      if(panelSel){try{hasPanel=!!n.querySelector(panelSel);}catch(_){}}
      var tx=String(hasPanel?extractNodeText(n,panelSel):(n.innerText||n.textContent||'')).replace(/\s+/g,' ').trim();
      if(!tx||tx.length>400||PROTO_RE.test(tx))continue;
      var hit=classify(tx,'dom');
      if(hit)addHit(hit);
    }
    if(replyText&&!PROTO_RE.test(replyText)){
      var rtx=String(replyText).replace(/\s+/g,' ').trim();
      if(rtx.length>0&&rtx.length<=400){
        var rhit=classify(rtx,'reply');
        if(rhit)addHit(rhit);
      }
    }
    items.sort(function(a,b){return (prio[b.kind]||0)-(prio[a.kind]||0);});
    return items;
  };
  var lib={v:S.__v,
    state:function(){
      resetRoots();
      var c=composer();
      var t=compText(c).replace(WS_RE,'');
      var sbi=sendBtnInfo(),sb=sbi?sbi.el:null;
      var ts=turnStats();
      var tc=tempChatState();
      var isSt=!!stopBtn();
      // 送信前の判定は会話の吹き出し（assistant／user ターン全体）の内側を常に除外する（R3-01）。
      var nList=detectNotices('',ts.a,ts.u,ts.a.length);
      return {
        url:String(location.href),composer:!!c,composerEmpty:t.length===0,
        turns:ts.total,assistantTurns:ts.a.length,userTurns:ts.u.length,
        tempChatActive:!!tc.on,tempChatLabel:tc.label,
        signinDom:signinDom(),stop:isSt,generating:isGenerating(ts.a,isSt),progress:hasProgress(ts.a),
        notices:nList,
        send:!!sb,sendEnabled:!!(sb&&enabled(sb)),title:String(document.title||'')
      };
    },
    fresh:function(dry){
      var st=lib.state();
      if(st.turns===0&&st.composer&&st.composerEmpty&&!st.tempChatActive){return {action:'already_fresh',clicked:''};}
      if(st.tempChatActive){
        var tc=tempChatState();
        if(tc.el&&enabled(tc.el)){if(!dry){tc.el.click();}return {action:'temp_chat_toggle',clicked:tc.label};}
        return {action:'navigate',clicked:'',reason:'temp_chat_active'};
      }
      var nb=newChatBtn(); if(nb){ if(!dry){nb.el.click();} return {action:'clicked',clicked:nb.label}; }
      return {action:'navigate',clicked:''};
    },
    focusComposer:function(selectAll,toEnd){
      resetRoots();
      var c=composer();if(!c)return {ok:false,isTextarea:false,x:0,y:0,inTop:false,hitOk:false,activeInComposer:false};
      try{c.scrollIntoView({block:'center'});}catch(_){}
      try{c.focus();}catch(_){}
      var isTa=(c.tagName==='TEXTAREA'||c.tagName==='INPUT');
      var ae=deepActive(c.ownerDocument||document);
      var inC=!!(ae&&(ae===c||containsAcross(c,ae)));
      if(inC){
        try{
          if(isTa){
            if(selectAll){c.select();}
            else if(toEnd){var len=String(c.value||'').length;c.setSelectionRange(len,len);}
          }else{
            var doc=c.ownerDocument||document,sel=doc.getSelection();
            if(sel){
              var rg=doc.createRange();
              rg.selectNodeContents(c);
              if(!selectAll&&toEnd){rg.collapse(false);}
              sel.removeAllRanges();sel.addRange(rg);
            }
          }
        }catch(_){}
        ae=deepActive(c.ownerDocument||document);
        inC=!!(ae&&(ae===c||containsAcross(c,ae)));
      }
      var r=c.getBoundingClientRect();
      var cx=(r.width>0?r.left+r.width/2:0),cy=(r.height>0?r.top+r.height/2:0);
      var inTop=(c.ownerDocument===document);
      return {
        ok:true,isTextarea:isTa,
        x:cx,y:cy,inTop:inTop,hitOk:hitPointIn(c,cx,cy),
        activeInComposer:inC
      };
    },
    clearComposerDom:function(){
      resetRoots();
      var c=composer();if(!c)return {ok:false};
      try{c.focus();}catch(_){}
      if(c.tagName==='TEXTAREA'){
        var setter=Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype,'value').set;
        setter.call(c,'');c.dispatchEvent(new Event('input',{bubbles:true}));
        return {ok:true};
      }
      try{
        var doc=c.ownerDocument||document,sel=doc.getSelection(),rg=doc.createRange();
        rg.selectNodeContents(c);sel.removeAllRanges();sel.addRange(rg);
        doc.execCommand('delete',false,null);
      }catch(_){}
      if(compText(c).replace(WS_RE,'').length>0){
        try{c.textContent='';c.dispatchEvent(new Event('input',{bubbles:true}));}catch(_){}
      }
      return {ok:true};
    },
    setText:function(text){resetRoots();var c=composer();if(!c)return {ok:false,reason:'no_composer'};c.focus();
      if(c.tagName==='TEXTAREA'){var setter=Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype,'value').set;setter.call(c,text);c.dispatchEvent(new Event('input',{bubbles:true}));return {ok:true,mode:'textarea'};}
      try{var sel=c.ownerDocument.getSelection();var rg=c.ownerDocument.createRange();rg.selectNodeContents(c);sel.removeAllRanges();sel.addRange(rg);
        var dt=new DataTransfer();dt.setData('text/plain',text);var ev=new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true});c.dispatchEvent(ev);
        if(!ev.defaultPrevented){c.ownerDocument.execCommand('insertText',false,text);} }catch(e){return {ok:false,reason:String(e)};}
      return {ok:true,mode:'paste'};},
    readText:function(){resetRoots();return compText(composer());},
    send:function(dry){
      resetRoots();
      var sbi=sendBtnInfo();if(!sbi)return {ok:false,label:'',x:0,y:0,inTop:false,hitOk:false};
      var b=sbi.el,r=b.getBoundingClientRect();
      var cx=(r.width>0?r.left+r.width/2:0),cy=(r.height>0?r.top+r.height/2:0),inTop=(b.ownerDocument===document);
      var hOk=hitPointIn(b,cx,cy);
      if(!enabled(b))return {ok:false,label:sbi.label,disabled:true,x:cx,y:cy,inTop:inTop,hitOk:hOk};
      if(!dry)b.click();
      return {ok:true,label:sbi.label,x:cx,y:cy,inTop:inTop,hitOk:hOk};
    },
    stop:function(){
      resetRoots();
      var b=stopBtn();if(!b||!enabled(b))return {clicked:false,label:''};
      var l=exact(b,S.stopGeneratingLabels||[])||'stop';
      try{b.click();}catch(_){}
      return {clicked:true,label:l};
    },
    readReply:function(minTurn){
      resetRoots();
      var minT=(typeof minTurn==='number'&&minTurn>0)?minTurn:0;
      var ts=turnStats(),aNodes=ts.a,pickedIdx=-1;
      var bodySels=cfg('assistantBodySelectors')||[];
      var exclSels=cfg('assistantExcludeSelectors')||[];
      var exclSel=exclSels.join(',');
      var picked=null,pickedText='';
      for(var k=aNodes.length-1;k>=0;k--){
        var node=aNodes[k];
        var bodies=[];
        if(bodySels.length){
          try{
            var rawB=node.querySelectorAll(bodySels.join(','));
            for(var bi=0;bi<rawB.length;bi++){
              var be=rawB[bi];
              if(exclSel&&closestAcross(be,exclSel))continue;
              bodies.push(be);
            }
          }catch(_){}
        }
        var foundBody='';
        for(var j=bodies.length-1;j>=0;j--){
          var bt=extractNodeText(bodies[j],exclSel);
          if(bt.replace(WS_RE,'').length>0){foundBody=bt;break;}
        }
        if(foundBody){picked=node;pickedText=foundBody;pickedIdx=k;break;}
        if(bodies.length>0)continue;
        var nt=extractNodeText(node,exclSel);
        if(nt.replace(WS_RE,'').length>0){picked=node;pickedText=nt;pickedIdx=k;break;}
      }
      var isSt=!!stopBtn(),isGen=isGenerating(aNodes,isSt),hasProg=hasProgress(aNodes);
      // 送信前から存在したターン（番号 minT 未満）の本文・ターン内通知は分類しない。
      var nList=detectNotices((pickedIdx>=minT?pickedText:''),aNodes,ts.u,minT);
      return {
        found:!!picked,text:pickedText,stop:isSt,generating:isGen,progress:hasProg,
        turns:ts.total,assistantTurns:aNodes.length,userTurns:ts.u.length,
        notice:(nList.length?nList[0]:{kind:'',text:''}),notices:nList,
        url:String(location.href),signinDom:signinDom()
      };
    }
  };
  window.__yakuDom=lib; return lib;
})(__SEL__)
'@
    $jsHash = Get-YakuShortHash -Text $js
    $selHash = Get-YakuShortHash -Text $json
    $sel = $Selectors | ConvertTo-Json -Depth 6 | ConvertFrom-Json
    $sel | Add-Member -NotePropertyName '__v' -NotePropertyValue ('v3:' + $jsHash + ':' + $selHash) -Force
    return $js.Replace('__SEL__', ($sel | ConvertTo-Json -Depth 6 -Compress))
}

function Invoke-YakuCopilotDomOnSocket {
    param($WebSocket, [string]$Call, $Selectors = $null, [int]$TimeoutSeconds = 20)
    $lib = Get-YakuCopilotDomLibrary -Selectors $Selectors
    $expr = '(function(){var L=' + $lib + ';return JSON.stringify(' + $Call + ');})()'
    $raw = Invoke-YakuCdpEvalOnSocket -WebSocket $WebSocket -Expression $expr -TimeoutSeconds $TimeoutSeconds
    if ($null -eq $raw) { return $null }
    return ($raw | ConvertFrom-Json)
}

function Invoke-YakuCopilotDom {
    param([string]$WsUrl, [string]$Call, $Selectors = $null, [int]$TimeoutSeconds = 20)
    $lib = Get-YakuCopilotDomLibrary -Selectors $Selectors
    $expr = '(function(){var L=' + $lib + ';return JSON.stringify(' + $Call + ');})()'
    $raw = Invoke-YakuCdpEval -WsUrl $WsUrl -Expression $expr -TimeoutSeconds $TimeoutSeconds
    if ($null -eq $raw) { return $null }
    return ($raw | ConvertFrom-Json)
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

function Get-YakuCopilotPageState {
    param([string]$WsUrl, $Selectors)
    $st = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors
    $url = [string]$st.url
    $signin = (Test-YakuAuthUrl -Url $url -Selectors $Selectors) -or -not [string]::IsNullOrEmpty([string]$st.signinDom)
    $st | Add-Member -NotePropertyName 'allowed' -NotePropertyValue (Test-YakuCopilotUrl -Url $url -Selectors $Selectors) -Force
    $st | Add-Member -NotePropertyName 'signinRequired' -NotePropertyValue ([bool]$signin) -Force
    return $st
}

function Get-YakuFreshChatUrl {
    # 現在許可されたホストにいる場合は同ホストの /chat/ を維持し、不要な SSO 往復を避ける。
    param([AllowNull()][string]$CurrentUrl, $Selectors)
    $u = $null
    if ([Uri]::TryCreate([string]$CurrentUrl, [UriKind]::Absolute, [ref]$u) -and $u.Scheme -eq 'https') {
        foreach ($h in @($Selectors.allowedHosts)) {
            if ($u.Host -ieq [string]$h) { return ('https://' + $u.Host + '/chat/') }
        }
    }
    return [string]$Selectors.entryUrl
}

function Invoke-YakuCopilotFreshChat {
    # B3/B4：空の /home・/chat（かつ一時チャット OFF）ではボタンを一切押さず already_fresh で通過。
    # 厳密一致ラベルのみクリックし、見つからなければ曖昧一致を使わず Invoke-YakuCdpNavigate で同信頼ホストへ遷移、会話 0 件を確認する。
    param([string]$WsUrl, $Selectors, [int]$NavWaitSeconds = 30)
    $curUrl = ''
    try { $st0 = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors; if ($null -ne $st0) { $curUrl = [string]$st0.url } } catch {}
    $r = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.fresh(false)' -Selectors $Selectors
    if ([string]$r.action -eq 'already_fresh') { return $r }
    if ([string]$r.action -in @('clicked', 'temp_chat_toggle')) {
        $dl = New-YakuDeadline -Seconds 6
        while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
            Start-Sleep -Milliseconds 400
            try {
                $st = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors
                $tcOn = ($st.PSObject.Properties.Name -contains 'tempChatActive') -and [bool]$st.tempChatActive
                if ([int]$st.turns -eq 0 -and $st.composer -and -not $tcOn) { return $r }
            } catch {
                # SPA 遷移中のコンテキスト再生成等は無視してフォールバックへ繋げる。
                continue
            }
        }
    }
    $navUrl = Get-YakuFreshChatUrl -CurrentUrl $curUrl -Selectors $Selectors
    $null = Invoke-YakuCdpNavigate -WsUrl $WsUrl -Url $navUrl -TimeoutSeconds 30
    $dl = New-YakuDeadline -Seconds ([Math]::Max(1, $NavWaitSeconds))
    $sawTempChatAfterNav = $false
    while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
        Start-Sleep -Milliseconds 700
        try {
            $st = Get-YakuCopilotPageState -WsUrl $WsUrl -Selectors $Selectors
            if ($st.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
            $tcOn = ($st.PSObject.Properties.Name -contains 'tempChatActive') -and [bool]$st.tempChatActive
            if ($tcOn) { $sawTempChatAfterNav = $true }
            if ([int]$st.turns -eq 0 -and $st.composer -and -not $tcOn) { return [pscustomobject]@{ action = 'navigated'; clicked = '' } }
        } catch { if ((Get-YakuErrorCode $_) -eq 'ERR_COPILOT_SIGNIN_REQUIRED') { throw } }
    }
    if ($sawTempChatAfterNav) {
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の「一時的なチャット」がオンのまま解除できませんでした。Copilot 画面で一時的なチャットをオフにしてから再試行してください。' -Detail 'temp_chat_active')
    }
    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '新しいチャットを開けませんでした。')
}

function Test-YakuPromptMatch {
    # Lexical 入力検証：改行正規化後の長さ差 Max(16, 期待長*10%) 以内 かつ 空白・改行・ゼロ幅・NBSP 除きの本文完全一致。
    param([AllowNull()][string]$Expected, [AllowNull()][string]$Actual)
    $expRaw = ([string]$Expected).Replace("`r`n", "`n").Replace("`r", "`n")
    $actRaw = ([string]$Actual).Replace("`r`n", "`n").Replace("`r", "`n")
    $expCompact = Get-YakuCompactText $expRaw
    $actCompact = Get-YakuCompactText $actRaw
    if ($expCompact.Length -eq 0) { return ($actCompact.Length -eq 0) }
    $tol = [Math]::Max(16, [int][Math]::Floor($expRaw.Length * 0.10))
    if ([Math]::Abs($expRaw.Length - $actRaw.Length) -gt $tol) { return $false }
    return [string]::Equals($actCompact, $expCompact, [StringComparison]::Ordinal)
}

function Split-YakuPromptChunks {
    # UTF-16 サロゲートペア境界を割らずに最大 ChunkChars 文字ずつ分割する。
    param([string]$Text, [int]$ChunkChars = 3000)
    $s = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    $list = New-Object System.Collections.Generic.List[string]
    if ($s.Length -eq 0) { return ,$list }
    $pos = 0
    while ($pos -lt $s.Length) {
        $len = [Math]::Min($ChunkChars, $s.Length - $pos)
        if (($pos + $len) -lt $s.Length -and $len -gt 1 -and [char]::IsHighSurrogate($s[$pos + $len - 1])) { $len-- }
        $list.Add($s.Substring($pos, $len))
        $pos += $len
    }
    return ,$list
}

function Send-YakuCdpClearKeysOnSocket {
    param($WebSocket)
    # Ctrl+A → Backspace → Delete で Lexical を確実にクリアする。
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyDown'; modifiers = 2; key = 'a'; code = 'KeyA'; windowsVirtualKeyCode = 65 } -TimeoutSeconds 10
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyUp'; modifiers = 2; key = 'a'; code = 'KeyA'; windowsVirtualKeyCode = 65 } -TimeoutSeconds 10
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyDown'; key = 'Backspace'; code = 'Backspace'; windowsVirtualKeyCode = 8 } -TimeoutSeconds 10
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyUp'; key = 'Backspace'; code = 'Backspace'; windowsVirtualKeyCode = 8 } -TimeoutSeconds 10
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyDown'; key = 'Delete'; code = 'Delete'; windowsVirtualKeyCode = 46 } -TimeoutSeconds 10
    $null = Invoke-YakuCdpOnSocket -WebSocket $WebSocket -Method 'Input.dispatchKeyEvent' -Params @{ type = 'keyUp'; key = 'Delete'; code = 'Delete'; windowsVirtualKeyCode = 46 } -TimeoutSeconds 10
}

function Set-YakuCopilotPrompt {
    # 単一 WebSocket 上でフォーカス確定（X92-06）→ クリア確認 → 3000 字チャンク分割 Input.insertText（サロゲート保護）→ 本文完全一致検証（不一致時は 1 回再試行）。
    param([string]$WsUrl, [string]$Prompt, $Selectors, [int]$ChunkChars = 3000)
    $ws = Connect-YakuWebSocket -Url $WsUrl
    try {
        $ensureComposerFocus = {
            param([bool]$SelectAll, [bool]$ToEnd)
            $call = ('L.focusComposer({0},{1})' -f $(if ($SelectAll) { 'true' } else { 'false' }), $(if ($ToEnd) { 'true' } else { 'false' }))
            $f = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call $call -Selectors $Selectors
            if ($null -eq $f -or -not [bool]$f.ok) { return $false }
            if ([bool]$f.activeInComposer) { return $true }
            $hitOk = ($f.PSObject.Properties.Name -contains 'hitOk') -and [bool]$f.hitOk
            if ([bool]$f.inTop -and $hitOk -and [double]$f.x -gt 0 -and [double]$f.y -gt 0) {
                $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Input.dispatchMouseEvent' -Params @{ type = 'mousePressed'; x = [double]$f.x; y = [double]$f.y; button = 'left'; clickCount = 1 } -TimeoutSeconds 10
                $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Input.dispatchMouseEvent' -Params @{ type = 'mouseReleased'; x = [double]$f.x; y = [double]$f.y; button = 'left'; clickCount = 1 } -TimeoutSeconds 10
                $f = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call $call -Selectors $Selectors
                if ($null -ne $f -and [bool]$f.ok -and [bool]$f.activeInComposer) { return $true }
            }
            Write-YakuLog ("Set-YakuCopilotPrompt: composer focus not confirmed (inTop=$($f.inTop) hitOk=$hitOk active=$($f.activeInComposer))") 'WARN'
            return $false
        }
        $info = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.focusComposer(false,false)' -Selectors $Selectors
        if ($null -eq $info -or -not [bool]$info.ok) { return $false }
        if ([bool]$info.isTextarea) {
            $arg = ConvertTo-Json -InputObject $Prompt -Compress
            $null = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call ("L.setText($arg)") -Selectors $Selectors
            Start-Sleep -Milliseconds 250
            $now = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.readText()' -Selectors $Selectors
            if (Test-YakuPromptMatch -Expected $Prompt -Actual ([string]$now)) { return $true }
        }
        $chunks = Split-YakuPromptChunks -Text $Prompt -ChunkChars $ChunkChars
        for ($attempt = 1; $attempt -le 2; $attempt++) {
            if (-not (& $ensureComposerFocus $true $false)) { return $false }
            Send-YakuCdpClearKeysOnSocket -WebSocket $ws
            $rem = Get-YakuCompactText ([string](Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.readText()' -Selectors $Selectors))
            if ($rem.Length -gt 0) {
                $null = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.clearComposerDom()' -Selectors $Selectors
                Start-Sleep -Milliseconds 80
                $rem = Get-YakuCompactText ([string](Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.readText()' -Selectors $Selectors))
                if ($rem.Length -gt 0) {
                    if (-not (& $ensureComposerFocus $true $false)) { return $false }
                    Send-YakuCdpClearKeysOnSocket -WebSocket $ws
                }
            }
            for ($ci = 0; $ci -lt $chunks.Count; $ci++) {
                if (-not (& $ensureComposerFocus $false $true)) { return $false }
                $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Input.insertText' -Params @{ text = $chunks[$ci] } -TimeoutSeconds 60
                if ($chunks.Count -gt 1 -and ($ci + 1) -lt $chunks.Count) { Start-Sleep -Milliseconds 100 }
            }
            Start-Sleep -Milliseconds 300
            $now = Invoke-YakuCopilotDomOnSocket -WebSocket $ws -Call 'L.readText()' -Selectors $Selectors
            if (Test-YakuPromptMatch -Expected $Prompt -Actual ([string]$now)) { return $true }
            Write-YakuLog ("Set-YakuCopilotPrompt mismatch attempt=$attempt expectedLen=$($Prompt.Length) actualLen=$([string]$now | ForEach-Object { $_.Length })") 'WARN'
        }
        return $false
    } finally { try { $ws.Dispose() } catch {} }
}

function Assert-YakuCopilotNoBlockingNotice {
    # R2-01：送信前の画面に CAPTCHA や利用上限バナーが出ているときは、入力も送信も画面操作もせず即座にコード付き例外を投げる。
    # R3-01：L.state() の notices は会話の吹き出しの外側だけを含む。新規チャット確立前は -Kinds captcha のみで呼ぶ。
    param($State, [string[]]$Kinds = @('captcha', 'limit'))
    if ($null -eq $State) { return }
    $list = @()
    if ($State.PSObject.Properties.Name -contains 'notices' -and $null -ne $State.notices) {
        $list = @($State.notices)
    } elseif ($State.PSObject.Properties.Name -contains 'notice' -and $null -ne $State.notice -and -not [string]::IsNullOrEmpty([string]$State.notice.kind)) {
        $list = @($State.notice)
    }
    $cap = $null; $lim = $null
    foreach ($n in $list) {
        if ($null -eq $n) { continue }
        $nk = [string]$n.kind
        if ($Kinds -notcontains $nk) { continue }
        if ($nk -eq 'captcha' -and $null -eq $cap) { $cap = [string]$n.text }
        elseif ($nk -eq 'limit' -and $null -eq $lim) { $lim = [string]$n.text }
    }
    if ($null -ne $cap) {
        throw (New-YakuCodedException -Code 'ERR_COPILOT_CAPTCHA' -Message 'Copilot 画面でセキュリティ確認が求められています。Edge ウィンドウで手動確認してから再試行してください。' -Detail $cap)
    }
    if ($null -ne $lim) {
        throw (New-YakuCodedException -Code 'ERR_COPILOT_LIMIT' -Message 'Copilot の利用上限に達したため中断しました。時間を空けてから再試行してください。' -Detail $lim)
    }
}

function Wait-YakuCopilotReply {
    <#
      応答完了待機。終端マーカー YAKULINGO_END:<request_id> までの本文と生成停止（または本文安定 StableAcceptSeconds 秒）を待つ。
      完了判定を異常バナー判定より先に評価し、マーカー付き本文がそろっていれば busy/error は無視・limit/captcha は WARN 記録のみとする（X92-03）。
      送信前から存在した notice のうち除外するのは DOM 由来の busy/error のみ（limit/captcha と応答本文由来 source='reply' は除外しない。R2-01）。
      生成中でなく進捗なしのまま本文が IncompleteStopSeconds 秒（既定 45 秒）変わらず終端マーカーも無い場合は早期に打ち切って再試行へ回す（R2-02）。
      戻り値は Invoke-YakuMockTranslator と同一契約（終端マーカー YAKULINGO_END:<request_id> を含む生応答テキスト）。
      一時的な CDP 評価失敗は最大 MaxEvalErrors 回まで継続し、TargetId 指定時は同一タブにのみ再接続する（X92-10）。
    #>
    param(
        [string]$WsUrl,
        [string]$RequestId,
        $Selectors,
        [int]$TimeoutSeconds = 240,
        [scriptblock]$ShouldCancel = $null,
        [int]$NoStartSeconds = 60,
        [int]$StableAcceptSeconds = 30,
        [int]$IncompleteStopSeconds = 45,
        [int]$MaxEvalErrors = 5,
        [int]$PollMs = 1000,
        [string]$SentPrompt = '',
        [int]$Port = 0,
        [string]$TargetId = '',
        [string[]]$BaselineNotices = @(),
        [int]$MinAssistantTurn = 0
    )
    # R3-01：送信時点で既に存在した assistant ターン（番号 MinAssistantTurn 未満）の中の通知・本文は分類しない。
    $readCall = if ($MinAssistantTurn -gt 0) { 'L.readReply(' + $MinAssistantTurn + ')' } else { 'L.readReply()' }
    $dl = New-YakuDeadline -Seconds $TimeoutSeconds
    $stable = 0; $lastLen = -1; $lastBody = ''; $bodyStableSince = $null; $bodyStableJumpBase = 0.0
    $partialText = ''; $partialSince = $null; $partialJumpBase = 0.0
    $evalErrors = 0
    $noStartUtc = [DateTime]::UtcNow; $everStarted = $false
    $warnedCompletedNotice = @{}
    $baselineSet = @{}
    foreach ($bn in @($BaselineNotices)) {
        $bs = [string]$bn
        if ([string]::IsNullOrWhiteSpace($bs)) { continue }
        if ($bs.StartsWith('busy|', [StringComparison]::Ordinal) -or $bs.StartsWith('error|', [StringComparison]::Ordinal)) {
            $baselineSet[$bs] = $true
        }
    }
    $noticePrio = @{ captcha = 4; limit = 3; busy = 2; error = 1 }
    $tryStop = {
        try { $null = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.stop()' -Selectors $Selectors -TimeoutSeconds 5 } catch {}
    }
    while (-not (Test-YakuDeadlineExpired -Deadline $dl -ExpectedTickSeconds ([Math]::Max(0.1, $PollMs / 1000.0)))) {
        if ($ShouldCancel -and (& $ShouldCancel)) {
            & $tryStop
            throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。')
        }
        Start-Sleep -Milliseconds $PollMs
        $r = $null
        try {
            $r = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call $readCall -Selectors $Selectors
            $evalErrors = 0
        } catch {
            $evalErrors++
            Write-YakuLog ("Wait-YakuCopilotReply eval error ($evalErrors/$MaxEvalErrors): " + $_.Exception.Message) 'WARN'
            if ($evalErrors -ge $MaxEvalErrors) {
                throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面からの応答取得に失敗しました。' -Detail $_.Exception.Message)
            }
            if ($Port -gt 0 -and $evalErrors -ge 2) {
                if (-not [string]::IsNullOrWhiteSpace($TargetId)) {
                    $targets = $null
                    try { $targets = Get-YakuCdpTargets -Port $Port } catch { $targets = $null }
                    if ($null -ne $targets) {
                        $same = @($targets | Where-Object { [string]$_.id -eq $TargetId }) | Select-Object -First 1
                        if ($null -eq $same) {
                            throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '送信した Copilot タブが閉じられました。' -Detail ("target gone: $TargetId"))
                        }
                        if (-not [string]::IsNullOrWhiteSpace([string]$same.webSocketDebuggerUrl)) { $WsUrl = [string]$same.webSocketDebuggerUrl }
                    }
                } else {
                    try {
                        $nt = Select-YakuCopilotTarget -Port $Port -Selectors $Selectors -NoCreate
                        if ($null -ne $nt -and -not [string]::IsNullOrWhiteSpace([string]$nt.webSocketDebuggerUrl)) { $WsUrl = [string]$nt.webSocketDebuggerUrl }
                    } catch {}
                }
            }
            continue
        }
        if ($null -eq $r) { continue }
        # 待機中のサインイン遷移検知
        $rUrl = if ($r.PSObject.Properties.Name -contains 'url') { [string]$r.url } else { '' }
        $rSignDom = if ($r.PSObject.Properties.Name -contains 'signinDom') { [string]$r.signinDom } else { '' }
        if ((Test-YakuAuthUrl -Url $rUrl -Selectors $Selectors) -or -not [string]::IsNullOrEmpty($rSignDom)) {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message '待機中にサインイン画面へ切り替わりました。サインインし直してください。')
        }
        $isGen = [bool]$r.stop -or (($r.PSObject.Properties.Name -contains 'generating') -and [bool]$r.generating)
        $hasProg = ($r.PSObject.Properties.Name -contains 'progress') -and [bool]$r.progress
        $hasText = [bool]$r.found -and -not [string]::IsNullOrWhiteSpace([string]$r.text)
        if ($isGen -or $hasProg -or $hasText) { $everStarted = $true }

        # 有効な notice を抽出（送信前から存在した DOM 由来の busy/error のみ基準除外。limit/captcha と source='reply' は除外しない）
        $rawNotices = @()
        if ($r.PSObject.Properties.Name -contains 'notices' -and $null -ne $r.notices) {
            $rawNotices = @($r.notices)
        } elseif ($r.PSObject.Properties.Name -contains 'notice' -and $null -ne $r.notice -and -not [string]::IsNullOrEmpty([string]$r.notice.kind)) {
            $rawNotices = @($r.notice)
        }
        $noticeKind = ''; $noticeText = ''; $bestPrio = 0
        foreach ($n in $rawNotices) {
            if ($null -eq $n) { continue }
            $nk = [string]$n.kind
            $ntx = [string]$n.text
            $nSrc = if ($n.PSObject.Properties.Name -contains 'source') { [string]$n.source } else { 'dom' }
            if ([string]::IsNullOrEmpty($nk)) { continue }
            $nKey = $nk + '|' + $ntx
            if ($nSrc -ne 'reply' -and ($nk -eq 'busy' -or $nk -eq 'error') -and $baselineSet.ContainsKey($nKey)) { continue }
            $pr = if ($noticePrio.ContainsKey($nk)) { [int]$noticePrio[$nk] } else { 0 }
            if ($pr -gt $bestPrio) { $bestPrio = $pr; $noticeKind = $nk; $noticeText = $ntx }
        }

        # 1) 完了判定を先に評価（X92-02 / X92-03）
        $body = $null
        if ($r.found) {
            $body = Get-YakuReplyBody -Text ([string]$r.text) -RequestId $RequestId -SentPrompt $SentPrompt
        }
        if ($null -ne $body) {
            $partialText = ''; $partialSince = $null
            if ($noticeKind -in @('limit', 'captcha')) {
                $wk = $noticeKind + '|' + $noticeText
                if (-not $warnedCompletedNotice.ContainsKey($wk)) {
                    $warnedCompletedNotice[$wk] = $true
                    Write-YakuLog ("Wait-YakuCopilotReply: marker-terminated reply present alongside notice kind=$noticeKind (continuing)") 'WARN'
                }
            }
            if ($body.Length -eq $lastLen -and [string]::Equals($body, $lastBody, [StringComparison]::Ordinal)) {
                $stable++
            } else {
                $stable = 0
                $lastLen = $body.Length
                $lastBody = $body
                $bodyStableSince = [DateTime]::UtcNow
                $bodyStableJumpBase = [double]$dl.JumpSeconds
            }
            if (-not $isGen -and $stable -ge 1) { return [string]$r.text }
            if ($isGen -and $StableAcceptSeconds -gt 0 -and $null -ne $bodyStableSince) {
                $stableElapsed = (([DateTime]::UtcNow - $bodyStableSince).TotalSeconds - ([double]$dl.JumpSeconds - $bodyStableJumpBase))
                if ($stableElapsed -ge $StableAcceptSeconds) {
                    Write-YakuLog ("Wait-YakuCopilotReply: accepting stable marker-terminated reply despite generating=true (stableSec=$([Math]::Round($stableElapsed,1)) len=$($body.Length))") 'WARN'
                    if ([bool]$r.stop) { & $tryStop }
                    return [string]$r.text
                }
            }
            continue
        }
        $stable = 0; $lastLen = -1; $lastBody = ''; $bodyStableSince = $null

        # 2) 異常バナー検知（マーカー付き本文が未到達の場合のみ）
        if ($noticeKind -eq 'captcha') {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_CAPTCHA' -Message 'Copilot 画面でセキュリティ確認が求められています。Edge ウィンドウで手動確認してから再試行してください。' -Detail $noticeText)
        }
        if ($noticeKind -eq 'limit') {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_LIMIT' -Message 'Copilot の利用上限に達したため中断しました。時間を空けてから再試行してください。' -Detail $noticeText)
        }
        if (-not $isGen -and $noticeKind -eq 'busy') {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_BUSY' -Message 'Copilot が混雑しているため応答を得られませんでした。少し待ってから再試行してください。' -Detail $noticeText)
        }
        if (-not $isGen -and $noticeKind -eq 'error') {
            throw (New-YakuCodedException -Code 'ERR_COPILOT_ERROR' -Message 'Copilot 画面でエラーが表示されました。' -Detail $noticeText)
        }
        # 3) 途中停止の早期打ち切り（生成中でなく進捗なし・本文が IncompleteStopSeconds 秒不変・終端マーカー無し。R2-02）
        if (-not $isGen -and -not $hasProg -and $hasText -and $IncompleteStopSeconds -gt 0) {
            $curReplyText = [string]$r.text
            if ($null -ne $partialSince -and [string]::Equals($curReplyText, $partialText, [StringComparison]::Ordinal)) {
                $partialElapsed = (([DateTime]::UtcNow - $partialSince).TotalSeconds - ([double]$dl.JumpSeconds - $partialJumpBase))
                if ($partialElapsed -ge $IncompleteStopSeconds) {
                    Write-YakuLog ("Wait-YakuCopilotReply: incomplete reply stopped without end marker (unchangedSec=$([Math]::Round($partialElapsed,1)) len=$($curReplyText.Length))") 'WARN'
                    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答が終端マーカーなしで停止しました。' -Detail 'incomplete_output_stopped')
                }
            } else {
                $partialText = $curReplyText
                $partialSince = [DateTime]::UtcNow
                $partialJumpBase = [double]$dl.JumpSeconds
            }
        } else {
            $partialText = ''; $partialSince = $null
        }
        if (-not $everStarted -and -not $isGen -and -not $hasProg -and -not $hasText -and $NoStartSeconds -gt 0) {
            $elapsed = (([DateTime]::UtcNow - $noStartUtc).TotalSeconds - [double]$dl.JumpSeconds)
            if ($elapsed -ge $NoStartSeconds) {
                throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答開始が確認できませんでした（初動無応答）。')
            }
        }
    }
    & $tryStop
    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答が時間内に完了しませんでした。')
}

function Send-YakuCopilotPrompt {
    <#
      送信ボタンを押す。貼り付け直後は Copilot 側の入力検証が終わるまで送信ボタンが disabled のことがあるため、
      disabled の間は 250ms 間隔で最大 3 秒待って押し直す（ボタン自体が無い場合は待たない）。
      -VerifySend 指定時はクリック後に「入力欄が空／ユーザー発言増／生成中・進捗出現」を確認し、
      未成立時は再試行前に L.state()・入力欄本文を再検証し、安全に再試行できる場合のみ送信ボタンを探し直して 1 回押す（X92-05）。
    #>
    param(
        [string]$WsUrl,
        $Selectors,
        [int]$MaxWaitMs = 3000,
        [int]$IntervalMs = 250,
        [scriptblock]$Invoker = $null,
        [switch]$VerifySend,
        [int]$ConfirmWaitMs = 4000,
        [int]$BeforeUserTurns = -1,
        [AllowNull()][string]$ExpectedPrompt = ''
    )
    $customInvoker = ($null -ne $Invoker)
    if ($null -eq $Invoker) { $Invoker = { param($w, $s) Invoke-YakuCopilotDom -WsUrl $w -Call 'L.send(false)' -Selectors $s } }
    $sent = & $Invoker $WsUrl $Selectors
    $waited = 0
    while ($null -ne $sent -and -not [bool]$sent.ok -and [bool]$sent.disabled -and $waited -lt $MaxWaitMs) {
        Start-Sleep -Milliseconds $IntervalMs
        $waited += $IntervalMs
        $sent = & $Invoker $WsUrl $Selectors
    }
    if ($null -eq $sent) { return [pscustomobject]@{ ok = $false; label = ''; disabled = $false; waitedMs = $waited } }
    $sent | Add-Member -NotePropertyName 'waitedMs' -NotePropertyValue $waited -Force
    if (-not $VerifySend -or $customInvoker -or -not [bool]$sent.ok) { return $sent }

    $isStateConfirmed = {
        param($st)
        if ($null -eq $st) { return $false }
        $uTurns = if ($st.PSObject.Properties.Name -contains 'userTurns') { [int]$st.userTurns } else { 0 }
        $isGen = [bool]$st.stop -or (($st.PSObject.Properties.Name -contains 'generating') -and [bool]$st.generating)
        $hasProg = ($st.PSObject.Properties.Name -contains 'progress') -and [bool]$st.progress
        return ([bool]$st.composerEmpty -or ($BeforeUserTurns -ge 0 -and $uTurns -gt $BeforeUserTurns) -or $isGen -or $hasProg)
    }
    $waitConfirmed = {
        param([int]$Ms)
        $dl = New-YakuDeadline -Seconds ([Math]::Max(0.5, $Ms / 1000.0))
        while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
            Start-Sleep -Milliseconds 250
            try {
                $st = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors -TimeoutSeconds 10
                if (& $isStateConfirmed $st) { return $true }
            } catch { continue }
        }
        return $false
    }
    if (& $waitConfirmed $ConfirmWaitMs) {
        $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $true -Force
        return $sent
    }

    # X92-05：再試行前に現在状態と入力欄本文を確認する。読めない／送信済み／入力欄不一致なら再試行しない。
    $preState = $null
    try { $preState = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors -TimeoutSeconds 10 } catch { $preState = $null }
    if ($null -eq $preState) {
        Write-YakuLog 'Send-YakuCopilotPrompt: state unreadable before retry; skipping retry to avoid duplicate/stop click' 'WARN'
        $sent.ok = $false
        $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $false -Force
        $sent | Add-Member -NotePropertyName 'retried' -NotePropertyValue $false -Force
        $sent | Add-Member -NotePropertyName 'reason' -NotePropertyValue 'send_not_confirmed' -Force
        return $sent
    }
    if (& $isStateConfirmed $preState) {
        $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $true -Force
        $sent | Add-Member -NotePropertyName 'retried' -NotePropertyValue $false -Force
        return $sent
    }
    if (-not [string]::IsNullOrEmpty($ExpectedPrompt)) {
        $curText = $null
        try { $curText = [string](Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.readText()' -Selectors $Selectors -TimeoutSeconds 10) } catch { $curText = $null }
        if ($null -eq $curText -or -not (Test-YakuPromptMatch -Expected $ExpectedPrompt -Actual $curText)) {
            Write-YakuLog 'Send-YakuCopilotPrompt: composer text does not match expected prompt before retry; skipping retry' 'WARN'
            $sent.ok = $false
            $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $false -Force
            $sent | Add-Member -NotePropertyName 'retried' -NotePropertyValue $false -Force
            $sent | Add-Member -NotePropertyName 'reason' -NotePropertyValue 'send_not_confirmed' -Force
            return $sent
        }
    }

    # 再試行は必ずラベルで送信ボタンを探し直し、座標を使う場合は elementFromPoint（hitOk）を検証する。
    Write-YakuLog 'Send-YakuCopilotPrompt: first click not confirmed; re-locating send button and retrying once' 'WARN'
    $didRetry = $false
    try {
        $rt = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.send(true)' -Selectors $Selectors -TimeoutSeconds 10
        if ($null -ne $rt -and [bool]$rt.ok) {
            $hitOk = ($rt.PSObject.Properties.Name -contains 'hitOk') -and [bool]$rt.hitOk
            $hasCoord = ($rt.PSObject.Properties.Name -contains 'inTop') -and [bool]$rt.inTop -and $hitOk -and ([double]$rt.x -gt 0) -and ([double]$rt.y -gt 0)
            if ($hasCoord) {
                $ws = Connect-YakuWebSocket -Url $WsUrl -TimeoutSeconds 10
                try {
                    $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Input.dispatchMouseEvent' -Params @{ type = 'mousePressed'; x = [double]$rt.x; y = [double]$rt.y; button = 'left'; clickCount = 1 } -TimeoutSeconds 10
                    $null = Invoke-YakuCdpOnSocket -WebSocket $ws -Method 'Input.dispatchMouseEvent' -Params @{ type = 'mouseReleased'; x = [double]$rt.x; y = [double]$rt.y; button = 'left'; clickCount = 1 } -TimeoutSeconds 10
                    $didRetry = $true
                } finally { try { $ws.Dispose() } catch {} }
            } else {
                $r2 = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.send(false)' -Selectors $Selectors -TimeoutSeconds 10
                $didRetry = ($null -ne $r2 -and [bool]$r2.ok)
            }
        }
    } catch {}
    if ($didRetry -and (& $waitConfirmed $ConfirmWaitMs)) {
        $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $true -Force
        $sent | Add-Member -NotePropertyName 'retried' -NotePropertyValue $true -Force
        return $sent
    }
    $sent.ok = $false
    $sent | Add-Member -NotePropertyName 'confirmed' -NotePropertyValue $false -Force
    $sent | Add-Member -NotePropertyName 'retried' -NotePropertyValue $didRetry -Force
    $sent | Add-Member -NotePropertyName 'reason' -NotePropertyValue 'send_not_confirmed' -Force
    return $sent
}

function Invoke-YakuCopilotTurn {
    param(
        [string]$Prompt,
        [string]$RequestId,
        [int]$TimeoutSeconds = 240,
        [scriptblock]$ShouldCancel = $null,
        [int]$Port = (Get-YakuCdpPort),
        [int]$NoStartSeconds = 60,
        [int]$StableAcceptSeconds = 30,
        [int]$IncompleteStopSeconds = 45
    )
    $sel = Get-YakuSelectors
    if (-not (Start-YakuCopilotEdge -Port $Port -Selectors $sel)) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 用の Edge を起動できませんでした。') }
    $target = Select-YakuCopilotTarget -Port $Port -Selectors $sel
    if ($null -eq $target) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot のタブが見つかりません。') }
    $targetId = [string]$target.id
    $ws = [string]$target.webSocketDebuggerUrl
    $st = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
    if ($st.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
    if (-not $st.allowed) {
        $null = Invoke-YakuCdpNavigate -WsUrl $ws -Url ([string]$sel.entryUrl) -TimeoutSeconds 30
        $dl = New-YakuDeadline -Seconds 20
        $ready = $false
        while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
            if ($ShouldCancel -and (& $ShouldCancel)) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
            Start-Sleep -Milliseconds 500
            try {
                $st = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
                if ($st.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
                if ($st.allowed) {
                    Assert-YakuCopilotNoBlockingNotice -State $st -Kinds @('captcha')
                    if ($st.composer) { $ready = $true; break }
                }
            } catch {
                $ec = Get-YakuErrorCode $_
                if ($ec -in @('ERR_COPILOT_SIGNIN_REQUIRED', 'ERR_COPILOT_CAPTCHA')) { throw }
            }
        }
        if (-not $ready) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面の読み込みが完了しませんでした。') }
    } else {
        # R3-01：新しいチャットを確立する前は CAPTCHA／セキュリティ確認（吹き出しの外）だけを確認し、検知したら画面を操作せず中断する。
        # 上限はここでは判定しない（前の会話に残った通知で毎回止まり、新しいチャットを一度も開けなくなるのを防ぐ）。
        Assert-YakuCopilotNoBlockingNotice -State $st -Kinds @('captcha')
    }
    try {
        $fresh = Invoke-YakuCopilotFreshChat -WsUrl $ws -Selectors $sel
    } catch {
        # 新しいチャットを開けなかった場合のみ、画面に出ている上限／CAPTCHA（吹き出しの外）を優先して知らせる。
        if ((Get-YakuErrorCode $_) -eq 'ERR_COPILOT_UNREACHABLE') {
            $stFail = $null
            try { $stFail = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel } catch { $stFail = $null }
            if ($null -ne $stFail) { Assert-YakuCopilotNoBlockingNotice -State $stFail }
        }
        throw
    }
    Write-YakuLog ("Copilot fresh chat: " + [string]$fresh.action)
    # 新しいチャット確立後（会話 0 件）の入力直前：信頼オリジン＋上限／CAPTCHA を確認（TOCTOU / R2-01 / R3-01）
    $stBefore = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
    if ($stBefore.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
    if (-not $stBefore.allowed) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '入力前に Copilot 以外の画面へ遷移したため中止しました。') }
    Assert-YakuCopilotNoBlockingNotice -State $stBefore
    if (-not (Set-YakuCopilotPrompt -WsUrl $ws -Prompt $Prompt -Selectors $sel)) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '入力欄へ文章を入れられませんでした。') }
    # 送信直前の信頼オリジン＋limit/captcha 再確認＋送信前ユーザー発言数・既存 busy/error notice 基準の記録（R2-01）
    $stSend = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
    if ($stSend.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
    if (-not $stSend.allowed) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '送信前に Copilot 以外の画面へ遷移したため中止しました。') }
    Assert-YakuCopilotNoBlockingNotice -State $stSend
    $beforeUserTurns = if ($stSend.PSObject.Properties.Name -contains 'userTurns') { [int]$stSend.userTurns } else { -1 }
    $beforeAssistantTurns = if ($stSend.PSObject.Properties.Name -contains 'assistantTurns') { [Math]::Max(0, [int]$stSend.assistantTurns) } else { 0 }
    $baselineNotices = @()
    if ($stSend.PSObject.Properties.Name -contains 'notices' -and $null -ne $stSend.notices) {
        $baselineNotices = @($stSend.notices | Where-Object { $null -ne $_ -and ([string]$_.kind -in @('busy', 'error')) } | ForEach-Object { ([string]$_.kind) + '|' + ([string]$_.text) })
    }
    $sent = Send-YakuCopilotPrompt -WsUrl $ws -Selectors $sel -VerifySend -BeforeUserTurns $beforeUserTurns -ExpectedPrompt $Prompt
    if (-not $sent.ok) {
        $msg = if (($sent.PSObject.Properties.Name -contains 'reason') -and [string]$sent.reason -eq 'send_not_confirmed') { '送信の成立を確認できませんでした。' } else { '送信ボタンが見つかりません。' }
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message $msg)
    }
    return (Wait-YakuCopilotReply -WsUrl $ws -RequestId $RequestId -Selectors $sel -TimeoutSeconds $TimeoutSeconds -ShouldCancel $ShouldCancel -NoStartSeconds $NoStartSeconds -StableAcceptSeconds $StableAcceptSeconds -IncompleteStopSeconds $IncompleteStopSeconds -SentPrompt $Prompt -Port $Port -TargetId $targetId -BaselineNotices $baselineNotices -MinAssistantTurn $beforeAssistantTurns)
}

function Get-YakuCopilotStatus {
    # /api/health 用。ready | launching | signin_required | error（モック時は mock）。
    # 状態確認では /json/new を呼ばない（外部 IdP・MFA の途中に 10 秒周期でタブが増えるのを防ぐ）。
    param([switch]$NoLaunch)
    try {
        $sel = Get-YakuSelectors
        $port = Get-YakuCdpPort
        if (-not (Test-YakuCdpAlive -Port $port)) {
            if ($NoLaunch) { return @{ state = 'launching'; message = '接続を確認中…' } }
            if (-not (Start-YakuCopilotEdge -Port $port -Selectors $sel)) { return @{ state = 'error'; message = '接続エラー' } }
        }
        $t = Select-YakuCopilotTarget -Port $port -Selectors $sel -NoCreate
        if ($null -eq $t) { return @{ state = 'launching'; message = '接続を確認中…' } }
        if (Test-YakuAuthUrl -Url ([string]$t.url) -Selectors $sel) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        $st = Get-YakuCopilotPageState -WsUrl ([string]$t.webSocketDebuggerUrl) -Selectors $sel
        if ($st.signinRequired) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        if ($st.allowed -and $st.composer) { return @{ state = 'ready'; message = '準備完了' } }
        # Copilot 以外のページ（社内 IdP・MFA 画面など）に居る＝サインイン操作の途中。
        if (-not $st.allowed -and [string]$t.url -match '^(?i)https?://' -and -not (Test-YakuCopilotTargetCandidate -Target $t -Selectors $sel)) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        return @{ state = 'launching'; message = '接続を確認中…' }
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

function Invoke-YakuCopilotSignin {
    <#
      POST /api/copilot/signin 本体。翻訳ターン・状態監視と同じ CopilotGate の中で Edge を前面表示し、
      実測した状態を $Shared.Copilot と応答の両方に同じ値で設定する。Edge を起動できなければ error。
    #>
    param($Shared, [int]$GateTimeoutMs = 15000)
    $gate = $null
    if ($null -ne $Shared -and $Shared.ContainsKey('CopilotGate')) { $gate = $Shared.CopilotGate }
    $acquired = $true
    if ($null -ne $gate) { $acquired = $gate.Wait($GateTimeoutMs) }
    if (-not $acquired) {
        # 翻訳ターンが Copilot を使用中。状態は変えずに現在値を返す。
        $cur = $Shared.Copilot
        return @{ state = [string]$cur.state; message = [string]$cur.message }
    }
    try {
        if (-not (Start-YakuCopilotEdge -Show)) {
            $st = @{ state = 'error'; message = 'Copilot 用の Edge を起動できませんでした。' }
        } else {
            $null = Show-YakuCopilotEdgeWindow
            $st = Get-YakuCopilotStatus -NoLaunch
            if ([string]$st.state -eq 'signin_required') { $st = @{ state = 'signin_required'; message = 'Edge ウィンドウでサインインしてください' } }
        }
        if ($null -ne $Shared) { $Shared.Copilot = $st }
        return $st
    } finally { if ($null -ne $gate) { [void]$gate.Release() } }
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
      1 ターン送受信。実 Copilot は「チャットリセット → 再送 → Edge CDP 再接続」の最大 3 回で打ち切り、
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
    $noStartSec = 60
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'noStartTimeoutSeconds') {
        $parsedNs = 0
        if ([int]::TryParse([string]$cfg.noStartTimeoutSeconds, [ref]$parsedNs) -and $parsedNs -ge 0) { $noStartSec = $parsedNs }
    }
    $stableAcceptSec = 30
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'responseStableAcceptSeconds') {
        $parsedSa = 0
        if ([int]::TryParse([string]$cfg.responseStableAcceptSeconds, [ref]$parsedSa) -and $parsedSa -ge 0) { $stableAcceptSec = $parsedSa }
    }
    $incompleteStopSec = 45
    if ($null -ne $cfg -and $cfg.PSObject.Properties.Name -contains 'incompleteStopTimeoutSeconds') {
        $parsedIs = 0
        if ([int]::TryParse([string]$cfg.incompleteStopTimeoutSeconds, [ref]$parsedIs) -and $parsedIs -ge 0) { $incompleteStopSec = $parsedIs }
    }
    $port = Get-YakuCdpPort -Config $cfg
    $gate = $null
    if ($null -ne $Shared -and $Shared.ContainsKey('CopilotGate')) { $gate = $Shared.CopilotGate }
    if ($null -ne $gate) { $null = $gate.Wait() }
    try {
        $lastErr = $null
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            if ($ShouldCancel -and (& $ShouldCancel)) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
            try {
                $r = Invoke-YakuCopilotTurn -Prompt $Prompt -RequestId $RequestId -TimeoutSeconds $timeout -ShouldCancel $ShouldCancel -Port $port -NoStartSeconds $noStartSec -StableAcceptSeconds $stableAcceptSec -IncompleteStopSeconds $incompleteStopSec
                if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'ready'; message = '準備完了' } }
                return $r
            } catch {
                $lastErr = $_
                $code = Get-YakuErrorCode $_
                Write-YakuLog ("Copilot turn failed attempt=$attempt code=$code " + $_.Exception.Message) 'WARN'
                if ($code -eq 'ERR_COPILOT_SIGNIN_REQUIRED') {
                    if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'signin_required'; message = 'サインインが必要です' } }
                    throw
                }
                if ($code -eq 'ERR_COPILOT_LIMIT') {
                    if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = 'Copilot の利用上限に達しました' } }
                    throw
                }
                if ($code -eq 'ERR_COPILOT_CAPTCHA') {
                    if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = 'Copilot 画面でセキュリティ確認が必要です' } }
                    throw
                }
                if ($code -eq 'ERR_JOB_CANCELLED') { throw }
                if ($attempt -eq 3) { break }
                if ($attempt -eq 2) { try { Stop-YakuCopilotEdge -Port $port; Start-Sleep -Seconds 2 } catch {} }
            }
        }
        $lastCode = if ($null -ne $lastErr) { Get-YakuErrorCode $lastErr } else { '' }
        if ($lastCode -in @('ERR_COPILOT_BUSY', 'ERR_COPILOT_ERROR')) {
            $lastMsg = [string]$lastErr.Exception.Data['YakuMessage']
            if ([string]::IsNullOrWhiteSpace($lastMsg)) { $lastMsg = 'Copilot との通信でエラーが発生しました。' }
            if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = $lastMsg } }
            throw $lastErr
        }
        if ($lastCode -eq 'ERR_COPILOT_UNREACHABLE' -and $null -ne $lastErr -and [string]$lastErr.Exception.Data['YakuDetail'] -eq 'temp_chat_active') {
            $tcMsg = [string]$lastErr.Exception.Data['YakuMessage']
            if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = $tcMsg } }
            throw $lastErr
        }
        if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = '接続エラー' } }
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
    $parsed = & $runTurn $Batch @()
    if (-not $parsed.FramingOk -and $Batch.Count -gt 1) {
        $half = [int][Math]::Ceiling($Batch.Count / 2)
        $failed = New-Object System.Collections.Generic.List[object]
        foreach ($part in @(@($Batch[0..($half - 1)]), @($Batch[$half..($Batch.Count - 1)]))) {
            $p = & $runTurn $part @()
            foreach ($f in (& $evaluate $p $part 1)) { $failed.Add($f) }
        }
    } else { $failed = & $evaluate $parsed $Batch 1 }
    # Attempt 2：失敗理由つきミニバッチ（最大 10 件）
    $f2 = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $failed.Count; $i += 10) {
        $chunk = @($failed[$i..([Math]::Min($i + 9, $failed.Count - 1))])
        $p = & $runTurn @($chunk | ForEach-Object { $_.Item }) @($chunk | ForEach-Object { $_.Reason })
        foreach ($f in (& $evaluate $p @($chunk | ForEach-Object { $_.Item }) 2)) {
            $prev = $chunk | Where-Object { [string]$_.Item.Id -eq [string]$f.Item.Id } | Select-Object -First 1
            if ($null -eq $f.Audit -and $null -ne $prev.Audit) { $f = $prev }
            $f2.Add($f)
        }
    }
    # Attempt 3：シートあたり最大 5 件の単一リトライ
    $final = New-Object System.Collections.Generic.List[object]
    foreach ($f in $f2) {
        $gk = [string]$f.Item.GroupKey
        if (-not $SingleRetryBudget.ContainsKey($gk)) { $SingleRetryBudget[$gk] = 5 }
        if ([int]$SingleRetryBudget[$gk] -le 0) { $final.Add($f); continue }
        $SingleRetryBudget[$gk] = [int]$SingleRetryBudget[$gk] - 1
        $p = & $runTurn @($f.Item) @($f.Reason)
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
    $applyFixes = {
        param($parsed, [object[]]$sub)
        $byId = @{}; foreach ($p in $sub) { $byId[[string]$p.Id] = $p }
        foreach ($id in @($parsed.Fixes.Keys)) {
            if (-not $byId.ContainsKey($id)) { continue }
            $p = $byId[$id]
            $fix = $parsed.Fixes[$id]
            $audit = Test-YakuTranslationAudit -MaskedSource $p.Masked -Translation $fix.Text -Direction $Direction -StyleIds @($p.StyleIds)
            if (-not $audit.Ok) {
                $rid2 = New-YakuRequestId
                $raw2 = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs @($p) -RequestId $rid2) -RequestId $rid2 -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
                $parsed2 = ConvertFrom-YakuAuditResponse -Text $raw2 -RequestId $rid2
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
        $rid = New-YakuRequestId
        $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs $b -RequestId $rid) -RequestId $rid -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
        $parsed = ConvertFrom-YakuAuditResponse -Text $raw -RequestId $rid
        if ($parsed.FramingOk) {
            & $applyFixes $parsed $b
            continue
        }
        if ($b.Count -gt 1) {
            $half = [int][Math]::Ceiling($b.Count / 2)
            foreach ($part in @(@($b[0..($half - 1)]), @($b[$half..($b.Count - 1)]))) {
                $ridH = New-YakuRequestId
                $rawH = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs $part -RequestId $ridH) -RequestId $ridH -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
                $parsedH = ConvertFrom-YakuAuditResponse -Text $rawH -RequestId $ridH
                if ($parsedH.FramingOk) { & $applyFixes $parsedH $part } else { & $flagUnverified $part }
            }
        } else {
            & $flagUnverified $b
        }
    }
    return $out
}
