<#
.SYNOPSIS
  Yakulingo V92.00 起動スクリプト（bootstrap.ps1 互換）。

.PARAMETER Port
  待ち受けポート。0 は空きポートを自動選択。
.PARAMETER NoBrowser
  UI 窓（Edge --app）を開かない。
.PARAMETER UseMockTranslator
  Copilot の代わりに決定論的なモック翻訳を使う（テスト用）。
.PARAMETER Admin
  bootstrap.ps1 互換のため受け付ける（V92.00 では無視して通常起動）。
#>
[CmdletBinding()]
param(
    [int]$Port = 0,
    [switch]$NoBrowser,
    [switch]$UseMockTranslator,
    [switch]$Admin
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}

$AppRoot = $PSScriptRoot
$global:YakuAppRoot = $AppRoot
foreach ($name in @('Paths', 'JobObject', 'Glossary', 'MaskAndUnits', 'Audit', 'CopilotClient', 'TextTsvPipeline', 'XlsxPipeline', 'ExcelJump', 'UiHost')) {
    . (Join-Path $AppRoot ("src\$name.ps1"))
}
Set-YakuAppRoot $AppRoot

function Write-YakuStartInfo { param([string]$Message) Write-Host "[Yakulingo] $Message" }

function Get-YakuStartupFiles {
    param([string]$Root)
    foreach ($entry in Get-ChildItem -LiteralPath $Root) {
        if (!$entry.PSIsContainer) { $entry }
        elseif ($entry.Name -ne '.takt') { Get-YakuStartupFiles $entry.FullName }
    }
}

function Test-YakuStartupIntegrity {
    # 全 .ps1 / prompts の UTF-8 BOM と PowerShell 構文を検査し、合格した内容の指紋をスタンプとして保存する。
    $files = @(Get-YakuStartupFiles $AppRoot | Where-Object { $_.Extension -eq '.ps1' -or ($_.Extension -eq '.txt' -and $_.DirectoryName -like '*\prompts') })
    $sb = New-Object System.Text.StringBuilder
    foreach ($f in ($files | Sort-Object FullName)) { [void]$sb.Append($f.FullName).Append('|').Append($f.Length).Append('|').Append($f.LastWriteTimeUtc.Ticks).Append(';') }
    $stampKey = Get-YakuBuildId
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $fp = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($sb.ToString())) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
    $stampPath = Join-Path (Get-YakuRuntimeDir) 'integrity.stamp'
    if ((Test-Path -LiteralPath $stampPath) -and ([IO.File]::ReadAllText($stampPath).Trim() -eq "$stampKey|$fp")) { return }
    foreach ($f in $files) {
        $b = [IO.File]::ReadAllBytes($f.FullName)
        if ($b.Length -lt 3 -or $b[0] -ne 0xEF -or $b[1] -ne 0xBB -or $b[2] -ne 0xBF) { throw "STARTUP_BOM_MISSING: UTF-8 BOM がありません: $($f.FullName)" }
        if ($f.Extension -eq '.ps1') {
            $tokens = $null; $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
            if ($errors.Count -gt 0) { throw "STARTUP_SYNTAX_ERROR: $($f.FullName): $($errors[0].Message)" }
        }
    }
    [IO.File]::WriteAllText($stampPath, "$stampKey|$fp")
}

function Get-YakuMutexName {
    # V91.60 Server.ps1 Enter-YakuSingleInstance と同一の名前（UserName|UserDomainName を大文字小文字そのままハッシュ）。
    # 同名ミューテックスで V91.60 ↔ V92.00 の二重起動を検知し、server.json 経由で引き継ぐ。
    $id = [Environment]::UserName + '|' + [Environment]::UserDomainName
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $hex = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($id)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
    # テスト用の退避データフォルダ（YAKULINGO_DATA_DIR）指定時だけ接尾辞を付けて実運用と分離する。
    $suffix = ''
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_DATA_DIR)) { $suffix = '-' + ((Get-YakuFileSha256Text ([string]$env:YAKULINGO_DATA_DIR)).Substring(0, 8)) }
    return ('Local\YakuLingo-' + $hex.Substring(0, 24) + $suffix)
}

function Get-YakuFileSha256Text {
    param([string]$Text)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text)) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
}

function Invoke-YakuLocalRequest {
    param([int]$Port, [string]$Method, [string]$Path, [string]$Token = '', [string]$Body = '{}', [int]$TimeoutMs = 4000)
    $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$Port$Path")
    $req.Method = $Method; $req.Timeout = $TimeoutMs; $req.Proxy = $null
    $req.ServicePoint.Expect100Continue = $false
    if ($Token) { $req.Headers.Add('X-Yaku-Session', $Token) }
    try {
        if ($Method -eq 'POST') {
            $req.Headers.Add('Origin', "http://127.0.0.1:$Port")
            # V91.60 の境界検査は Referer も同一オリジンを要求する。
            $req.Referer = "http://127.0.0.1:$Port/"
            $req.ContentType = 'application/json'
            $bytes = [Text.Encoding]::UTF8.GetBytes($Body)
            $req.ContentLength = $bytes.Length
            $rs = $req.GetRequestStream(); try { $rs.Write($bytes, 0, $bytes.Length) } finally { $rs.Close() }
        }
        $resp = $req.GetResponse()
        try { $sr = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8); return [pscustomobject]@{ Status = [int]$resp.StatusCode; Body = $sr.ReadToEnd() } } finally { $resp.Close() }
    } catch [System.Net.WebException] {
        if ($_.Exception.Response) { $r = $_.Exception.Response; $sr = New-Object IO.StreamReader($r.GetResponseStream()); return [pscustomobject]@{ Status = [int]$r.StatusCode; Body = $sr.ReadToEnd() } }
        return $null
    } catch {
        # 接続断・タイムアウト等は「応答なし」として扱う（引き継ぎ処理を例外で止めない）。
        return $null
    }
}

function Get-YakuInfoValue {
    # camelCase（V92.00）と snake_case（V91.60）の両方から値を取る。
    param($Object, [string[]]$Names)
    if ($null -eq $Object) { return $null }
    foreach ($n in $Names) {
        if ($Object.PSObject.Properties.Name -contains $n) {
            $v = $Object.$n
            if ($null -ne $v -and -not [string]::IsNullOrWhiteSpace([string]$v)) { return $v }
        }
    }
    return $null
}

function ConvertTo-YakuServerInfo {
    # server.json（V92.00 / V91.60 どちらの形式でも）を共通の形へ。
    param($Raw)
    if ($null -eq $Raw) { return $null }
    $port = 0
    $p = Get-YakuInfoValue $Raw @('port')
    if ($null -ne $p) { $port = [int]$p }
    $url = [string](Get-YakuInfoValue $Raw @('url'))
    if ($port -le 0 -and $url -match '^http://127\.0\.0\.1:(\d+)/?') { $port = [int]$Matches[1] }
    return [pscustomobject]@{
        Pid = [int](Get-YakuInfoValue $Raw @('pid'))
        Port = $port
        StartedAt = [string](Get-YakuInfoValue $Raw @('processStartedAt', 'processStartTimeUtc', 'process_started_at'))
        BuildId = [string](Get-YakuInfoValue $Raw @('buildId', 'build_id'))
        InstanceId = [string](Get-YakuInfoValue $Raw @('instanceId', 'instance_id'))
        Token = [string](Get-YakuInfoValue $Raw @('sessionToken', 'token', 'session_token'))
    }
}

function Test-YakuProcessStartMatch {
    # PID 再利用対策：記録された起動時刻と実プロセスの起動時刻の差が ±1.5 秒以内なら同一プロセス（V91.60 と同じ許容幅）。
    param([int]$ProcessId, [AllowNull()][string]$StartedAt)
    if ($ProcessId -le 0 -or [string]::IsNullOrWhiteSpace($StartedAt)) { return $false }
    try {
        $actual = (Get-Process -Id $ProcessId -ErrorAction Stop).StartTime.ToUniversalTime()
        $expected = [DateTime]::Parse($StartedAt, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
        return ([Math]::Abs(($actual - $expected).TotalSeconds) -le 1.5)
    } catch { return $false }
}

function Get-YakuLegacySessionToken {
    # 旧版 V91.60 は server.json に session_token を書かないため、トップ HTML の <meta name="yaku-session"> から取得する。
    param([int]$Port)
    $root = Invoke-YakuLocalRequest -Port $Port -Method 'GET' -Path '/'
    if ($null -ne $root -and $root.Status -eq 200 -and [string]$root.Body -match '<meta\s+name="yaku-session"\s+content="([^"]+)"') {
        return $Matches[1]
    }
    return ''
}

function Test-YakuLegacyWorking {
    param([int]$Port, [string]$Token)
    $rs = Invoke-YakuLocalRequest -Port $Port -Method 'GET' -Path '/api/ready-state' -Token $Token
    if ($null -ne $rs -and $rs.Status -eq 200) {
        try {
            $obj = $rs.Body | ConvertFrom-Json
            if ([string](Get-YakuInfoValue $obj @('mode')) -eq 'working') { return $true }
        } catch {}
    }
    return $false
}

function Invoke-YakuRemoteShutdown {
    # V92.00 の POST /api/shutdown → 200（停止）/ 409（翻訳中）。それ以外（V91.60 の 404/403 等）は旧来手順で POST /shutdown を送る。
    param([int]$Port, [string]$Token)
    $tok = [string]$Token
    if ([string]::IsNullOrWhiteSpace($tok)) {
        $tok = Get-YakuLegacySessionToken -Port $Port
        if (-not [string]::IsNullOrWhiteSpace($tok) -and (Test-YakuLegacyWorking -Port $Port -Token $tok)) {
            return [pscustomobject]@{ Status = 409; Body = 'working' }
        }
    }
    $sd = Invoke-YakuLocalRequest -Port $Port -Method 'POST' -Path '/api/shutdown' -Token $tok
    if ($null -ne $sd -and $sd.Status -in @(200, 409)) { return $sd }
    $legacy = Invoke-YakuLocalRequest -Port $Port -Method 'POST' -Path '/shutdown' -Token $tok
    if ($null -ne $legacy) { return $legacy }
    return $sd
}

function Invoke-YakuInstanceHandoff {
    # 二重起動：server.json の PID + 起動時刻（±1.5 秒）を照合し、同一版なら既存窓を前面化、別版（V91.60 含む）なら引き継ぐ。
    param([System.Threading.Mutex]$Mutex)
    $serverPath = Join-Path (Get-YakuRuntimeDir) 'server.json'
    $info = ConvertTo-YakuServerInfo (Read-YakuJsonFile -Path $serverPath)
    $alive = ($null -ne $info -and $info.Port -gt 0 -and (Test-YakuProcessStartMatch -ProcessId $info.Pid -StartedAt $info.StartedAt))
    $canForceFallback = $false
    if ($alive) {
        $inst = Invoke-YakuLocalRequest -Port $info.Port -Method 'GET' -Path '/api/instance'
        if ($null -ne $inst -and $inst.Status -eq 200) {
            $obj = $null; try { $obj = $inst.Body | ConvertFrom-Json } catch {}
            $remoteInst = [string](Get-YakuInfoValue $obj @('instanceId', 'instance_id'))
            if (-not [string]::IsNullOrWhiteSpace($info.InstanceId) -and -not [string]::IsNullOrWhiteSpace($remoteInst) -and $remoteInst -ne $info.InstanceId) {
                $alive = $false
            } else {
                $remoteBuild = [string](Get-YakuInfoValue $obj @('buildId', 'build_id'))
                if ($remoteBuild -eq (Get-YakuBuildId)) {
                    $null = Invoke-YakuLocalRequest -Port $info.Port -Method 'POST' -Path '/api/window/focus' -Token $info.Token
                    Write-YakuStartInfo '既に起動しています。表示中のウィンドウを前面に出しました。'
                    return 'exit'
                }
                $sd = Invoke-YakuRemoteShutdown -Port $info.Port -Token $info.Token
                if ($null -ne $sd -and $sd.Status -eq 409) { Write-YakuStartInfo '現在翻訳を実行中のため、完了後にアプリを閉じてから再起動してください。'; return 'exit' }
                $canForceFallback = ($null -eq $sd -or $sd.Status -ne 200)
            }
        } else {
            $sd = Invoke-YakuRemoteShutdown -Port $info.Port -Token $info.Token
            if ($null -ne $sd -and $sd.Status -eq 409) { Write-YakuStartInfo '現在翻訳を実行中のため、完了後にアプリを閉じてから再起動してください。'; return 'exit' }
            $canForceFallback = ($null -eq $sd -or $sd.Status -ne 200)
        }
    }
    try { if ($Mutex.WaitOne(5000)) { return 'continue' } } catch [System.Threading.AbandonedMutexException] { return 'continue' }
    if ($alive -and $canForceFallback -and (Test-YakuProcessStartMatch -ProcessId $info.Pid -StartedAt $info.StartedAt)) {
        try { Stop-Process -Id $info.Pid -Force -ErrorAction SilentlyContinue } catch {}
        try { if ($Mutex.WaitOne(3000)) { return 'continue' } } catch [System.Threading.AbandonedMutexException] { return 'continue' }
    }
    Write-YakuStartInfo '前の Yakulingo が終了しないため、起動を中止しました。'
    return 'exit'
}

function Start-YakuUiWindow {
    param([int]$Port)
    $profile = Join-Path (Get-YakuDataDir) 'ui-profile'
    $edgeArgs = @("--app=http://127.0.0.1:$Port/", "--user-data-dir=`"$profile`"", '--window-size=1120,760', '--no-first-run', '--disable-extensions', '--disable-features=Translate,msEdgeTranslate')
    try { return (Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList $edgeArgs -PassThru) } catch { Write-YakuStartInfo "画面を開けませんでした。ブラウザーで http://127.0.0.1:$Port/ を開いてください。"; return $null }
}

function Test-YakuUiProfileAlive {
    try {
        $list = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop | Where-Object { [string]$_.CommandLine -like '*ui-profile*' })
        return ($list.Count -gt 0)
    } catch { return $true }
}

# ---------------------------------------------------------------- main

if ($Admin) { Write-YakuStartInfo '管理者モードは V92.00 では使用しません。通常どおり起動します。' }
Test-YakuStartupIntegrity
Initialize-YakuOpenXml

$mutex = New-Object System.Threading.Mutex($false, (Get-YakuMutexName))
$owned = $false
try { $owned = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $owned = $true }
if (-not $owned) {
    if ((Invoke-YakuInstanceHandoff -Mutex $mutex) -eq 'exit') { $mutex.Dispose(); exit 0 }
}

$null = Initialize-YakuJobObject
try { Remove-YakuStaleWorkDirs } catch {}
$shared = New-YakuSharedState -AppRoot $AppRoot -UseMock:$UseMockTranslator
$serverPath = Join-Path (Get-YakuRuntimeDir) 'server.json'
$uiState = @{ Missing = 0; Started = $false }

$onStarted = {
    param($s)
    Write-YakuAtomicJson -Path $serverPath -Object (New-YakuServerInfoObject -Shared $s)
    Write-YakuStartInfo ("起動しました: http://127.0.0.1:{0}/  ({1}{2})" -f $s.Port, $s.BuildId, $(if ($s.UseMock) { ' / モック翻訳' } else { '' }))
    Write-YakuLog ("server started port=$($s.Port) build=$($s.BuildId) mock=$($s.UseMock)")
    Start-YakuCopilotMonitor -Shared $s
    if (-not $NoBrowser) { $null = Start-YakuUiWindow -Port $s.Port; $uiState.Started = $true }
}
$onTick = {
    param($s)
    if (-not $uiState.Started) { return }
    # UI 窓がすべて閉じられ、翻訳中でなければ終了する。
    if (Test-YakuUiProfileAlive) { $uiState.Missing = 0 } else { $uiState.Missing++ }
    if ($uiState.Missing -ge 3 -and -not (Test-YakuJobRunning -Shared $s)) { Write-YakuLog 'UI window closed; shutting down.'; $s.StopRequested = $true }
}

try {
    Start-YakuUiHost -Shared $shared -Port $Port -OnStarted $onStarted -OnTick $onTick
} finally {
    $shared.StopRequested = $true
    try { if (Test-Path -LiteralPath $serverPath) { $cur = Read-YakuJsonFile -Path $serverPath; if ($null -ne $cur -and [int]$cur.pid -eq $PID) { Remove-Item -LiteralPath $serverPath -Force } } } catch {}
    if (-not $shared.UseMock) { try { Stop-YakuCopilotEdge -Shared $shared } catch { Write-YakuLog $_.Exception.Message 'WARN' } }
    try { $mutex.ReleaseMutex() } catch {}
    $mutex.Dispose()
    Write-YakuStartInfo '終了しました。'
}
exit 0
