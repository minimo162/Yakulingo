function Write-YakuEdgeLaunchLog {
    param([Parameter(Mandatory=$true)][string]$Message, [string]$Level = 'INFO')
    if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) {
        Write-YakuLog -Message $Message -Level $Level
        return
    }
    try {
        $path = Join-Path (Get-YakuSubDir 'logs') 'yakulingo.log'
        $line = '{0} [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level, $Message
        $mutex = New-Object System.Threading.Mutex($false, 'Local\YakuLingo-LogWrite')
        $locked = $false
        try {
            $locked = $mutex.WaitOne(3000)
            if ($locked) { Add-Content -LiteralPath $path -Value $line -Encoding UTF8 }
        } finally {
            if ($locked) { try { $mutex.ReleaseMutex() } catch {} }
            $mutex.Dispose()
        }
    } catch {}
}

function Get-YakuEdgePath {
    $roots = @(${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:LOCALAPPDATA) | Where-Object { $_ }
    $candidates = foreach ($root in $roots) { Join-Path $root 'Microsoft\Edge\Application\msedge.exe' }
    $candidates = @($candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) })
    if ($candidates.Count -gt 0) { return $candidates[0] }
    $cmd = Get-Command 'msedge.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    throw 'Microsoft Edge が見つかりません。Edge をインストールするか、PATH に msedge.exe を追加してください。'
}

function Get-YakuDevToolsVersion {
    param([int]$Port = 9433, [int]$TimeoutSec = 2)
    return Invoke-RestMethod -UseBasicParsing -Uri "http://127.0.0.1:$Port/json/version" -TimeoutSec $TimeoutSec
}

function Get-YakuCdpPort {
    param([AllowNull()]$Settings)
    $port = 9433
    try {
        if ($Settings -and ($Settings.PSObject.Properties.Name -contains 'edge_debug_port')) {
            $settingsPort = 0
            if ([int]::TryParse([string]$Settings.edge_debug_port, [ref]$settingsPort) -and $settingsPort -ge 1024 -and $settingsPort -le 65535) { $port = $settingsPort }
        }
    } catch {}
    if ($env:YAKULINGO_CDP_PORT) {
        $parsed = 0
        if ([int]::TryParse([string]$env:YAKULINGO_CDP_PORT, [ref]$parsed) -and $parsed -ge 1024 -and $parsed -le 65535) { $port = $parsed }
    }
    return $port
}

function Get-YakuCopilotUrl {
    param([AllowNull()]$Settings)
    $defaultUrl = 'https://m365.cloud.microsoft/chat/'
    $approved = if (Get-Command Get-YakuApprovedCopilotUrls -ErrorAction SilentlyContinue) {
        @(Get-YakuApprovedCopilotUrls)
    } else {
        @(
            'https://m365.cloud.microsoft/chat/',
            'https://m365.cloud.microsoft/home',
            'https://copilot.cloud.microsoft/chat/',
            'https://copilot.cloud.microsoft/home'
        )
    }
    $url = $defaultUrl
    try {
        if ($Settings -and ($Settings.PSObject.Properties.Name -contains 'copilot_url') -and -not [string]::IsNullOrWhiteSpace([string]$Settings.copilot_url)) {
            $url = [string]$Settings.copilot_url
        }
    } catch { $url = $defaultUrl }
    $matched = $false
    foreach ($allowed in $approved) {
        if ([string]::Equals($url, [string]$allowed, [System.StringComparison]::OrdinalIgnoreCase)) {
            $matched = $true
            break
        }
    }
    if (-not $matched) {
        throw 'Copilot接続先が承認済みURLではありません。'
    }
    return $url
}

function Wait-YakuDevTools {
    param([int]$Port = 9433, [int]$TimeoutSeconds = 20)
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        try {
            $null = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 2
            return $true
        } catch { Start-Sleep -Milliseconds 500 }
    }
    return $false
}

function ConvertTo-YakuEdgeWindowSize {
    param([AllowNull()][string]$Value)
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { $text = '1280,900' }
    if ([string]::Equals($text, 'none', [System.StringComparison]::OrdinalIgnoreCase)) {
        return [pscustomobject]@{ Enabled=$false; Width=0; Height=0; Canonical='none' }
    }
    $match = [regex]::Match($text, '^\s*(\d{3,5})\s*[,xX]\s*(\d{3,5})\s*$')
    if (-not $match.Success) {
        Write-YakuEdgeLaunchLog "Invalid edge_window_size was replaced with the default. value=$text" 'WARN'
        return [pscustomobject]@{ Enabled=$true; Width=1280; Height=900; Canonical='1280,900' }
    }
    $width = [Math]::Min(7680, [Math]::Max(800, [int]$match.Groups[1].Value))
    $height = [Math]::Min(4320, [Math]::Max(600, [int]$match.Groups[2].Value))
    return [pscustomobject]@{ Enabled=$true; Width=$width; Height=$height; Canonical="$width,$height" }
}

function Get-YakuEdgeProfileDir {
    if ($env:YAKULINGO_VERIFY_TIER -eq 'live' -and $env:YAKULINGO_VERIFY_PROFILE) {
        return $env:YAKULINGO_VERIFY_PROFILE
    }
    return (Join-Path (Get-YakuDataDir) 'edge-profile')
}

function Get-YakuEdgeLaunchSpec {
    param(
        [Parameter(Mandatory=$true)][int]$Port,
        [Parameter(Mandatory=$true)][string]$Url,
        [string]$WindowSize = '1280,900'
    )
    $edge = Get-YakuEdgePath
    $userData = Get-YakuEdgeProfileDir
    if (!(Test-Path -LiteralPath $userData)) { New-Item -ItemType Directory -Path $userData -Force | Out-Null }
    $quotedProfile = '"' + $userData.Replace('"','\"') + '"'
    $quotedUrl = '"' + $Url.Replace('"','\"') + '"'
    $window = ConvertTo-YakuEdgeWindowSize -Value $WindowSize
    $windowArgument = if ($window.Enabled) { " --window-size=$($window.Width),$($window.Height)" } else { '' }
    $arguments = "--remote-debugging-port=$Port --remote-debugging-address=127.0.0.1 --user-data-dir=$quotedProfile --no-first-run --no-default-browser-check --hide-crash-restore-bubble --disable-session-crashed-bubble --disable-background-timer-throttling --disable-backgrounding-occluded-windows --disable-renderer-backgrounding --disable-features=CalculateNativeWinOcclusion,msEdgeTranslate$windowArgument $quotedUrl"
    if ($env:YAKULINGO_VERIFY_TIER -eq 'live') {
        $arguments = '--window-position=-32000,-32000 ' + $arguments
    }
    return [pscustomobject]@{ EdgePath=$edge; UserDataDir=$userData; Arguments=$arguments; Port=$Port; Url=$Url; WindowSize=$window }
}

function Remove-YakuCdpOwnershipFileCache {
    try {
        $path = Join-Path (Get-YakuSubDir 'runtime') 'cdp-ownership.json'
        if (Test-Path -LiteralPath $path -PathType Leaf) { Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue }
    } catch {}
}

function Stop-YakuCopilotEdgeProfile {
    param([Parameter(Mandatory=$true)][string]$UserDataDir)
    try { if (Get-Command Clear-YakuCdpSocketCache -ErrorAction SilentlyContinue) { $null = Clear-YakuCdpSocketCache } } catch {}
    try { $script:YakuCdpOwnershipCache = $null } catch {}
    try { $script:YakuCopilotTargetCache = $null } catch {}
    try { Remove-YakuCdpOwnershipFileCache } catch {}
    try {
        $targetCachePath = Join-Path (Get-YakuSubDir 'runtime') 'cdp-copilot-target.json'
        if (Test-Path -LiteralPath $targetCachePath -PathType Leaf) { Remove-Item -LiteralPath $targetCachePath -Force -ErrorAction SilentlyContinue }
    } catch {}
    $stopped = 0
    try {
        if ($env:OS -and $env:OS -notlike '*Windows*') { return 0 }
        $matches = @()
        try {
            $matches = @(Get-CimInstance Win32_Process -Filter "Name = 'msedge.exe'" -ErrorAction SilentlyContinue | Where-Object {
                $_.CommandLine -and ($_.CommandLine.IndexOf($UserDataDir, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
            })
        } catch { $matches = @() }
        foreach ($proc in $matches) {
            try {
                Write-YakuEdgeLaunchLog "Stopping stale YakuLingo Edge process. pid=$($proc.ProcessId)" 'INFO'
                Stop-Process -Id $proc.ProcessId -Force -ErrorAction Stop
                $stopped++
            } catch {}
        }
    } catch {
        Write-YakuEdgeLaunchLog "Stop-YakuCopilotEdgeProfile failed: $($_.Exception.Message)" 'DEBUG'
    }
    return [int]$stopped
}

function Start-YakuEdgeLaunch {
    param(
        [Parameter(Mandatory=$true)][int]$Port,
        [Parameter(Mandatory=$true)][string]$Url,
        [string]$DisplayMode = 'foreground',
        [string]$WindowSize = '1280,900',
        [switch]$NoWait,
        [int]$WaitForReadySeconds = 30
    )
    $spec = Get-YakuEdgeLaunchSpec -Port $Port -Url $Url -WindowSize $WindowSize
    $alreadyReachable = $false
    try { $null = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 1; $alreadyReachable = $true } catch { $alreadyReachable = $false }
    if ($alreadyReachable) {
        return [pscustomobject]@{ Ready=$true; Started=$false; AlreadyReachable=$true; ProcessId=0; Spec=$spec }
    }

    $inProgress = $script:YakuEdgeLaunchInProgress
    if ($inProgress -and [int]$inProgress.Port -eq $Port -and
        [string]::Equals([string]$inProgress.UserDataDir, [string]$spec.UserDataDir, [System.StringComparison]::OrdinalIgnoreCase)) {
        if ($NoWait) { return [pscustomobject]@{ Ready=$false; Started=$false; AlreadyReachable=$false; ProcessId=[int]$inProgress.ProcessId; Spec=$spec } }
        if (Wait-YakuDevTools -Port $Port -TimeoutSeconds $WaitForReadySeconds) {
            return [pscustomobject]@{ Ready=$true; Started=$false; AlreadyReachable=$false; ProcessId=[int]$inProgress.ProcessId; Spec=$spec }
        }
    }

    # W1: avoid the expensive WMI profile scan when no Edge process exists.
    $hasAnyEdge = (@(Get-Process -Name 'msedge' -ErrorAction SilentlyContinue).Count -gt 0)
    $stopped = 0
    if ($hasAnyEdge) { $stopped = Stop-YakuCopilotEdgeProfile -UserDataDir $spec.UserDataDir }
    if ($stopped -gt 0) { Start-Sleep -Milliseconds 700 }

    Write-YakuEdgeLaunchLog "Starting Edge. port=$Port display=$DisplayMode" 'INFO'
    $process = Start-Process -FilePath $spec.EdgePath -ArgumentList $spec.Arguments -PassThru
    $script:YakuEdgeLaunchInProgress = [pscustomobject]@{ Port=$Port; UserDataDir=$spec.UserDataDir; ProcessId=[int]$process.Id; StartedAt=(Get-Date) }
    if ($spec.WindowSize.Enabled) { $script:YakuEdgeNeedsWindowNormalization = [pscustomobject]@{ Port=$Port; WindowSize=$spec.WindowSize; ProcessId=[int]$process.Id } }
    if ($NoWait) {
        return [pscustomobject]@{ Ready=$false; Started=$true; AlreadyReachable=$false; ProcessId=[int]$process.Id; Spec=$spec }
    }
    if (Wait-YakuDevTools -Port $Port -TimeoutSeconds $WaitForReadySeconds) {
        return [pscustomobject]@{ Ready=$true; Started=$true; AlreadyReachable=$false; ProcessId=[int]$process.Id; Spec=$spec }
    }

    Write-YakuEdgeLaunchLog 'Edge DevTools did not become reachable. Retrying after closing dedicated profile processes.' 'WARN'
    $null = Stop-YakuCopilotEdgeProfile -UserDataDir $spec.UserDataDir
    Start-Sleep -Seconds 2
    $retry = Start-Process -FilePath $spec.EdgePath -ArgumentList $spec.Arguments -PassThru
    $script:YakuEdgeLaunchInProgress = [pscustomobject]@{ Port=$Port; UserDataDir=$spec.UserDataDir; ProcessId=[int]$retry.Id; StartedAt=(Get-Date) }
    if ($spec.WindowSize.Enabled) { $script:YakuEdgeNeedsWindowNormalization = [pscustomobject]@{ Port=$Port; WindowSize=$spec.WindowSize; ProcessId=[int]$retry.Id } }
    $ready = Wait-YakuDevTools -Port $Port -TimeoutSeconds $WaitForReadySeconds
    return [pscustomobject]@{ Ready=[bool]$ready; Started=$true; AlreadyReachable=$false; ProcessId=[int]$retry.Id; Spec=$spec }
}
