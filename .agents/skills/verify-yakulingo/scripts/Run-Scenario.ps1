param([Parameter(Mandatory)][string]$RunPath)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$run = Import-Clixml -LiteralPath $RunPath
function Close-LiveEdge {
    param($Run)

    $cachePath = Join-Path $Run.temp 'data\runtime\cdp-ownership.json'
    if (!(Test-Path -LiteralPath $cachePath -PathType Leaf)) { return }

    $owner = Get-Content -LiteralPath $cachePath -Raw -Encoding UTF8 | ConvertFrom-Json
    $edge = Get-Process -Id ([int]$owner.processId) -ErrorAction SilentlyContinue
    if (!$edge) { return }

    $port = [int]$owner.port
    if ($edge.ProcessName -ne 'msedge' -or $owner.userDataDir -ne $Run.liveProfile -or
        $edge.StartTime.ToUniversalTime().Ticks -ne [long]$owner.startTimeUtcTicks -or
        $edge.StartTime.ToUniversalTime() -lt $Run.start) {
        throw 'Live Edge ownership could not be verified'
    }
    $listener = @(Get-NetTCPConnection -State Listen -LocalPort $port -LocalAddress '127.0.0.1' |
        Where-Object OwningProcess -eq $edge.Id)
    if ($listener.Count -ne 1) { throw 'Live Edge does not own the loopback listener' }

    $version = Invoke-RestMethod -Uri "http://127.0.0.1:$port/json/version" -TimeoutSec 3
    $socketUri = [uri]$version.webSocketDebuggerUrl
    if ($socketUri.Scheme -ne 'ws' -or $socketUri.Host -ne '127.0.0.1' -or
        $socketUri.Port -ne $port -or $socketUri.AbsolutePath -notmatch '^/devtools/browser/[^/]+$') {
        throw 'Unexpected Live Edge browser socket'
    }

    $socket = [Net.WebSockets.ClientWebSocket]::new()
    $timeout = [Threading.CancellationTokenSource]::new(5000)
    try {
        $socket.ConnectAsync($socketUri, $timeout.Token).GetAwaiter().GetResult()
        $bytes = [Text.Encoding]::UTF8.GetBytes('{"id":1,"method":"Browser.close"}')
        $buffer = [ArraySegment[byte]]::new($bytes)
        $socket.SendAsync($buffer, [Net.WebSockets.WebSocketMessageType]::Text, $true, $timeout.Token).GetAwaiter().GetResult()
        if (!$edge.WaitForExit(8000)) { throw 'Live Edge did not exit after Browser.close' }
    } finally {
        $timeout.Dispose()
        $socket.Dispose()
    }
    Write-Output 'Live Edge exited after Browser.close'
}

$code = 20
try {
    Write-Output '01-Launch'
    . "$PSScriptRoot\steps\01-Launch.ps1" $run
    $code = 30
    Write-Output '03-Drive'
    . "$PSScriptRoot\steps\03-Drive.ps1" $run
    $code = 0
} catch {
    Write-Output ("Scenario failed: " + $_.Exception.Message)
} finally {
    if ($run.tier -eq 'live') {
        try { Close-LiveEdge $run }
        catch {
            Write-Output ('Live Edge cleanup failed: ' + $_.Exception.GetType().Name)
            if ($code -eq 0) { $code = 50 }
        }
    }
}
exit $code
