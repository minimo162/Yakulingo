function Test-YakuFullTextDiagnosticsEnabled {
    try { return ((Get-YakuDiagnosticsLevel) -eq 'full') } catch { return $false }
}

function Protect-YakuLogMessage {
    param([AllowNull()][string]$Message)
    $text = ([string]$Message).Replace("`r", ' ').Replace("`n", ' ')
    $level = Get-YakuDiagnosticsLevel
    if ($level -eq 'full') { return $text }
    # Quoted and JSON-like payloads are always masked, including standard mode.
    $text = [regex]::Replace($text, '\{.*\}', '{<redacted-json>}')
    $text = [regex]::Replace($text, "'[^']*'", "'<redacted>'")
    $contentKeys = 'source|result|translationPreview|bodyPreview|preview|previews|tail|input|output|file|url|title|profile|path|root|prompt|targets|sheet|address|cell|terms'
    $diagKeys = 'error|detail|message'
    $keys = if ($level -eq 'minimal') { $contentKeys + '|' + $diagKeys } else { $contentKeys }
    $text = [regex]::Replace($text, ('(?i)\b(' + $keys + ')=.*?(?=\s+\w+=|$)'), '$1=<redacted>')
    if ($text.Length -gt 1600) { $text = $text.Substring(0, 1600) + '...' }
    return $text
}

function Write-YakuLog {
    param(
        [Parameter(Mandatory=$true)][string]$Message,
        [string]$Level = 'INFO'
    )
    if (@('DEBUG','INFO','WARN','ERROR') -notcontains $Level) { $Level = 'INFO' }
    try {
        $dir = Get-YakuSubDir 'logs'
        $path = Join-Path $dir 'yakulingo.log'
        $safeMessage = Protect-YakuLogMessage -Message $Message
        $line = '{0} [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level, $safeMessage
        $mutex = New-Object System.Threading.Mutex($false, 'Local\YakuLingo-LogWrite')
        $locked = $false
        try {
            $locked = $mutex.WaitOne(3000)
            if (-not $locked) { return }
            if ((Test-Path -LiteralPath $path -PathType Leaf) -and (Get-Item -LiteralPath $path).Length -ge 5242880) {
                $archive = Join-Path $dir ('yakulingo-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + '.log')
                Move-Item -LiteralPath $path -Destination $archive -Force
            }
            Add-Content -LiteralPath $path -Value $line -Encoding UTF8
        } finally {
            if ($locked) { try { $mutex.ReleaseMutex() } catch {} }
            $mutex.Dispose()
        }
    } catch {}
}


function Invoke-YakuDiagnosticLogRotation {
    param([int]$RetentionDays = 1, [int]$MainLogRetentionDays = 30)
    try {
        $dir = Get-YakuSubDir 'logs'
        if (!(Test-Path -LiteralPath $dir -PathType Container)) { return }
        $cutoff = (Get-Date).AddDays(-[Math]::Max(1, $RetentionDays))
        $removed = 0
        foreach ($pattern in @('copilot-*-diagnostic-*.jsonl', 'copilot-*-diagnostic-*.txt')) {
            $files = @(Get-ChildItem -LiteralPath $dir -Filter $pattern -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $cutoff })
            foreach ($file in $files) {
                try { Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop; $removed++ } catch {}
            }
        }
        $mainCutoff = (Get-Date).AddDays(-[Math]::Max(1, $MainLogRetentionDays))
        foreach ($file in @(Get-ChildItem -LiteralPath $dir -Filter 'yakulingo-*.log' -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $mainCutoff })) {
            try { Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop; $removed++ } catch {}
        }
        if ($removed -gt 0) { Write-YakuLog "Diagnostic log rotation removed $removed file(s) older than $RetentionDays days." 'INFO' }
    } catch {
        try { Write-YakuLog "Diagnostic log rotation failed: $($_.Exception.Message)" 'WARN' } catch {}
    }
}

function ConvertTo-YakuCompactJson {
    param([AllowNull()][object]$Value)
    try { return ($Value | ConvertTo-Json -Depth 30 -Compress) } catch { return [string]$Value }
}

function ConvertTo-YakuShortLogLine {
    param(
        [AllowNull()][object]$Value,
        [int]$Max = 1200
    )
    try {
        $s = ConvertTo-YakuCompactJson $Value
        if ($s.Length -gt $Max) { return ($s.Substring(0, $Max) + '...') }
        return $s
    } catch {
        try { return [string]$Value } catch { return '' }
    }
}


function ConvertTo-YakuCdpResultObject {
    param(
        [AllowNull()]$Value,
        [string]$Context = ''
    )
    if ($null -eq $Value) {
        return [pscustomobject]@{ ok=$false; error='null-result'; context=$Context }
    }
    if ($Value -is [System.Collections.IDictionary] -or $Value -is [pscustomobject]) {
        return $Value
    }
    return [pscustomobject]@{ ok=$false; error=(ConvertTo-YakuSafeString -Value $Value); context=$Context }
}

function Get-YakuCopilotActionSummary {
    param([AllowNull()][object]$Result)
    if ($null -eq $Result) { return 'null' }
    $Result = ConvertTo-YakuCdpResultObject -Value $Result -Context 'Get-YakuCopilotActionSummary'
    try {
        $ok = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'ok' -Default '')
        $method = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'method' -Default '')
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'reason' -Default '')
        $logPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'logPath' -Default '')
        $promptLength = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'promptLength' -Default '')
        $afterLength = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'afterInsertInputTextLength' -Default '')
        $beforeLength = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'beforeInputTextLength' -Default '')
        $parts = New-Object System.Collections.Generic.List[string]
        if ($ok -ne '') { $parts.Add("ok=$ok") | Out-Null }
        if ($method -ne '') { $parts.Add("method=$method") | Out-Null }
        if ($reason -ne '') { $parts.Add("reason=$reason") | Out-Null }
        if ($promptLength -ne '') { $parts.Add("promptLength=$promptLength") | Out-Null }
        if ($afterLength -ne '') { $parts.Add("afterInputLength=$afterLength") | Out-Null }
        if ($beforeLength -ne '') { $parts.Add("beforeInputLength=$beforeLength") | Out-Null }
        if ($logPath -ne '') { $parts.Add("log=$logPath") | Out-Null }
        $summary = (($parts.ToArray()) -join ' ')
        if ([string]::IsNullOrWhiteSpace($summary)) { return (ConvertTo-YakuShortLogLine -Value $Result -Max 800) }
        return $summary
    } catch {
        return (ConvertTo-YakuShortLogLine -Value $Result -Max 800)
    }
}


function Get-YakuCopilotStateSummary {
    param([AllowNull()][object]$State)
    if ($null -eq $State) { $State = ConvertTo-YakuCdpResultObject -Value $null -Context 'Get-YakuCopilotStateSummary' }
    else { $State = ConvertTo-YakuCdpResultObject -Value $State -Context 'Get-YakuCopilotStateSummary' }
    try {
        $url = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'url' -Default '')
        $title = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'title' -Default '')
        $inputReady = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'inputReady' -Default '')
        $inputTextLength = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'inputTextLength' -Default '')
        $generating = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'generating' -Default '')
        $responseCount = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'responseCount' -Default '')
        $blockingDialogCount = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'blockingDialogCount' -Default '0')
        $composerReady = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'composerReady' -Default '')
        $sendLabel = ''
        $sendButton = Get-YakuObjectPropertyValue -Object $State -Name 'sendButton' -Default $null
        if ($sendButton) { $sendLabel = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendButton -Name 'label' -Default '') }
        if ($sendLabel.Length -gt 80) { $sendLabel = $sendLabel.Substring(0, 80) + '...' }
        return "url=$url title=$title inputReady=$inputReady composerReady=$composerReady inputTextLength=$inputTextLength generating=$generating responseCount=$responseCount blockingDialogCount=$blockingDialogCount sendButtonLabel=$sendLabel"
    } catch {
        return (ConvertTo-YakuShortLogLine -Value $State -Max 500)
    }
}

function Test-YakuCopilotFreshReadyState {
    param([bool]$ReadyOk, [AllowNull()][object]$State)
    if (-not $ReadyOk -or $null -eq $State) { return $false }
    return ((Get-YakuObjectPropertyValue -Object $State -Name 'inputReady' -Default $false) -eq $true)
}

function Get-YakuCopilotFreshChatSummary {
    param([AllowNull()][object]$Result)
    if ($null -eq $Result) { return 'result=null' }
    $Result = ConvertTo-YakuCdpResultObject -Value $Result -Context 'Get-YakuCopilotFreshChatSummary'
    try {
        $before = Get-YakuObjectPropertyValue -Object $Result -Name 'before' -Default $null
        $after = Get-YakuObjectPropertyValue -Object $Result -Name 'after' -Default $null
        $click = Get-YakuObjectPropertyValue -Object $Result -Name 'clickResult' -Default $null
        $finalWait = Get-YakuObjectPropertyValue -Object $Result -Name 'finalWait' -Default $null
        $navigateWait = Get-YakuObjectPropertyValue -Object $Result -Name 'navigateWait' -Default $null
        $clickWait = if ($click) { Get-YakuObjectPropertyValue -Object $click -Name 'waitAfterClick' -Default $null } else { $null }

        $beforeUrl = if ($before) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $before -Name 'url' -Default '') } else { '' }
        $afterUrl = if ($after) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $after -Name 'url' -Default '') } else { '' }
        $afterInputLength = if ($after) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $after -Name 'inputTextLength' -Default (Get-YakuObjectPropertyValue -Object $after -Name 'inputLength' -Default -1)) -Default -1 } else { -1 }

        return (@(
            "ok=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'ok' -Default ''))"
            "reason=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'reason' -Default ''))"
            "alreadyFresh=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'alreadyFresh' -Default $false))"
            "navigated=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'navigated' -Default $false))"
            "clickAttempted=$(if ($click) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $click -Name 'clicked' -Default $false) } else { 'false' })"
            "clickReason=$(if ($click) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $click -Name 'reason' -Default '') } else { '' })"
            "clickWaitOk=$(if ($clickWait) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $clickWait -Name 'ok' -Default $false) } else { '' })"
            "finalWaitOk=$(if ($finalWait) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $finalWait -Name 'ok' -Default $false) } else { '' })"
            "navigateWaitOk=$(if ($navigateWait) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $navigateWait -Name 'ok' -Default $false) } else { '' })"
            "beforeConversationRoute=$($beforeUrl -match '/(?:chat/)?conversation/')"
            "afterConversationRoute=$($afterUrl -match '/(?:chat/)?conversation/')"
            "beforeInputReady=$(if ($before) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $before -Name 'inputReady' -Default '') } else { '' })"
            "beforeInputLength=$(if ($before) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $before -Name 'inputTextLength' -Default -1) -Default -1 } else { -1 })"
            "beforeResponseCount=$(if ($before) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $before -Name 'responseCount' -Default -1) -Default -1 } else { -1 })"
            "beforeGenerating=$(if ($before) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $before -Name 'generating' -Default '') } else { '' })"
            "beforeMainTextLength=$(if ($before) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $before -Name 'mainTextLength' -Default -1) -Default -1 } else { -1 })"
            "afterInputReady=$(if ($after) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $after -Name 'inputReady' -Default '') } else { '' })"
            "afterInputLength=$afterInputLength"
            "afterResponseCount=$(if ($after) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $after -Name 'responseCount' -Default -1) -Default -1 } else { -1 })"
            "afterGenerating=$(if ($after) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $after -Name 'generating' -Default '') } else { '' })"
            "afterMainTextLength=$(if ($after) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $after -Name 'mainTextLength' -Default -1) -Default -1 } else { -1 })"
        ) -join ' ')
    } catch {
        return "summaryError=$($_.Exception.Message)"
    }
}

function Get-YakuCopilotWaitSummary {
    param([AllowNull()][object]$Result)
    if ($null -eq $Result) { return 'null' }
    $Result = ConvertTo-YakuCdpResultObject -Value $Result -Context 'Get-YakuCopilotWaitSummary'
    try {
        $ok = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'ok' -Default '')
        $completedBy = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'completedBy' -Default '')
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'reason' -Default '')
        $source = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'source' -Default '')
        $answerFormat = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'answerFormat' -Default '')
        $elapsed = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'elapsedMs' -Default '')
        $sliceCount = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'sliceCount' -Default '')
        $reacquireCount = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'reacquireCount' -Default '')
        $lastRecoveryReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'lastRecoveryReason' -Default '')
        $deadlineExceeded = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'deadlineExceeded' -Default '')
        $text = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Result -Name 'text' -Default '')
        $parts = New-Object System.Collections.Generic.List[string]
        if ($ok -ne '') { $parts.Add("ok=$ok") | Out-Null }
        if ($completedBy -ne '') { $parts.Add("completedBy=$completedBy") | Out-Null }
        if ($reason -ne '') { $parts.Add("reason=$reason") | Out-Null }
        if ($elapsed -ne '') { $parts.Add("elapsedMs=$elapsed") | Out-Null }
        if ($answerFormat -ne '') { $parts.Add("answerFormat=$answerFormat") | Out-Null }
        if ($source -ne '') { $parts.Add("source=$source") | Out-Null }
        if ($sliceCount -ne '') { $parts.Add("sliceCount=$sliceCount") | Out-Null }
        if ($reacquireCount -ne '') { $parts.Add("reacquireCount=$reacquireCount") | Out-Null }
        if ($lastRecoveryReason -ne '') { $parts.Add("lastRecoveryReason=$(ConvertTo-YakuShortLogLine -Value $lastRecoveryReason -Max 180)") | Out-Null }
        if ($deadlineExceeded -ne '') { $parts.Add("deadlineExceeded=$deadlineExceeded") | Out-Null }
        $parts.Add("answerLength=$($text.Length)") | Out-Null
        return (($parts.ToArray()) -join ' ')
    } catch {
        return (ConvertTo-YakuShortLogLine -Value $Result -Max 800)
    }
}


function ConvertTo-YakuSafeString {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return '' }
    try {
        if ($Value -is [System.Array]) {
            $parts = New-Object System.Collections.Generic.List[string]
            foreach ($item in @($Value)) {
                if ($null -eq $item) {
                    $parts.Add('') | Out-Null
                } else {
                    try { $parts.Add([System.Convert]::ToString($item, [System.Globalization.CultureInfo]::InvariantCulture)) | Out-Null }
                    catch { $parts.Add(($item | Out-String).Trim()) | Out-Null }
                }
            }
            return (($parts.ToArray()) -join ' ')
        }
        if ($Value -is [string]) { return $Value }
        return [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture)
    } catch {
        try { return (($Value | Out-String).Trim()) } catch { return '' }
    }
}

function ConvertTo-YakuSafeInt {
    param([AllowNull()][object]$Value, [int]$Default = -1)
    try {
        if ($null -eq $Value) { return $Default }
        if ($Value -is [System.Array]) { $Value = @($Value)[0] }
        $s = ConvertTo-YakuSafeString -Value $Value
        $i = 0
        if ([int]::TryParse($s, [ref]$i)) { return $i }
    } catch {}
    return $Default
}


function Get-YakuObjectPropertyValue {
    param(
        [AllowNull()][object]$Object,
        [Parameter(Mandatory=$true)][string]$Name,
        [AllowNull()][object]$Default = $null
    )
    try {
        if ($null -eq $Object) { return $Default }
        if ($Object -is [System.Collections.IDictionary]) {
            if ($Object.Contains($Name)) { return $Object[$Name] }
            return $Default
        }
        $prop = $Object.PSObject.Properties[$Name]
        if ($null -ne $prop) { return $prop.Value }
    } catch {}
    return $Default
}

function ConvertTo-YakuPlainString {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return '' }
    try {
        if ($Value -is [System.Array]) {
            $parts = New-Object System.Collections.Generic.List[string]
            foreach ($item in @($Value)) {
                if ($null -eq $item) { $parts.Add('') | Out-Null }
                else {
                    try { $parts.Add([System.Convert]::ToString($item, [System.Globalization.CultureInfo]::InvariantCulture)) | Out-Null }
                    catch { $parts.Add(($item | Out-String).Trim()) | Out-Null }
                }
            }
            return (($parts.ToArray()) -join ' ')
        }
        if ($Value -is [string]) { return $Value }
        return [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture)
    } catch {
        try { return (($Value | Out-String).Trim()) } catch { return '' }
    }
}


function Get-YakuTextSha256 {
    param([AllowNull()][string]$Text)
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes([string]$Text)
            $hash = $sha.ComputeHash($bytes)
            return (($hash | ForEach-Object { $_.ToString('x2') }) -join '')
        } finally {
            $sha.Dispose()
        }
    } catch {
        return ''
    }
}

function New-YakuCopilotInputDiagnosticLogPath {
    $dir = Get-YakuSubDir 'logs'
    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss-fff')
    return (Join-Path $dir "copilot-input-diagnostic-$stamp.jsonl")
}

function New-YakuCopilotSendDiagnosticLogPath {
    $dir = Get-YakuSubDir 'logs'
    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss-fff')
    return (Join-Path $dir "copilot-send-diagnostic-$stamp.jsonl")
}

function Write-YakuCopilotInputDiagnosticEvent {
    param(
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Path,
        [Parameter(Mandatory=$true)][string]$Event,
        [AllowNull()][object]$Data
    )
    if (-not (Test-YakuFullTextDiagnosticsEnabled) -or [string]::IsNullOrWhiteSpace($Path)) { return }
    try {
        $entry = [ordered]@{
            time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff')
            event = $Event
            data = $Data
        }
        $json = $entry | ConvertTo-Json -Depth 60 -Compress
        Add-Content -LiteralPath $Path -Value $json -Encoding UTF8
    } catch {
        Write-YakuLog "Failed to write Copilot input diagnostic event '$Event': $($_.Exception.Message)" 'WARN'
    }
}

function Get-YakuLatestCopilotInputDiagnosticLogPath {
    try {
        $dir = Get-YakuSubDir 'logs'
        $file = Get-ChildItem -LiteralPath $dir -Filter 'copilot-input-diagnostic-*.jsonl' -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if ($file) { return [string]$file.FullName }
    } catch {}
    return ''
}

function Get-YakuLatestCopilotSendDiagnosticLogPath {
    try {
        $dir = Get-YakuSubDir 'logs'
        $file = Get-ChildItem -LiteralPath $dir -Filter 'copilot-send-diagnostic-*.jsonl' -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -First 1
        if ($file) { return [string]$file.FullName }
    } catch {}
    return ''
}

function Get-YakuFileTailText {
    param([AllowNull()][string]$Path, [int]$Count = 12)
    try {
        if ($Path -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
            return (Get-Content -LiteralPath $Path -Encoding UTF8 -Tail $Count) -join "`n"
        }
    } catch {}
    return ''
}


function New-YakuDiagnosticSidecarPath {
    param(
        [Parameter(Mandatory=$true)][string]$BasePath,
        [Parameter(Mandatory=$true)][string]$Suffix,
        [string]$Extension = '.txt'
    )
    $dir = Split-Path -Parent $BasePath
    $name = [System.IO.Path]::GetFileNameWithoutExtension($BasePath)
    return (Join-Path $dir ("$name-$Suffix$Extension"))
}

function Save-YakuDiagnosticTextFile {
    param(
        [Parameter(Mandatory=$true)][AllowEmptyString()][string]$Path,
        [AllowNull()][string]$Text
    )
    if (-not (Test-YakuFullTextDiagnosticsEnabled) -or [string]::IsNullOrWhiteSpace($Path)) { return $false }
    try {
        Set-Content -LiteralPath $Path -Value ([string]$Text) -Encoding UTF8
        return $true
    } catch {
        Write-YakuLog "Failed to write diagnostic text file '$Path': $($_.Exception.Message)" 'WARN'
        return $false
    }
}

function Get-YakuTextSummary {
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $middle = ''
    if ($t.Length -gt 420) {
        $start = [Math]::Max(0, [int](($t.Length / 2) - 140))
        $middle = $t.Substring($start, [Math]::Min(280, $t.Length - $start))
    }
    return [ordered]@{
        length = $t.Length
        trimmedLength = $t.Trim().Length
        lineCount = if ($t.Length -eq 0) { 0 } else { (($t -split '\r?\n').Count) }
        sha256 = Get-YakuTextSha256 -Text $t
        first = if (Test-YakuFullTextDiagnosticsEnabled) { if ($t.Length -gt 260) { $t.Substring(0, 260) } else { $t } } else { '' }
        middle = if (Test-YakuFullTextDiagnosticsEnabled) { $middle } else { '' }
        last = if (Test-YakuFullTextDiagnosticsEnabled) { if ($t.Length -gt 260) { $t.Substring($t.Length - 260, 260) } else { $t } } else { '' }
    }
}

function ConvertTo-YakuInputComparableText {
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $t = [regex]::Replace($t, '[\u200B-\u200D\u2060\uFEFF]', '')
    $t = $t.Replace([string][char]0x00A0, ' ')
    $t = $t -replace "`r`n", "`n"
    $t = $t -replace "`r", "`n"
    return $t.Trim()
}

function ConvertTo-YakuInputCompactText {
    param([AllowNull()][string]$Text)
    return ([regex]::Replace((ConvertTo-YakuInputComparableText -Text $Text), '\s+', ''))
}

function Test-YakuCopilotInputIntegrity {
    param(
        [AllowNull()][string]$Expected,
        [AllowNull()][string]$Actual
    )
    $expectedComparable = ConvertTo-YakuInputComparableText -Text ([string]$Expected)
    $actualComparable = ConvertTo-YakuInputComparableText -Text ([string]$Actual)
    $expectedLength = $expectedComparable.Length
    $actualLength = $actualComparable.Length
    $expectedCompact = ConvertTo-YakuInputCompactText -Text $expectedComparable
    $actualCompact = ConvertTo-YakuInputCompactText -Text $actualComparable
    $expectedCompactLength = $expectedCompact.Length
    $actualCompactLength = $actualCompact.Length
    $commonPrefixLength = 0
    $prefixLimit = [Math]::Min($expectedLength, $actualLength)
    while ($commonPrefixLength -lt $prefixLimit -and ([int]$expectedComparable[$commonPrefixLength]) -eq ([int]$actualComparable[$commonPrefixLength])) {
        $commonPrefixLength++
    }
    $commonSuffixLength = 0
    $suffixLimit = [Math]::Min($expectedLength - $commonPrefixLength, $actualLength - $commonPrefixLength)
    while ($commonSuffixLength -lt $suffixLimit -and
           ([int]$expectedComparable[$expectedLength - 1 - $commonSuffixLength]) -eq ([int]$actualComparable[$actualLength - 1 - $commonSuffixLength])) {
        $commonSuffixLength++
    }
    $exactMatch = [string]::Equals($expectedComparable, $actualComparable, [System.StringComparison]::Ordinal)
    $compactMatch = [string]::Equals($expectedCompact, $actualCompact, [System.StringComparison]::Ordinal)
    # M365 Copilot の Lexical 入力欄は空でも改行を持ち、複数行投入時に \n\n や NBSP を挟む。
    # 許容幅 Max(16, 期待長×10%) かつ空白・改行・ゼロ幅除きの本文完全一致で整合性を判定する。
    $lengthMargin = [Math]::Max(16, [int][Math]::Ceiling($expectedLength * 0.10))
    $lengthWithinMargin = ([Math]::Abs($actualLength - $expectedLength) -le $lengthMargin)
    $ok = ($exactMatch -or ($compactMatch -and $lengthWithinMargin))
    $firstMismatchIndex = if ($exactMatch) { -1 } else { $commonPrefixLength }
    $ratio = if ($expectedLength -le 0) { if ($actualLength -le 0) { 1.0 } else { 0.0 } } else { [Math]::Round(($actualLength / [double]$expectedLength), 4) }
    $contextStart = if ($firstMismatchIndex -lt 0) { 0 } else { [Math]::Max(0, $firstMismatchIndex - 80) }
    $expectedContextLength = [Math]::Min(161, [Math]::Max(0, $expectedLength - $contextStart))
    $actualContextLength = [Math]::Min(161, [Math]::Max(0, $actualLength - $contextStart))
    return [pscustomobject]@{
        Ok = [bool]$ok
        ExpectedLength = $expectedLength
        ActualLength = $actualLength
        ExpectedCompactLength = $expectedCompactLength
        ActualCompactLength = $actualCompactLength
        LengthMargin = $lengthMargin
        LengthWithinMargin = [bool]$lengthWithinMargin
        LengthRatio = $ratio
        ExactMatch = [bool]$exactMatch
        CompactMatch = [bool]$compactMatch
        ExpectedSha256 = Get-YakuTextSha256 -Text $expectedComparable
        ActualSha256 = Get-YakuTextSha256 -Text $actualComparable
        FirstMismatchIndex = $firstMismatchIndex
        CommonPrefixLength = $commonPrefixLength
        CommonSuffixLength = $commonSuffixLength
        ExpectedContext = if ($expectedContextLength -gt 0) { $expectedComparable.Substring($contextStart, $expectedContextLength) } else { '' }
        ActualContext = if ($actualContextLength -gt 0) { $actualComparable.Substring($contextStart, $actualContextLength) } else { '' }
    }
}

function Get-YakuDiagnosticErrorData {
    param(
        [Parameter(Mandatory=$true)]$ErrorRecord,
        [AllowNull()][string]$LogPath
    )
    $inv = $ErrorRecord.InvocationInfo
    return [ordered]@{
        message = $ErrorRecord.Exception.Message
        type = $ErrorRecord.Exception.GetType().FullName
        hresult = $ErrorRecord.Exception.HResult
        categoryInfo = [string]$ErrorRecord.CategoryInfo
        fullyQualifiedErrorId = [string]$ErrorRecord.FullyQualifiedErrorId
        scriptStackTrace = [string]$ErrorRecord.ScriptStackTrace
        positionMessage = if ($inv) { [string]$inv.PositionMessage } else { '' }
        invocationName = if ($inv) { [string]$inv.InvocationName } else { '' }
        scriptName = if ($inv) { [string]$inv.ScriptName } else { '' }
        scriptLineNumber = if ($inv) { [int]$inv.ScriptLineNumber } else { 0 }
        offsetInLine = if ($inv) { [int]$inv.OffsetInLine } else { 0 }
        logPath = [string]$LogPath
    }
}

if (-not (Get-Command Start-YakuEdgeLaunch -ErrorAction SilentlyContinue)) {
    . (Join-Path $PSScriptRoot 'EdgeLaunch.ps1')
}

function Show-YakuEdgeWindow {
    param([string]$Mode = 'foreground')
    # Intentionally no-op during normal use. Startup-only normalization for a
    # newly launched dedicated profile is isolated in the function above.
    Write-YakuLog "Edge window manipulation skipped. mode=$Mode" 'DEBUG'
}

function Invoke-YakuEdgeWindowNormalizationOnce {
    param([Parameter(Mandatory=$true)]$Page, [Parameter(Mandatory=$true)][int]$Port)
    if ($env:YAKULINGO_VERIFY_TIER -eq 'live') { return }
    $pending = $script:YakuEdgeNeedsWindowNormalization
    if (-not $pending -or [int]$pending.Port -ne $Port) { return }
    # Consume before issuing CDP commands: startup normalization is intentionally
    # attempted only once and must never resize an already-running user window.
    $script:YakuEdgeNeedsWindowNormalization = $null
    $size = $pending.WindowSize
    if (-not $size -or $size.Enabled -ne $true) { return }
    try {
        $version = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 3
        $ws = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $version -Name 'webSocketDebuggerUrl' -Default '')
        if ([string]::IsNullOrWhiteSpace($ws)) { $ws = Get-YakuCdpWebSocketUrl -Page $Page }
        $targetId = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Page -Name 'id' -Default '')
        $windowParams = if ([string]::IsNullOrWhiteSpace($targetId)) { @{} } else { @{ targetId=$targetId } }
        $windowResult = Invoke-YakuCdpMethod -WebSocketUrl $ws -Method 'Browser.getWindowForTarget' -Params $windowParams -TimeoutSeconds 10
        if ($windowResult.error) { throw ($windowResult.error | ConvertTo-Json -Compress) }
        $windowId = [int]$windowResult.result.windowId
        $bounds = @{ windowState='normal'; width=[int]$size.Width; height=[int]$size.Height }
        $setResult = Invoke-YakuCdpMethod -WebSocketUrl $ws -Method 'Browser.setWindowBounds' -Params @{ windowId=$windowId; bounds=$bounds } -TimeoutSeconds 10
        if ($setResult.error) { throw ($setResult.error | ConvertTo-Json -Compress) }
        Write-YakuLog "New Edge window normalized once. width=$($size.Width) height=$($size.Height)" 'INFO'
    } catch {
        Write-YakuLog "New Edge window normalization failed; continuing without resizing. error=$($_.Exception.Message)" 'WARN'
    }
}
function Get-YakuCdpOwnershipCachePath {
    return (Join-Path (Get-YakuSubDir 'runtime') 'cdp-ownership.json')
}


function Get-YakuCdpPortRuntimeCachePath {
    return (Join-Path (Get-YakuSubDir 'runtime') 'cdp-port.json')
}

function Get-YakuCopilotTargetRuntimeCachePath {
    return (Join-Path (Get-YakuSubDir 'runtime') 'cdp-copilot-target.json')
}

function Save-YakuCopilotTargetRuntimeCache {
    param(
        [Parameter(Mandatory=$true)][int]$Port,
        [Parameter(Mandatory=$true)][string]$TargetId
    )
    if ([string]::IsNullOrWhiteSpace($TargetId)) { return }
    $script:YakuCopilotTargetCache = [pscustomobject]@{ Port=$Port; TargetId=$TargetId }
    $record = [ordered]@{ port=$Port; targetId=$TargetId; savedAt=(Get-Date).ToUniversalTime().ToString('o') }
    try {
        $path = Get-YakuCopilotTargetRuntimeCachePath
        if (Get-Command Write-YakuJsonAtomic -ErrorAction SilentlyContinue) {
            $null = Write-YakuJsonAtomic -Path $path -Value $record -Depth 4
        } else {
            [System.IO.File]::WriteAllText($path, ($record | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($true)))
        }
    } catch {
        Write-YakuLog "Copilot target runtime cache write failed. port=$Port targetId=$TargetId reason=$($_.Exception.Message)" 'DEBUG'
    }
}

function Get-YakuCopilotCachedTarget {
    param(
        [Parameter(Mandatory=$true)][int]$Port,
        [AllowNull()]$Targets
    )
    $targetId = ''
    try {
        $cache = $script:YakuCopilotTargetCache
        if ($cache -and [int]$cache.Port -eq $Port) { $targetId = [string]$cache.TargetId }
    } catch { $targetId = '' }
    if ([string]::IsNullOrWhiteSpace($targetId)) {
        try {
            $path = Get-YakuCopilotTargetRuntimeCachePath
            if (Test-Path -LiteralPath $path -PathType Leaf) {
                $record = if (Get-Command Read-YakuJsonFile -ErrorAction SilentlyContinue) {
                    Read-YakuJsonFile -Path $path
                } else {
                    Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
                }
                if ($record -and [int]$record.port -eq $Port) { $targetId = [string]$record.targetId }
            }
        } catch {
            try { Remove-Item -LiteralPath (Get-YakuCopilotTargetRuntimeCachePath) -Force -ErrorAction SilentlyContinue } catch {}
            $targetId = ''
        }
    }
    if ([string]::IsNullOrWhiteSpace($targetId)) { return $null }
    foreach ($target in @($Targets)) {
        if ($null -eq $target) { continue }
        if ($target -is [System.Array]) {
            foreach ($inner in $target) {
                if ($inner -and [string]$inner.id -eq $targetId -and $inner.type -eq 'page' -and (Test-YakuCopilotUrl -Url ([string]$inner.url))) {
                    $script:YakuCopilotTargetCache = [pscustomobject]@{ Port=$Port; TargetId=$targetId }
                    return $inner
                }
            }
        } elseif ([string]$target.id -eq $targetId -and $target.type -eq 'page' -and (Test-YakuCopilotUrl -Url ([string]$target.url))) {
            $script:YakuCopilotTargetCache = [pscustomobject]@{ Port=$Port; TargetId=$targetId }
            return $target
        }
    }
    return $null
}

function Save-YakuCopilotPageTarget {
    param([Parameter(Mandatory=$true)][int]$Port, [AllowNull()]$Page)
    if ($null -eq $Page) { return $Page }
    $targetId = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $Page -Name 'id' -Default '')
    if (-not [string]::IsNullOrWhiteSpace($targetId)) { Save-YakuCopilotTargetRuntimeCache -Port $Port -TargetId $targetId }
    return $Page
}

function Save-YakuCdpPortRuntimeCache {
    param([Parameter(Mandatory=$true)][int]$Port, [Parameter(Mandatory=$true)][string]$UserDataDir)
    $record = [ordered]@{ port=$Port; userDataDir=[System.IO.Path]::GetFullPath($UserDataDir); savedAt=(Get-Date).ToUniversalTime().ToString('o') }
    try {
        if (Get-Command Write-YakuJsonAtomic -ErrorAction SilentlyContinue) { Write-YakuJsonAtomic -Path (Get-YakuCdpPortRuntimeCachePath) -Value $record -Depth 4 }
        else { $record | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Get-YakuCdpPortRuntimeCachePath) -Encoding UTF8 }
    } catch { Write-YakuLog "CDP runtime port cache write failed. port=$Port reason=$($_.Exception.Message)" 'DEBUG' }
}

function Get-YakuCdpPortCandidates {
    param([Parameter(Mandatory=$true)][int]$ConfiguredPort, [Parameter(Mandatory=$true)][string]$UserDataDir)
    $ports = New-Object System.Collections.Generic.List[int]
    try {
        $cachePath = Get-YakuCdpPortRuntimeCachePath
        if (Test-Path -LiteralPath $cachePath -PathType Leaf) {
            $cache = Get-Content -LiteralPath $cachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            $cachedPort = [int]$cache.port
            if ($cachedPort -ge 1024 -and $cachedPort -le 65535 -and [string]::Equals([string]$cache.userDataDir,[System.IO.Path]::GetFullPath($UserDataDir),[System.StringComparison]::OrdinalIgnoreCase)) { $ports.Add($cachedPort) | Out-Null }
        }
    } catch {
        try { Remove-Item -LiteralPath (Get-YakuCdpPortRuntimeCachePath) -Force -ErrorAction SilentlyContinue } catch {}
    }
    $ports.Add($ConfiguredPort) | Out-Null
    for ($i=1; $i -le 10; $i++) { if (($ConfiguredPort + $i) -le 65535) { $ports.Add($ConfiguredPort + $i) | Out-Null } }
    return @($ports | Select-Object -Unique)
}

function Get-YakuCdpPortOwnerDescription {
    param([Parameter(Mandatory=$true)][int]$Port)
    try {
        $conn = Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction Stop | Select-Object -First 1
        $ownerPid = [int]$conn.OwningProcess
        $proc = Get-CimInstance Win32_Process -Filter "ProcessId = $ownerPid" -ErrorAction Stop
        $cmd = [string]$proc.CommandLine
        if ($cmd -match '\\.yakulingo\\edge-profile') { return "YakuLingo(M365 Copilot版) pid=$ownerPid" }
        return "pid=$ownerPid command=$cmd"
    } catch { return '占有プロセス不明' }
}

$script:YakuLastEdgeStarted = $false

function Start-YakuCopilotEdge {
    param(
        [int]$Port = (Get-YakuCdpPort),
        [string]$DisplayMode = 'foreground',
        [string]$Url = 'https://m365.cloud.microsoft/chat/',
        [string]$WindowSize = '1280,900',
        [switch]$ForceForeground
    )

    $configuredPort = [int]$Port
    $userData = Get-YakuEdgeProfileDir
    $errors = New-Object System.Collections.Generic.List[string]
    foreach ($candidatePort in @(Get-YakuCdpPortCandidates -ConfiguredPort $configuredPort -UserDataDir $userData)) {
        $launch = $null
        try {
            $launch = Start-YakuEdgeLaunch -Port ([int]$candidatePort) -DisplayMode $DisplayMode -Url $Url -WindowSize $WindowSize -WaitForReadySeconds 30
            $userData = [string]$launch.Spec.UserDataDir
            if (-not [bool]$launch.Ready) { throw "Edge DevTools Protocol が起動しませんでした。Port=$candidatePort" }
            if (-not (Test-YakuCdpPortOwnedByProfile -Port ([int]$candidatePort) -UserDataDir $userData)) {
                $owner = Get-YakuCdpPortOwnerDescription -Port ([int]$candidatePort)
                throw "CDPポート $candidatePort は自プロファイル所有ではありません。owner=$owner"
            }
            $script:YakuLastEdgeStarted = (-not [bool]$launch.AlreadyReachable)
            $env:YAKULINGO_CDP_PORT = [string]$candidatePort
            Save-YakuCdpPortRuntimeCache -Port ([int]$candidatePort) -UserDataDir $userData
            if ([int]$candidatePort -ne $configuredPort) {
                Write-YakuLog "ポート $configuredPort が他アプリ(YakuLingo M365 Copilot 等)に使用されていたため、ポート $candidatePort に切り替えました。" 'WARN'
            } elseif ([bool]$launch.AlreadyReachable) {
                Write-YakuLog "Edge DevTools already reachable on port $candidatePort and is owned by the YakuLingo profile." 'DEBUG'
            } else { Write-YakuLog "Edge DevTools reachable on port $candidatePort after launch." 'INFO' }
            if ($script:YakuEdgeNeedsWindowNormalization) {
                try {
                    $normalizationPage = Get-YakuCopilotPage -Port ([int]$candidatePort) -Url $Url
                    Invoke-YakuEdgeWindowNormalizationOnce -Page $normalizationPage -Port ([int]$candidatePort)
                } catch {
                    $script:YakuEdgeNeedsWindowNormalization = $null
                    Write-YakuLog "New Edge window normalization setup failed; continuing without resizing. error=$($_.Exception.Message)" 'WARN'
                }
            }
            return [int]$candidatePort
        } catch {
            $errors.Add("port=$candidatePort $($_.Exception.Message)") | Out-Null
            Write-YakuLog "CDP port candidate rejected. port=$candidatePort reason=$($_.Exception.Message)" 'WARN'
            try { if ($launch -and -not [bool]$launch.AlreadyReachable) { $null = Stop-YakuCopilotEdgeProfile -UserDataDir $userData } } catch {}
        }
    }
    $detail = ($errors.ToArray() -join ' / ')
    throw "Edge CDPポートの自動回避に失敗しました。YakuLingo(M365 Copilot版)が同じポートを使用している場合は、どちらかを終了するか設定のEdge CDPポートを変更してください。$detail"
}

function Test-YakuCdpPortOwnedByProfile {
    param([int]$Port, [Parameter(Mandatory=$true)][string]$UserDataDir)
    if ($env:YAKULINGO_MOCK -eq '1') { return $true }
    # V77 fast path: a full Win32_Process scan is expensive on managed PCs.
    # Reuse a previously verified listener only while DevTools is reachable and
    # PID + process start time still identify exactly the same Edge process.
    try {
        $cache = $script:YakuCdpOwnershipCache
        if ($cache -and [int]$cache.Port -eq $Port -and
            [string]::Equals([string]$cache.UserDataDir, [System.IO.Path]::GetFullPath($UserDataDir), [System.StringComparison]::OrdinalIgnoreCase)) {
            $null = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 1
            $cachedProcess = Get-Process -Id ([int]$cache.ProcessId) -ErrorAction Stop
            $cachedStartUtc = $cachedProcess.StartTime.ToUniversalTime().Ticks
            if ($cachedStartUtc -eq [int64]$cache.StartTimeUtcTicks) {
                Write-YakuLog "CDP ownership cache hit. port=$Port pid=$($cache.ProcessId)" 'DEBUG'
                return $true
            }
        }
    } catch {
        Write-YakuLog "CDP ownership cache invalid; falling back to full verification. port=$Port reason=$($_.Exception.Message)" 'DEBUG'
    }
    $script:YakuCdpOwnershipCache = $null
    # V78 shared fast path: warm translation runspaces do not share script
    # variables, so promote a strictly revalidated local runtime cache.
    try {
        $fullUserDataDir = [System.IO.Path]::GetFullPath($UserDataDir)
        $fileCache = $null
        if (Get-Command Read-YakuJsonFile -ErrorAction SilentlyContinue) {
            $fileCache = Read-YakuJsonFile -Path (Get-YakuCdpOwnershipCachePath)
        } else {
            Write-YakuLog 'CDP ownership file cache skipped because Read-YakuJsonFile is unavailable.' 'DEBUG'
        }
        if ($fileCache -and [int]$fileCache.port -eq $Port -and
            [string]::Equals([string]$fileCache.userDataDir, $fullUserDataDir, [System.StringComparison]::OrdinalIgnoreCase)) {
            $null = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 1
            $cachedProcess = Get-Process -Id ([int]$fileCache.processId) -ErrorAction Stop
            $cachedStartUtc = $cachedProcess.StartTime.ToUniversalTime().Ticks
            if ($cachedStartUtc -eq [int64]$fileCache.startTimeUtcTicks) {
                $script:YakuCdpOwnershipCache = [pscustomobject]@{
                    Port = $Port; UserDataDir = $fullUserDataDir; ProcessId = [int]$fileCache.processId
                    StartTimeUtcTicks = [int64]$fileCache.startTimeUtcTicks; VerifiedAt = [string]$fileCache.verifiedAt
                }
                Write-YakuLog "CDP ownership file cache hit. port=$Port pid=$($fileCache.processId)" 'DEBUG'
                return $true
            }
        }
        if ($fileCache) { Remove-YakuCdpOwnershipFileCache }
    } catch {
        Remove-YakuCdpOwnershipFileCache
        Write-YakuLog "CDP ownership file cache invalid; falling back to full verification. port=$Port reason=$($_.Exception.Message)" 'DEBUG'
    }
    try {
        $needlePort = "--remote-debugging-port=$Port"
        $matches = @(Get-CimInstance Win32_Process -Filter "Name = 'msedge.exe'" -ErrorAction Stop | Where-Object {
            $_.CommandLine -and $_.CommandLine.IndexOf($needlePort, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -and
            $_.CommandLine.IndexOf($UserDataDir, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
        })
        if ($matches.Count -eq 0) { return $false }
        $profilePids = @($matches | ForEach-Object { [int]$_.ProcessId })
        $listeners = @()
        if (Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue) {
            $listeners = @(Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction Stop | Where-Object { [string]$_.LocalAddress -in @('127.0.0.1','::1') })
        } else {
            $listeners = @(Get-CimInstance -Namespace 'root/StandardCimv2' -ClassName 'MSFT_NetTCPConnection' -Filter "LocalPort=$Port AND State=2" -ErrorAction Stop | Where-Object { [string]$_.LocalAddress -in @('127.0.0.1','::1') })
        }
        foreach ($listener in $listeners) {
            $ownerPid = [int]$listener.OwningProcess
            if ($profilePids -contains $ownerPid) {
                $ownerProcess = Get-Process -Id $ownerPid -ErrorAction Stop
                $script:YakuCdpOwnershipCache = [pscustomobject]@{
                    Port = $Port
                    UserDataDir = [System.IO.Path]::GetFullPath($UserDataDir)
                    ProcessId = $ownerPid
                    StartTimeUtcTicks = $ownerProcess.StartTime.ToUniversalTime().Ticks
                    VerifiedAt = Get-Date
                }
                $cacheRecord = [ordered]@{
                    port = $Port
                    userDataDir = [System.IO.Path]::GetFullPath($UserDataDir)
                    processId = $ownerPid
                    startTimeUtcTicks = $ownerProcess.StartTime.ToUniversalTime().Ticks
                    verifiedAt = (Get-Date).ToUniversalTime().ToString('o')
                }
                try {
                    if (Get-Command Write-YakuJsonAtomic -ErrorAction SilentlyContinue) {
                        Write-YakuJsonAtomic -Path (Get-YakuCdpOwnershipCachePath) -Value $cacheRecord -Depth 4
                    } else {
                        Write-YakuLog 'CDP ownership file cache write skipped because Write-YakuJsonAtomic is unavailable.' 'DEBUG'
                    }
                } catch {
                    Write-YakuLog "CDP ownership file cache write failed; verified in-memory result remains valid. port=$Port reason=$($_.Exception.Message)" 'DEBUG'
                }
                Write-YakuLog "CDP ownership fully verified and cached. port=$Port pid=$ownerPid" 'DEBUG'
                return $true
            }
        }
        Remove-YakuCdpOwnershipFileCache
        return $false
    } catch {
        Remove-YakuCdpOwnershipFileCache
        return $false
    }
}

function Get-YakuCdpPages {
    param([int]$Port = (Get-YakuCdpPort))
    $raw = Invoke-RestMethod -UseBasicParsing -Uri "http://127.0.0.1:$Port/json" -TimeoutSec 5
    # /json returns an array, but Windows PowerShell may sometimes pass that array
    # through a function as one nested object. Emit each target explicitly so
    # downstream page selection never receives the whole array as a single page.
    foreach ($item in @($raw)) {
        if ($null -eq $item) { continue }
        if ($item -is [System.Array]) {
            foreach ($inner in $item) { if ($null -ne $inner) { $inner } }
        } else {
            $item
        }
    }
}

function Select-YakuSingleCdpTarget {
    param(
        [AllowNull()]$Targets,
        [switch]$RequireCopilotUrl
    )
    $flat = New-Object System.Collections.Generic.List[object]
    foreach ($target in @($Targets)) {
        if ($null -eq $target) { continue }
        if ($target -is [System.Array]) {
            foreach ($inner in $target) { if ($null -ne $inner) { $flat.Add($inner) | Out-Null } }
        } else {
            $flat.Add($target) | Out-Null
        }
    }
    $candidates = @($flat.ToArray() | Where-Object {
        $_ -and $_.type -eq 'page' -and $_.webSocketDebuggerUrl -and
        ([string]$_.url) -notmatch '^chrome-extension:' -and
        ([string]$_.url) -notmatch '^devtools:' -and
        ([string]$_.url) -notmatch '^edge:' -and
        (-not $RequireCopilotUrl -or (Test-YakuCopilotUrl ([string]$_.url)))
    })
    if ($candidates.Count -eq 0) { return $null }
    $ranked = @($candidates | Sort-Object `
        @{ Expression = {
            $u = ([string]$_.url).ToLowerInvariant()
            $uNoQuery = ($u -split '[?#]', 2)[0].TrimEnd('/')
            if ($uNoQuery -in @('https://m365.cloud.microsoft/home','https://m365.cloud.microsoft/chat','https://copilot.cloud.microsoft/home','https://copilot.cloud.microsoft/chat')) { 0 }
            elseif (Test-YakuCopilotUrl -Url $u) { 1 }
            elseif ($u -eq 'about:blank') { 2 }
            else { 3 }
        } }, `
        @{ Expression = { if (([string]$_.title) -match 'Service Worker|Background') { 1 } else { 0 } } })
    return $ranked[0]
}

function Get-YakuCdpWebSocketUrl {
    param([Parameter(Mandatory=$true)]$Page)
    $single = Select-YakuSingleCdpTarget -Targets $Page
    if (!$single) {
        $single = @($Page | Where-Object { $_ })[0]
    }
    $urls = @($single.webSocketDebuggerUrl | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    if ($urls.Count -eq 0) {
        throw "CDP WebSocket URLを取得できませんでした。Target=$(ConvertTo-YakuCompactJson $single)"
    }
    return [string]$urls[0]
}

function New-YakuCdpPage {
    param([int]$Port = (Get-YakuCdpPort), [string]$Url = 'https://m365.cloud.microsoft/chat/')
    $encoded = [System.Uri]::EscapeDataString($Url)
    $uris = @("http://127.0.0.1:$Port/json/new?$encoded", "http://127.0.0.1:$Port/json/new?$Url")
    foreach ($uri in $uris) {
        try { return Invoke-RestMethod -UseBasicParsing -Method Put -Uri $uri -TimeoutSec 8 } catch { Write-YakuLog "Failed to create CDP page via $uri : $($_.Exception.Message)" 'DEBUG' }
    }
    return $null
}

function Test-YakuCopilotUrl {
    param([AllowNull()][string]$Url)
    if ([string]::IsNullOrWhiteSpace($Url)) { return $false }
    $uri = $null
    if (-not [System.Uri]::TryCreate($Url, [System.UriKind]::Absolute, [ref]$uri)) { return $false }
    $hostLower = ([string]$uri.IdnHost).ToLowerInvariant()
    $trustedHosts = @('m365.cloud.microsoft', 'copilot.cloud.microsoft')
    if ($uri.Scheme -ne 'https' -or ($trustedHosts -notcontains $hostLower)) { return $false }
    if (-not $uri.IsDefaultPort -and $uri.Port -ne 443) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($uri.UserInfo)) { return $false }
    if (-not [string]::IsNullOrWhiteSpace($uri.Fragment)) {
        $unescapedFragment = try { [System.Uri]::UnescapeDataString($uri.Fragment) } catch { $uri.Fragment }
        if ($uri.Fragment -match '(?i)https?://|//' -or $unescapedFragment -match '(?i)https?://|//') { return $false }
    }
    # 多層防御（R2-09）：ホスト完全一致が本体の防御。クエリはリダイレクト系パラメータのデコード後値が
    # 絶対 URL（scheme:// または //host）かつ信頼ホスト・Microsoft 認証ホスト以外を指す場合のみ拒否する。
    if (-not [string]::IsNullOrWhiteSpace($uri.Query)) {
        $authHosts = @(
            'login.microsoftonline.com', 'login.live.com', 'login.windows.net',
            'login.microsoft.com', 'account.microsoft.com', 'account.live.com', 'aadcdn.msauth.net'
        )
        $redirectParamNames = @('next', 'redirect', 'redirect_uri', 'returnurl', 'return_url', 'ru', 'goto', 'url', 'target', 'continue')
        $rawQuery = $uri.Query.TrimStart('?')
        foreach ($pair in $rawQuery.Split('&')) {
            if ([string]::IsNullOrEmpty($pair)) { continue }
            $eqIdx = $pair.IndexOf('=')
            if ($eqIdx -lt 0) { continue }
            $rawKey = $pair.Substring(0, $eqIdx)
            $rawVal = $pair.Substring($eqIdx + 1)
            $key = try { [System.Uri]::UnescapeDataString($rawKey).Trim().ToLowerInvariant() } catch { $rawKey.Trim().ToLowerInvariant() }
            if ($redirectParamNames -notcontains $key) { continue }
            $decodedVal = $rawVal
            for ($pass = 0; $pass -lt 3; $pass++) {
                $nextVal = try { [System.Uri]::UnescapeDataString($decodedVal) } catch { $decodedVal }
                if ([string]::Equals($nextVal, $decodedVal, [StringComparison]::Ordinal)) { break }
                $decodedVal = $nextVal
            }
            # ブラウザはタブ・改行を取り除き、特別スキームでは \ を / と同じに扱う（/\host・\\host・https:\\host はプロトコル相対／絶対 URL。R3-05）。
            $val = ($decodedVal -replace '[\t\r\n]', '').Trim()
            if ([string]::IsNullOrEmpty($val)) { continue }
            $targetUri = $null
            $isAbsUrl = $false
            if ($val -match '^[a-zA-Z][a-zA-Z0-9+.\-]*:[/\\]{2,}') {
                $isAbsUrl = $true
                $normVal = [regex]::Replace($val, '^([a-zA-Z][a-zA-Z0-9+.\-]*:)[/\\]{2,}', '$1//')
                if (-not [System.Uri]::TryCreate($normVal, [System.UriKind]::Absolute, [ref]$targetUri)) { return $false }
                if ($targetUri.Scheme -ne 'https') { return $false }
            } elseif ($val -match '^[/\\]{2,}[^/\\?#\s]') {
                $isAbsUrl = $true
                if (-not [System.Uri]::TryCreate(('https://' + ($val -replace '^[/\\]+', '')), [System.UriKind]::Absolute, [ref]$targetUri)) { return $false }
            }
            if ($isAbsUrl) {
                $targetHost = ([string]$targetUri.IdnHost).ToLowerInvariant()
                if ([string]::IsNullOrWhiteSpace($targetHost)) { return $false }
                $hostAllowed = ($trustedHosts -contains $targetHost)
                if (-not $hostAllowed) {
                    foreach ($ah in $authHosts) {
                        if ($targetHost -eq $ah -or $targetHost.EndsWith('.' + $ah, [StringComparison]::OrdinalIgnoreCase)) {
                            $hostAllowed = $true; break
                        }
                    }
                }
                if (-not $hostAllowed) { return $false }
            }
        }
    }
    $path = $uri.AbsolutePath
    return ($path -match '^/(?:home|chat)(?:/|$)')
}

function Assert-YakuCopilotPageTrusted {
    param([Parameter(Mandatory=$true)]$Page, [string]$Stage = 'operation')
    $state = Get-YakuCopilotState -Page $Page -TimeoutSeconds 8
    $url = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'url' -Default '')
    $hasExplicitOk = $false
    try {
        if ($state -is [System.Collections.IDictionary]) { $hasExplicitOk = $state.Contains('ok') }
        else { $hasExplicitOk = @($state.PSObject.Properties.Name) -contains 'ok' }
    } catch { $hasExplicitOk = $false }
    $explicitOk = (Get-YakuObjectPropertyValue -Object $state -Name 'ok' -Default $true) -eq $true
    if ([string]::IsNullOrWhiteSpace($url)) {
        throw "COPILOT_PAGE_STATE_UNKNOWN: $Stage の接続先URLを一時的に確認できません。"
    }
    if (-not (Test-YakuCopilotUrl -Url $url)) {
        throw "COPILOT_ORIGIN_MISMATCH: $Stage の接続先が承認済みCopilot URLではありません。"
    }
    if ($hasExplicitOk -and -not $explicitOk) {
        throw "COPILOT_PAGE_STATE_UNKNOWN: $Stage のCopilot画面状態を一時的に確認できません。"
    }
    return $state
}

function Get-YakuCopilotPage {
    param(
        [int]$Port = (Get-YakuCdpPort),
        [string]$Url = 'https://m365.cloud.microsoft/chat/',
        [int]$CreateGraceSeconds = 8
    )
    $pages = @(Get-YakuCdpPages -Port $Port)
    Write-YakuLog "CDP targets found: $($pages.Count)." 'DEBUG'

    $page = Get-YakuCopilotCachedTarget -Port $Port -Targets $pages
    if ($page) {
        Write-YakuLog "Using cached Copilot target. targetId=$($page.id) url=$($page.url)" 'DEBUG'
        return (Save-YakuCopilotPageTarget -Port $Port -Page $page)
    }

    $page = Select-YakuSingleCdpTarget -Targets $pages -RequireCopilotUrl
    if ($page) {
        Write-YakuLog "Using existing Copilot CDP page. type=$($page.type) url=$($page.url) title=$($page.title) ws=$([bool]$page.webSocketDebuggerUrl)" 'DEBUG'
        return (Save-YakuCopilotPageTarget -Port $Port -Page $page)
    }

    $eligiblePages = @($pages | Where-Object {
        $_ -and $_.type -eq 'page' -and
        ([string]$_.url) -notmatch '^chrome-extension:' -and
        ([string]$_.url) -notmatch '^devtools:' -and
        ([string]$_.url) -notmatch '^edge:'
    })
    if ($eligiblePages.Count -gt 0 -and $CreateGraceSeconds -gt 0) {
        $graceSw = [System.Diagnostics.Stopwatch]::StartNew()
        Write-YakuLog "Copilot tab grace wait started. pageTargets=$($eligiblePages.Count) graceSeconds=$CreateGraceSeconds" 'DEBUG'
        $deadline = (Get-Date).AddSeconds($CreateGraceSeconds)
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Milliseconds 500
            $pages = @(Get-YakuCdpPages -Port $Port)
            $page = Get-YakuCopilotCachedTarget -Port $Port -Targets $pages
            if (-not $page) { $page = Select-YakuSingleCdpTarget -Targets $pages -RequireCopilotUrl }
            if ($page) {
                $graceSw.Stop()
                Write-YakuLog "Copilot tab grace wait succeeded. elapsedMs=$($graceSw.ElapsedMilliseconds)" 'DEBUG'
                return (Save-YakuCopilotPageTarget -Port $Port -Page $page)
            }
        }
        $graceSw.Stop()
        Write-YakuLog 'Copilot tab grace wait timed out; creating a new tab.' 'INFO'
    }

    $created = New-YakuCdpPage -Port $Port -Url $Url
    if ($created) {
        $createdId = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $created -Name 'id' -Default '')
        if (-not [string]::IsNullOrWhiteSpace($createdId)) { Save-YakuCopilotTargetRuntimeCache -Port $Port -TargetId $createdId }
    }
    Start-Sleep -Seconds 3
    $pages = @(Get-YakuCdpPages -Port $Port)
    Write-YakuLog "CDP targets after new page: $($pages.Count)." 'DEBUG'
    $page = Get-YakuCopilotCachedTarget -Port $Port -Targets $pages
    if (-not $page) { $page = Select-YakuSingleCdpTarget -Targets $pages -RequireCopilotUrl }
    if ($page) {
        Write-YakuLog "Using newly created Copilot CDP page. type=$($page.type) url=$($page.url) title=$($page.title) ws=$([bool]$page.webSocketDebuggerUrl)" 'DEBUG'
        return (Save-YakuCopilotPageTarget -Port $Port -Page $page)
    }

    $fallback = Select-YakuSingleCdpTarget -Targets $pages
    if ($fallback -and ([string]$fallback.url) -ne 'about:blank') { $fallback = $null }
    if ($fallback) {
        $fallbackWsUrl = ''
        try {
            $fallbackWsUrl = Get-YakuCdpWebSocketUrl -Page $fallback
            try {
                $null = Invoke-YakuCdpMethod -WebSocketUrl $fallbackWsUrl -Method 'Page.navigate' -Params @{ url = $Url } -TimeoutSeconds 10
            } catch {
                Write-YakuLog "Fallback page navigation response not confirmed; reacquiring target. error=$($_.Exception.Message)" 'WARN'
            }
            try { $null = Remove-YakuCdpCachedSocket -WebSocketUrl $fallbackWsUrl } catch {}
            Start-Sleep -Seconds 3
            $pages = @(Get-YakuCdpPages -Port $Port)
            $page = Get-YakuCopilotCachedTarget -Port $Port -Targets $pages
            if (-not $page) { $page = Select-YakuSingleCdpTarget -Targets $pages -RequireCopilotUrl }
            if ($page) {
                Write-YakuLog "Using fallback CDP page after navigation. type=$($page.type) url=$($page.url) title=$($page.title)" 'WARN'
                return (Save-YakuCopilotPageTarget -Port $Port -Page $page)
            }
        } catch { Write-YakuLog "Fallback page navigation failed: $($_.Exception.Message)" 'WARN' }
    }

    if ($created -and $created.webSocketDebuggerUrl) { return (Save-YakuCopilotPageTarget -Port $Port -Page $created) }
    throw 'Copilot のCDPページを取得できませんでした。'
}

function Close-YakuSurplusCopilotTargets {
    param(
        [int]$Port = (Get-YakuCdpPort),
        [Parameter(Mandatory=$true)][string]$KeepTargetId
    )
    if ([string]::IsNullOrWhiteSpace($KeepTargetId)) { return }
    $pages = @()
    try { $pages = @(Get-YakuCdpPages -Port $Port) } catch {
        Write-YakuLog "Surplus Copilot tab scan failed. reason=$($_.Exception.Message)" 'WARN'
        return
    }
    foreach ($target in $pages) {
        if (-not $target -or $target.type -ne 'page') { continue }
        $targetId = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $target -Name 'id' -Default '')
        $targetUrl = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $target -Name 'url' -Default '')
        if ([string]::IsNullOrWhiteSpace($targetId) -or $targetId -eq $KeepTargetId) { continue }
        if (-not (Test-YakuCopilotUrl -Url $targetUrl)) { continue }
        $normalized = (($targetUrl -split '[?#]', 2)[0]).TrimEnd('/').ToLowerInvariant()
        if ($normalized -notin @('https://m365.cloud.microsoft/chat','https://m365.cloud.microsoft/home','https://copilot.cloud.microsoft/chat','https://copilot.cloud.microsoft/home')) { continue }
        try {
            $encodedId = [System.Uri]::EscapeDataString($targetId)
            $null = Invoke-RestMethod -UseBasicParsing -Method Get -Uri "http://127.0.0.1:$Port/json/close/$encodedId" -TimeoutSec 5
            Write-YakuLog "Closed surplus Copilot tab. targetId=$targetId url=$targetUrl" 'INFO'
        } catch {
            Write-YakuLog "Failed to close surplus Copilot tab. targetId=$targetId url=$targetUrl reason=$($_.Exception.Message)" 'WARN'
        }
    }
}

function Repair-YakuCopilotPageResponsiveness {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][int]$Port,
        [Parameter(Mandatory=$true)][string]$Url
    )
    $ping = $null
    try { $ping = Invoke-YakuCdpEval -Page $Page -Expression '1+1' -TimeoutSeconds 3 } catch {}
    if ($null -ne $ping) { return $Page }

    Write-YakuLog 'Copilot target ping timed out; attempting bring-to-front and CDP reconnect.' 'WARN'
    try { Invoke-YakuCdpBringToFront -Page $Page } catch {}
    try {
        $ws = Get-YakuCdpWebSocketUrl -Page $Page
        if (-not [string]::IsNullOrWhiteSpace($ws)) { $null = Remove-YakuCdpCachedSocket -WebSocketUrl $ws }
    } catch {}
    Start-Sleep -Milliseconds 500
    $reacquired = Get-YakuCopilotPage -Port $Port -Url $Url
    try { $ping = Invoke-YakuCdpEval -Page $reacquired -Expression '1+1' -TimeoutSeconds 3 } catch { $ping = $null }
    if ($null -eq $ping) { throw 'COPILOT_TARGET_UNRESPONSIVE: Copilotタブが応答しません。Edge画面を確認して再実行してください。' }
    Write-YakuLog 'Copilot target ping recovered after CDP reconnect.' 'INFO'
    return $reacquired
}

function Receive-YakuWebSocketMessage {
    param(
        [Parameter(Mandatory=$true)][System.Net.WebSockets.ClientWebSocket]$WebSocket,
        [int]$TimeoutSeconds = 30
    )
    $buffer = New-Object byte[] 262144
    $stream = New-Object System.IO.MemoryStream
    $deadline = (Get-Date).AddSeconds([Math]::Max(1, $TimeoutSeconds))
    do {
        $remainingMs = [int][Math]::Max(1, [Math]::Ceiling(($deadline - (Get-Date)).TotalMilliseconds))
        $cts = [System.Threading.CancellationTokenSource]::new()
        $cts.CancelAfter($remainingMs)
        try {
            $segment = [ArraySegment[byte]]::new($buffer)
            $result = $WebSocket.ReceiveAsync($segment, $cts.Token).GetAwaiter().GetResult()
        } catch [System.OperationCanceledException] {
            throw 'CDP response timed out.'
        } finally {
            $null = $cts.Dispose()
        }
        if ($result.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) { throw 'CDP WebSocket closed.' }
        $stream.Write($buffer, 0, $result.Count)
    } until ($result.EndOfMessage)
    return [System.Text.Encoding]::UTF8.GetString($stream.ToArray())
}

$script:YakuCdpSocketCache = @{}
$script:YakuCdpSocketCacheEnabled = $true

function Set-YakuCdpSocketCacheEnabled {
    param([AllowNull()][object]$Enabled)
    $enabledValue = $true
    try {
        if ($null -ne $Enabled) {
            if ($Enabled -is [bool]) { $enabledValue = [bool]$Enabled }
            else {
                $s = ([string]$Enabled).Trim().ToLowerInvariant()
                $enabledValue = ($s -notin @('false','0','no','off','disabled'))
            }
        }
    } catch { $enabledValue = $true }
    if (-not $enabledValue -and $script:YakuCdpSocketCacheEnabled -ne $false) { $null = Clear-YakuCdpSocketCache }
    $script:YakuCdpSocketCacheEnabled = [bool]$enabledValue
}

function New-YakuCdpClientWebSocket {
    param([Parameter(Mandatory=$true)][string]$WebSocketUrl, [int]$ConnectTimeoutSeconds = 15)
    $ws = [System.Net.WebSockets.ClientWebSocket]::new()
    $cts = [System.Threading.CancellationTokenSource]::new()
    $cts.CancelAfter([TimeSpan]::FromSeconds([Math]::Max(1, $ConnectTimeoutSeconds)))
    try { $null = $ws.ConnectAsync([Uri]$WebSocketUrl, $cts.Token).GetAwaiter().GetResult() } finally { $null = $cts.Dispose() }
    if ($ws -isnot [System.Net.WebSockets.ClientWebSocket]) {
        $wsType = if ($null -ne $ws) { $ws.GetType().FullName } else { 'null' }
        throw "New-YakuCdpClientWebSocket produced invalid object type: $wsType"
    }
    return $ws
}

function Get-YakuCdpCachedSocket {
    param([Parameter(Mandatory=$true)][string]$WebSocketUrl, [int]$ConnectTimeoutSeconds = 15)
    if ($null -eq $script:YakuCdpSocketCache) { $script:YakuCdpSocketCache = @{} }
    $entry = $script:YakuCdpSocketCache[$WebSocketUrl]
    if (($null -ne $entry) -and ($entry -isnot [System.Net.WebSockets.ClientWebSocket])) {
        $entryType = if ($null -ne $entry) { $entry.GetType().FullName } else { 'null' }
        try { $null = Write-YakuLog "CDP socket cache contained invalid type: $entryType. Discarding." 'WARN' } catch {}
        try { $null = $script:YakuCdpSocketCache.Remove($WebSocketUrl) } catch {}
        $entry = $null
    }
    if ($entry -and $entry.State -eq [System.Net.WebSockets.WebSocketState]::Open) { return $entry }
    if ($entry) { try { $null = $entry.Dispose() } catch {}; try { $null = $script:YakuCdpSocketCache.Remove($WebSocketUrl) } catch {} }
    $ws = New-YakuCdpClientWebSocket -WebSocketUrl $WebSocketUrl -ConnectTimeoutSeconds $ConnectTimeoutSeconds
    if ($ws -isnot [System.Net.WebSockets.ClientWebSocket]) {
        $wsType = if ($null -ne $ws) { $ws.GetType().FullName } else { 'null' }
        throw "Get-YakuCdpCachedSocket produced invalid object type: $wsType"
    }
    $script:YakuCdpSocketCache[$WebSocketUrl] = $ws
    return $ws
}

function Remove-YakuCdpCachedSocket {
    param([Parameter(Mandatory=$true)][string]$WebSocketUrl)
    if ($null -eq $script:YakuCdpSocketCache) { return }
    $entry = $script:YakuCdpSocketCache[$WebSocketUrl]
    if ($entry) { try { $null = $entry.Dispose() } catch {}; try { $null = $script:YakuCdpSocketCache.Remove($WebSocketUrl) } catch {} }
}

function Clear-YakuCdpSocketCache {
    if ($null -eq $script:YakuCdpSocketCache) { $script:YakuCdpSocketCache = @{}; return }
    foreach ($key in @($script:YakuCdpSocketCache.Keys)) {
        try { $null = $script:YakuCdpSocketCache[$key].Dispose() } catch {}
        try { $null = $script:YakuCdpSocketCache.Remove($key) } catch {}
    }
}

function Invoke-YakuCdpMethod {
    param(
        [Parameter(Mandatory=$true)][string]$WebSocketUrl,
        [Parameter(Mandatory=$true)][string]$Method,
        [hashtable]$Params = @{},
        [int]$TimeoutSeconds = 60
    )
    $requestId = Get-Random -Minimum 1000 -Maximum 99999999
    $payload = @{ id = $requestId; method = $Method; params = $Params } | ConvertTo-Json -Depth 40 -Compress
    $connectTimeout = [int]([Math]::Min([Math]::Max(5, $TimeoutSeconds), 30))
    $useCache = ($script:YakuCdpSocketCacheEnabled -ne $false)
    $wsTail = ''
    try {
        if (-not [string]::IsNullOrWhiteSpace($WebSocketUrl)) {
            if ($WebSocketUrl.Length -gt 20) { $wsTail = $WebSocketUrl.Substring($WebSocketUrl.Length - 20) }
            else { $wsTail = $WebSocketUrl }
        }
    } catch { $wsTail = '' }

    for ($attempt = 0; $attempt -le 1; $attempt++) {
        $ws = $null
        $ownedSocket = $false
        $requestSent = $false
        $timeoutWarnLogged = $false
        try {
            if ($useCache) {
                $ws = Get-YakuCdpCachedSocket -WebSocketUrl $WebSocketUrl -ConnectTimeoutSeconds $connectTimeout
            } else {
                $ws = New-YakuCdpClientWebSocket -WebSocketUrl $WebSocketUrl -ConnectTimeoutSeconds $connectTimeout
                $ownedSocket = $true
            }
            if ($ws -isnot [System.Net.WebSockets.ClientWebSocket]) {
                $wsType = if ($null -ne $ws) { $ws.GetType().FullName } else { 'null' }
                throw "Invoke-YakuCdpMethod received invalid WebSocket object type: $wsType"
            }

            $bytes = [System.Text.Encoding]::UTF8.GetBytes($payload)
            $segment = [ArraySegment[byte]]::new($bytes)
            $sendCts = [System.Threading.CancellationTokenSource]::new()
            $sendCts.CancelAfter([TimeSpan]::FromSeconds($connectTimeout))
            try { $null = $ws.SendAsync($segment, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $sendCts.Token).GetAwaiter().GetResult() } finally { $null = $sendCts.Dispose() }
            $requestSent = $true

            $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
            while ((Get-Date) -lt $deadline) {
                $remaining = [int][Math]::Max(1, [Math]::Ceiling(($deadline - (Get-Date)).TotalSeconds))
                $message = Receive-YakuWebSocketMessage -WebSocket $ws -TimeoutSeconds $remaining
                if ([string]::IsNullOrWhiteSpace($message)) { continue }
                try { $obj = $message | ConvertFrom-Json } catch { continue }
                # Persistent CDP sockets can receive event notifications (no id) or
                # delayed responses from older requests.  Ignore everything except
                # the response matching this request id.
                if ($obj.id -eq $requestId) { return $obj }
            }
            Write-YakuLog "CDP method receive timeout. method=$Method TimeoutSeconds=$TimeoutSeconds requestSent=$requestSent wsTail=$wsTail" 'WARN'
            $timeoutWarnLogged = $true
            throw "CDP method timed out: $Method"
        } catch {
            $errMsg = $_.Exception.Message
            if ($useCache) { $null = Remove-YakuCdpCachedSocket -WebSocketUrl $WebSocketUrl }
            if ($requestSent -and -not $timeoutWarnLogged -and ($errMsg -match 'timed out|timeout')) {
                Write-YakuLog "CDP method receive timeout. method=$Method TimeoutSeconds=$TimeoutSeconds requestSent=$requestSent wsTail=$wsTail error=$errMsg" 'WARN'
                $timeoutWarnLogged = $true
            }
            if ($requestSent -or $attempt -ge 1) { throw }
            $wsType = if ($null -ne $ws) { $ws.GetType().FullName } else { 'null' }
            Write-YakuLog "CDP method retry after connect/send failure. method=$Method attempt=$attempt wsType=$wsType error=$errMsg" 'DEBUG'
        } finally {
            if ($ownedSocket -and $ws) { try { $null = $ws.Dispose() } catch {} }
        }
    }
}

function Invoke-YakuCdpEval {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Expression,
        [int]$TimeoutSeconds = 60
    )
    $params = @{
        expression = $Expression
        awaitPromise = $true
        returnByValue = $true
        userGesture = $true
    }
    $response = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Runtime.evaluate' -Params $params -TimeoutSeconds $TimeoutSeconds
    if ($response.error) { throw ($response.error | ConvertTo-Json -Compress) }
    if ($response.result.exceptionDetails) {
        $details = $response.result.exceptionDetails | ConvertTo-Json -Depth 20 -Compress
        throw "JavaScript evaluation failed: $details"
    }
    return $response.result.result.value
}

function Invoke-YakuCdpBringToFront {
    param([Parameter(Mandatory=$true)]$Page)
    if ($env:YAKULINGO_VERIFY_TIER -eq 'live') { return }
    try { $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Page.bringToFront' -Params @{} -TimeoutSeconds 5 } catch {}
}

function Get-YakuCopilotDomHelperScript {
    return @'
const YakuCopilotDom = (() => {
  const INPUT_SELECTORS = [
    '#m365-chat-editor-target-element',
    '[data-lexical-editor="true"][contenteditable]',
    '[role="textbox"][contenteditable]',
    '[role="combobox"][contenteditable]',
    '[contenteditable="plaintext-only"]',
    '[contenteditable="true"]',
    'textarea:not([readonly])',
    'input[type="text"]:not([readonly])'
  ];
  const RESPONSE_SELECTORS = [
    '[data-content="ai-message"]',
    '.fai-CopilotMessage',
    '.fai-CopilotMessage__content',
    '[class*="ai-message" i]',
    '[role="article"][aria-label*="Copilot" i]',
    '[data-testid="chatOutput"]',
    '[data-message-author-role="assistant"] [data-content-element]',
    'article[data-message-author-role="assistant"]',
    'div[data-message-author-role="assistant"]',
    '[data-author="assistant"]',
    '[data-testid="markdown-reply"]',
    '[data-testid="response-content"]',
    '[data-testid="message-content"]',
    '[data-testid="messageContent"]',
    '[data-testid="chat-message-content"]',
    '[data-testid="assistant-message-content"]',
    '[data-testid*="response" i]',
    '[data-testid*="answer" i]',
    'div[data-message-type="Chat"]',
    '.fai-Response',
    '.assistant-message',
    '.chat-message-assistant',
    '[class*="assistant" i][class*="message" i]',
    '[class*="response" i]'
  ];
  const RESPONSE_BODY_SELECTORS = [
    '[data-testid="markdown-reply"]',
    '.fai-CopilotMessage__content',
    '[data-testid="chatOutput"]',
    '[data-content-element]'
  ];
  const REASONING_PANEL_SELECTOR = [
    '[data-testid*="cot-" i]',
    '[class*="cot-" i]',
    '[data-testid*="activity-panel" i]',
    '[class*="activity-panel" i]',
    '[data-testid*="reasoning" i]',
    '[data-content*="reasoning" i]',
    '[aria-label*="reasoning" i]',
    '[data-testid*="thinking" i]',
    '[data-testid*="thought" i]',
    '[data-testid*="tool-call" i]',
    '[data-testid*="tool-output" i]',
    '[data-testid*="tool-execution" i]',
    '[data-testid*="code-execution" i]',
    '[aria-label*="推論"]',
    '[aria-label*="思考"]',
    '[aria-label*="ツール実行"]'
  ].join(',');
  const USER_MESSAGE_SELECTOR = [
    '[data-content="user-message"]',
    '[data-testid="user-message"]',
    '[data-message-author-role="user"]',
    '[data-testid*="user-message" i]',
    '[data-testid*="usermessage" i]',
    '[data-testid*="user-query" i]',
    '[data-testid*="user-turn" i]',
    '[class*="ChatMyMessage"]:not([class*="ChatMyMessage__"])',
    '[class*="fai-MyMessage"]:not([class*="MyMessage__"])',
    '[class*="UserMessage" i]:not([class*="UserMessage__" i])'
  ].join(',');
  const STOP_SELECTORS = [
    '.fai-SendButton__stopBackground',
    '[data-testid="stopGeneratingButton"]',
    '[data-testid="stop-button"]',
    '[aria-label*="Stop"]',
    '[aria-label*="停止"]',
    '[aria-label*="Cancel"]',
    '[aria-label*="キャンセル"]',
    '[data-testid*="stop" i]'
  ];
  const SEND_BUTTON_SELECTORS = [
    'button[type="submit"][aria-label="送信"]',
    'button[type="submit"][aria-label="Send"]',
    '.fai-SendButton:not([disabled])',
    'button[type="submit"]:not([disabled])',
    'button[aria-label*="送信"]:not([disabled])',
    'button[aria-label*="送る"]:not([disabled])',
    'button[aria-label*="Send"]:not([disabled])',
    'button[title*="送信"]:not([disabled])',
    'button[title*="Send"]:not([disabled])',
    '[data-testid*="send" i]:not([disabled])',
    '[data-automation-id*="send" i]:not([disabled])',
    '[class*="SendButton"]:not([disabled])'
  ];
  const ownerWindow = (el) => (el && el.ownerDocument && el.ownerDocument.defaultView) ? el.ownerDocument.defaultView : window;
  let rootsCache = null;
  let rootsCacheAt = 0;
  const roots = (forceRefresh = false) => {
    const now = Date.now();
    if (!forceRefresh && rootsCache && (now - rootsCacheAt) < 250) return rootsCache;
    const out = [];
    const seen = new Set();
    const add = (root) => {
      if (!root || seen.has(root)) return;
      seen.add(root);
      out.push(root);
      let all = [];
      try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
      for (const el of all) {
        try { if (el.shadowRoot) add(el.shadowRoot); } catch (e) {}
        try {
          if ((el.tagName || '').toLowerCase() === 'iframe' && el.contentDocument) add(el.contentDocument);
        } catch (e) {}
      }
    };
    add(document);
    rootsCache = out;
    rootsCacheAt = now;
    return rootsCache;
  };
  const queryAll = (selectors) => {
    const result = [];
    for (const root of roots()) {
      for (const selector of selectors) {
        try { result.push(...Array.from(root.querySelectorAll(selector)).map(el => ({ el, selector }))); } catch (e) {}
      }
    }
    return result;
  };
  const visible = (el) => {
    if (!el) return false;
    const win = ownerWindow(el);
    let style;
    try { style = win.getComputedStyle(el); } catch (e) { return false; }
    const rect = el.getBoundingClientRect();
    return style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0' && rect.width > 0 && rect.height > 0;
  };
  const getText = (el) => {
    if (!el) return '';
    const tag = (el.tagName || '').toLowerCase();
    if (tag === 'textarea' || tag === 'input') return el.value || '';
    return el.innerText || el.textContent || '';
  };
  const comparableInputText = (el) => getText(el).replace(/[\u200B-\u200D\u2060\uFEFF]/g, '').replace(/\u00A0/g, ' ');
  const rectOnTopPage = (el) => {
    const r = el.getBoundingClientRect();
    let x = r.left;
    let y = r.top;
    let win = ownerWindow(el);
    try {
      while (win && win !== win.parent && win.frameElement) {
        const fr = win.frameElement.getBoundingClientRect();
        x += fr.left;
        y += fr.top;
        win = win.parent;
      }
    } catch (e) {}
    return { left:x, top:y, right:x + r.width, bottom:y + r.height, width:r.width, height:r.height, cx:x + r.width / 2, cy:y + r.height / 2 };
  };
  const describe = (el, selector) => {
    if (!el) return null;
    const r = rectOnTopPage(el);
    return {
      selector: selector || '',
      selectorSource: /m365-chat-editor-target-element|fai-SendButton|button\[type="submit"\]\[aria-label=|gptModeSwitcher/.test(selector || '') ? 'primary' : 'fallback',
      tag: el.tagName || '',
      id: el.id || '',
      role: el.getAttribute('role') || '',
      ariaLabel: el.getAttribute('aria-label') || '',
      title: el.getAttribute('title') || '',
      placeholder: el.getAttribute('placeholder') || '',
      contenteditable: el.getAttribute('contenteditable') || '',
      dataLexical: el.getAttribute('data-lexical-editor') || '',
      className: String(el.className || '').slice(0, 220),
      textLength: getText(el).trim().length,
      rect: { x:Math.round(r.left), y:Math.round(r.top), width:Math.round(r.width), height:Math.round(r.height), cx:Math.round(r.cx), cy:Math.round(r.cy) }
    };
  };
  const labelOf = (el) => [
    el.getAttribute('aria-label'), el.getAttribute('title'), el.getAttribute('data-testid'),
    el.getAttribute('data-automation-id'), el.id, el.className, el.innerText, el.textContent
  ].join(' ');
  const scoreInput = (el, selector) => {
    const text = [selector, el.id, el.getAttribute('role'), el.getAttribute('aria-label'), el.getAttribute('placeholder'), el.className].join(' ').toLowerCase();
    const tag = (el.tagName || '').toLowerCase();
    if (tag === 'input' && (el.getAttribute('type') || '').toLowerCase() === 'search') return -10000;
    let score = 0;
    if (selector.indexOf('m365-chat-editor') >= 0 || text.includes('m365-chat-editor')) score += 500;
    if (text.includes('lexical')) score += 250;
    if (text.includes('textbox') || text.includes('combobox')) score += 160;
    if (el.isContentEditable || (el.getAttribute('contenteditable') || '').length > 0) score += 120;
    if (tag === 'textarea') score += 80;
    if (text.includes('chat') || text.includes('message') || text.includes('prompt') || text.includes('ask') || text.includes('copilot')) score += 80;
    if (text.includes('search') || text.includes('検索') || text.includes('filter')) score -= 400;
    try { if (el.closest('header,nav,[role="search"]')) score -= 250; } catch (e) {}
    const r = rectOnTopPage(el);
    if (r.top > window.innerHeight * 0.25) score += 30;
    if (r.bottom > window.innerHeight * 0.45) score += 40;
    score += Math.min(80, r.width / 10);
    return score;
  };
  const findInput = () => {
    const candidates = [];
    for (const item of queryAll(INPUT_SELECTORS)) {
      const el = item.el;
      if (!visible(el)) continue;
      if (el.disabled || el.readOnly || el.getAttribute('aria-disabled') === 'true') continue;
      const r = rectOnTopPage(el);
      if (r.width < 20 || r.height < 8) continue;
      const s = scoreInput(el, item.selector);
      if (s > -200) candidates.push({ el, selector:item.selector, score:s });
    }
    const seen = new Set();
    const unique = [];
    for (const c of candidates) { if (!seen.has(c.el)) { seen.add(c.el); unique.push(c); } }
    unique.sort((a, b) => a.score - b.score);
    return unique.length ? unique[unique.length - 1] : null;
  };
  const inputCandidates = () => {
    const candidates = [];
    for (const item of queryAll(INPUT_SELECTORS)) {
      const el = item.el;
      const d = describe(el, item.selector);
      d.visible = visible(el);
      d.disabled = !!el.disabled;
      d.readOnly = !!el.readOnly;
      d.ariaDisabled = el.getAttribute('aria-disabled') || '';
      d.score = scoreInput(el, item.selector);
      if (d.visible && !d.disabled && !d.readOnly && d.ariaDisabled !== 'true' && d.rect && d.rect.width >= 20 && d.rect.height >= 8 && d.score > -200) {
        candidates.push({ el, descriptor:d, score:d.score });
      } else {
        candidates.push({ el, descriptor:d, score:-999999 });
      }
    }
    const seen = new Set();
    const unique = [];
    for (const c of candidates) {
      if (seen.has(c.el)) continue;
      seen.add(c.el);
      unique.push(c);
    }
    const sortedValid = unique.filter(c => c.score > -200).sort((a, b) => a.score - b.score);
    const selected = sortedValid.length ? sortedValid[sortedValid.length - 1].el : null;
    const mapped = unique.map((c) => {
      const d = c.descriptor;
      d.selected = !!(selected && c.el === selected);
      d.effectiveScore = c.score;
      return d;
    });
    mapped.sort((a, b) => ((b.selected ? 1 : 0) - (a.selected ? 1 : 0)) || ((b.effectiveScore || -999999) - (a.effectiveScore || -999999)));
    return mapped.slice(0, 24);
  };
  const activeElementRaw = () => {
    let doc = document;
    let el = doc.activeElement;
    for (let i = 0; i < 10; i++) {
      if (!el) break;
      try {
        if ((el.tagName || '').toLowerCase() === 'iframe' && el.contentDocument && el.contentDocument.activeElement) {
          doc = el.contentDocument;
          el = doc.activeElement;
          continue;
        }
      } catch (e) {}
      try {
        if (el.shadowRoot && el.shadowRoot.activeElement) {
          el = el.shadowRoot.activeElement;
          continue;
        }
      } catch (e) {}
      break;
    }
    return el;
  };
  const activeElementInfo = () => {
    const path = [];
    let doc = document;
    let el = doc.activeElement;
    for (let i = 0; i < 10; i++) {
      if (!el) break;
      path.push(describe(el, i === 0 ? 'document.activeElement' : 'deep.activeElement'));
      try {
        if ((el.tagName || '').toLowerCase() === 'iframe' && el.contentDocument && el.contentDocument.activeElement) {
          doc = el.contentDocument;
          el = doc.activeElement;
          continue;
        }
      } catch (e) {
        path.push({ error:'iframe_activeElement_inaccessible', message:String(e && e.message || e) });
      }
      try {
        if (el.shadowRoot && el.shadowRoot.activeElement) {
          el = el.shadowRoot.activeElement;
          continue;
        }
      } catch (e) {}
      break;
    }
    return { element: describe(el, 'activeElement-final'), path };
  };
  const elementFromPointInfo = (x, y) => {
    let doc = document;
    let px = x;
    let py = y;
    const path = [];
    let el = null;
    for (let i = 0; i < 10; i++) {
      try { el = doc.elementFromPoint(px, py); } catch (e) { path.push({ error:'elementFromPoint_failed', message:String(e && e.message || e) }); break; }
      if (!el) break;
      path.push(describe(el, 'elementFromPoint'));
      let descended = false;
      try {
        if (el.shadowRoot && el.shadowRoot.elementFromPoint) {
          const shadowEl = el.shadowRoot.elementFromPoint(px, py);
          if (shadowEl && shadowEl !== el) {
            el = shadowEl;
            path.push(describe(el, 'shadow.elementFromPoint'));
          }
        }
      } catch (e) {}
      try {
        if ((el.tagName || '').toLowerCase() === 'iframe' && el.contentDocument) {
          const r = el.getBoundingClientRect();
          px = px - r.left;
          py = py - r.top;
          doc = el.contentDocument;
          descended = true;
        }
      } catch (e) {
        path.push({ error:'iframe_elementFromPoint_inaccessible', message:String(e && e.message || e) });
      }
      if (!descended) break;
    }
    return { point:{ x:Math.round(x), y:Math.round(y) }, element:describe(el, 'elementFromPoint-final'), path };
  };
  const elementAtInputCenter = () => {
    const input = findInput();
    if (!input) return null;
    const r = rectOnTopPage(input.el);
    return elementFromPointInfo(r.cx, r.cy);
  };
  const selectionInfo = () => {
    const active = activeElementRaw();
    const win = ownerWindow(active) || window;
    let selectedText = '';
    let rangeCount = 0;
    try {
      const sel = win.getSelection ? win.getSelection() : null;
      selectedText = sel ? String(sel.toString()).slice(0, 120) : '';
      rangeCount = sel ? sel.rangeCount : 0;
    } catch (e) {}
    return {
      activeElement: describe(active, 'selection-active-element'),
      activeTextLength: active ? getText(active).trim().length : -1,
      activeTextPreview: active ? getText(active).trim().slice(0, 120) : '',
      selectedTextLength: selectedText.length,
      selectedTextPreview: selectedText,
      rangeCount
    };
  };
  const isFocusedInInput = (inputEl) => {
    if (!inputEl) return false;
    const active = activeElementRaw();
    if (!active) return false;
    try { return active === inputEl || (typeof inputEl.contains === 'function' && inputEl.contains(active)); } catch (e) { return false; }
  };
  const focusInput = async () => {
    const item = findInput();
    if (!item) {
      const body = (document.body?.innerText || '').replace(/\s+/g, ' ').slice(0, 700);
      return { ok:false, focused:false, error:'input_not_found', url:location.href, title:document.title, bodyPreview:body };
    }
    const input = item.el;
    try { ownerWindow(input).focus(); } catch (e) {}
    try { input.scrollIntoView({ block:'center', inline:'nearest', behavior:'instant' }); } catch (e) {}
    await new Promise(r => setTimeout(r, 80));
    try { input.focus({ preventScroll:false }); } catch (e) { try { input.focus(); } catch (_) {} }
    try { input.click(); } catch (e) {}
    const focused = isFocusedInInput(input);
    return { ok:focused, focused, error:focused ? '' : 'input_not_focused', input:describe(input, item.selector), activeElement:activeElementInfo(), textLength:getText(input).trim().length };
  };
  const dispatchInputEvents = (el, data) => {
    try { el.dispatchEvent(new InputEvent('beforeinput', { bubbles:true, cancelable:true, inputType:data ? 'insertText' : 'deleteContentBackward', data:data || null })); } catch (e) {}
    try { el.dispatchEvent(new InputEvent('input', { bubbles:true, inputType:data ? 'insertText' : 'deleteContentBackward', data:data || null })); } catch (e) {}
    try { el.dispatchEvent(new Event('input', { bubbles:true })); } catch (e) {}
    try { el.dispatchEvent(new Event('change', { bubbles:true })); } catch (e) {}
    try { el.dispatchEvent(new KeyboardEvent('keyup', { key:'Process', bubbles:true, composed:true })); } catch (e) {}
  };
  const clearInput = async () => {
    const focused = await focusInput();
    if (!focused.ok) return focused;
    const item = findInput();
    const input = item.el;
    const doc = input.ownerDocument || document;
    const win = ownerWindow(input);
    const tag = (input.tagName || '').toLowerCase();
    try {
      if (tag === 'textarea' || tag === 'input') {
        const proto = tag === 'textarea' ? win.HTMLTextAreaElement.prototype : win.HTMLInputElement.prototype;
        const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
        if (setter) setter.call(input, ''); else input.value = '';
      } else {
        const sel = win.getSelection ? win.getSelection() : null;
        const range = doc.createRange();
        range.selectNodeContents(input);
        if (sel) { sel.removeAllRanges(); sel.addRange(range); }
        try { doc.execCommand('delete', false, null); } catch (e) {}
        input.textContent = '';
      }
    } catch (e) {
      try { input.textContent = ''; } catch (_) {}
    }
    dispatchInputEvents(input, null);
    await new Promise(r => setTimeout(r, 100));
    return { ok:true, input:describe(input, item.selector), textLength:getText(input).trim().length };
  };
  const setTextDirect = async (text) => {
    const cleared = await clearInput();
    if (!cleared.ok) return cleared;
    const item = findInput();
    const input = item.el;
    const doc = input.ownerDocument || document;
    const win = ownerWindow(input);
    const tag = (input.tagName || '').toLowerCase();
    let method = 'direct';
    try {
      try { input.focus(); input.click(); } catch (e) {}
      if (tag === 'textarea' || tag === 'input') {
        const proto = tag === 'textarea' ? win.HTMLTextAreaElement.prototype : win.HTMLInputElement.prototype;
        const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
        if (setter) setter.call(input, text); else input.value = text;
        method = 'value-setter';
      } else {
        let inserted = false;
        try { inserted = doc.execCommand('insertText', false, text); } catch (e) { inserted = false; }
        if (!inserted || getText(input).trim().length < Math.min(20, text.trim().length)) {
          input.textContent = text;
          method = 'textContent';
        } else {
          method = 'execCommand';
        }
      }
      dispatchInputEvents(input, text);
      await new Promise(r => setTimeout(r, 250));
      const len = getText(input).trim().length;
      return { ok: len >= Math.min(20, text.trim().length), method, input:describe(input, item.selector), textLength:len, preview:getText(input).trim().slice(0, 100) };
    } catch (e) {
      return { ok:false, error:'set_text_direct_failed', message:e.message, input:describe(input, item.selector), textLength:getText(input).trim().length };
    }
  };
  const isInsideReasoningPanel = (el) => {
    if (!el || !el.closest) return false;
    try {
      const hit = el.closest(REASONING_PANEL_SELECTOR);
      if (!hit || hit === el) return false;
      // 回答コンテナ自体が推論パネルを内包しているだけで、el 自身が回答本文の場合は除外しない
      return true;
    } catch (e) { return false; }
  };
  const compareDomOrder = (a, b) => {
    if (a === b) return 0;
    try {
      if (a && b && typeof a.compareDocumentPosition === 'function') {
        const pos = a.compareDocumentPosition(b);
        if (pos & Node.DOCUMENT_POSITION_FOLLOWING) return -1;
        if (pos & Node.DOCUMENT_POSITION_PRECEDING) return 1;
      }
    } catch (e) {}
    return 0;
  };
  const userMessageNodes = () => {
    const out = [];
    const seen = new Set();
    for (const root of roots()) {
      let found = [];
      try { found = Array.from(root.querySelectorAll(USER_MESSAGE_SELECTOR)); } catch (e) { found = []; }
      for (const el of found) {
        if (seen.has(el)) continue;
        seen.add(el);
        out.push(el);
      }
    }
    return out.filter(n => !out.some(o => o !== n && typeof o.contains === 'function' && o.contains(n)));
  };
  const userMessageCount = () => userMessageNodes().length;
  const rawResponseNodes = () => {
    const seen = new Set();
    const raw = [];
    for (const item of queryAll(RESPONSE_SELECTORS)) {
      const el = item.el;
      if (seen.has(el)) continue;
      seen.add(el);
      if (isInsideReasoningPanel(el)) continue;
      try { if (el.matches && el.matches(REASONING_PANEL_SELECTOR)) continue; } catch (e) {}
      raw.push({ el, selector:item.selector });
    }
    // 同じ応答の外側コンテナと内側要素が両方マッチした場合、最外側ノードのみを残す
    const outer = raw.filter(item => !raw.some(other => other.el !== item.el && typeof other.el.contains === 'function' && other.el.contains(item.el)));
    const list = outer.length ? outer : raw;
    list.sort((a, b) => compareDomOrder(a.el, b.el));
    return list;
  };
  const extractResponseTextFromNode = (node) => {
    if (!node) return '';
    try {
      const bodies = Array.from(node.querySelectorAll(RESPONSE_BODY_SELECTORS.join(','))).filter(b => !isInsideReasoningPanel(b));
      for (let j = bodies.length - 1; j >= 0; j--) {
        const t = extractText(bodies[j]);
        if (t && t.trim()) return t.trim();
      }
      if (bodies.length > 0) return '';
    } catch (e) {}
    return extractText(node).trim();
  };
  const responseElements = () => {
    const out = [];
    for (const item of rawResponseNodes()) {
      const text = extractResponseTextFromNode(item.el);
      if (!text) continue;
      if (!visible(item.el) && text.length < 20) continue;
      out.push({ el:item.el, selector:item.selector, text, rect:rectOnTopPage(item.el) });
    }
    return out;
  };
  const responseElementCount = () => {
    let count = 0;
    for (const item of rawResponseNodes()) {
      const text = (item.el.innerText || item.el.textContent || '').trim();
      if (!text) continue;
      if (!visible(item.el) && text.length < 20) continue;
      count++;
    }
    return count;
  };
  const decodeHtmlEntities = (text) => {
    const textarea = document.createElement('textarea');
    textarea.innerHTML = text;
    return textarea.value;
  };
  const extractText = (element) => {
    if (!element) return '';
    try {
      const clone = element.cloneNode(true);
      // ストリーミング中の [data-testid="markdown-reply"] には aria-hidden="true" が付く実測挙動があるため
      // [aria-hidden="true"] の一律削除は行わず、アイコン・引用番号装飾と CoT/推論パネルのみ除外する。
      clone.querySelectorAll('script,style,svg,button,i[aria-hidden="true"],sup[aria-hidden="true"],span[role="presentation"][aria-hidden="true"],span[class*="citation" i][aria-hidden="true"],a[class*="citation" i][aria-hidden="true"],.fui-Icon[aria-hidden="true"]').forEach(el => el.remove());
      try { clone.querySelectorAll(REASONING_PANEL_SELECTOR).forEach(el => el.remove()); } catch (e) {}
      clone.querySelectorAll('ol').forEach(ol => {
        const start = parseInt(ol.getAttribute('start') || '1', 10);
        Array.from(ol.children).forEach((li, index) => {
          if ((li.tagName || '').toLowerCase() === 'li') li.insertBefore(document.createTextNode((start + index) + '. '), li.firstChild);
        });
      });
      let html = clone.innerHTML || '';
      let text = html
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<\/(p|div|li|tr|h[1-6]|section|article)>/gi, '\n')
        .replace(/<li[^>]*>/gi, '\n')
        .replace(/<[^>]+>/g, '')
        .replace(/\u00a0/g, ' ')
        .replace(/\n{3,}/g, '\n\n');
      text = decodeHtmlEntities(text).trim();
      if (text) return text;
    } catch (e) {}
    return (element.innerText || element.textContent || '').trim();
  };
  const latestResponse = () => {
    const list = responseElements();
    if (!list.length) return { text:'', selector:'', count:0 };
    // 最小化・スクロールで崩れる rect.bottom ソートは使わず、DOM 出現順で末尾の非空応答を採用する。
    const last = list[list.length - 1];
    return { text:last.text, selector:last.selector, count:list.length, rect:{ x:Math.round(last.rect.left), y:Math.round(last.rect.top), width:Math.round(last.rect.width), height:Math.round(last.rect.height) } };
  };
  const thinkingInfo = () => {
    const selectors = [
      '[data-testid="loading-message"]',
      '[data-testid*="cot-" i]',
      '[class*="cot-" i]',
      '[data-testid*="activity-panel" i]',
      '[class*="activity-panel" i]',
      '[data-testid*="reasoning" i]',
      '[data-content*="reasoning" i]',
      '[data-testid*="thought" i]',
      '[aria-busy="true"]',
      '[role="progressbar"]',
      'details',
      'summary',
      '[role="status"]',
      '[aria-live="polite"]',
      '[aria-live="assertive"]',
      '[data-testid*="thinking" i]',
      '[data-testid*="progress" i]',
      '[class*="thinking" i]',
      '[class*="generating" i]'
    ];
    const pattern = /コーディングと実行|コードを実行|\d+\s*(?:ms|[ms]|秒|分)\s*間の推論|推論(?:中|しています)|分析(?:中|しています)|Coding and executing|Reasoned for\s+\d+|thinking(?:\.\.\.|…|\s+for\s+\d+)|reasoning(?:\.\.\.|…|\s+for\s+\d+)|working|checking|searching|analy[sz]ing|generating|preparing|organizing|gathering|処理中|整理しています|情報を整理|確認しています|確認中|考えています|考え中|調べています|検索しています|処理しています|回答を準備|準備しています|作成しています/i;
    const progressTextRx = /コーディングと実行|コードを実行|\d+\s*(?:ms|[ms]|秒|分)\s*間の推論|推論(?:中|しています)|分析(?:中|しています)|Coding and executing|Reasoned for\s+\d+|Thinking(?:\.\.\.|…|\s+for\s+\d+)|Reasoning(?:\.\.\.|…|\s+for\s+\d+)|Analy[sz]ing\b/i;
    const chromeSel = 'nav,header,footer,aside,[role="navigation"],[role="banner"],[role="contentinfo"],[role="complementary"],[role="dialog"],[role="alertdialog"],[role="menu"],[role="toolbar"],.fui-DialogSurface';
    const inputItem = findInput();
    const inputEl = inputItem ? inputItem.el : null;
    const inputScope = inputEl ? chatInputScope(inputEl) : null;
    const inputRect = inputEl ? rectOnTopPage(inputEl) : null;
    const respNodes = rawResponseNodes();
    const lastRespEl = respNodes.length ? respNodes[respNodes.length - 1].el : null;
    const lastRespRect = lastRespEl ? rectOnTopPage(lastRespEl) : null;
    const users = userMessageNodes();
    const lastUser = users.length ? users[users.length - 1] : null;
    const isNearComposerOrLatestResponse = (el) => {
      try { if (inputScope && inputScope.contains(el)) return true; } catch (e) {}
      try { if (lastRespEl && (lastRespEl === el || lastRespEl.contains(el))) return true; } catch (e) {}
      try {
        if (lastUser && (el.compareDocumentPosition(lastUser) & Node.DOCUMENT_POSITION_FOLLOWING)) return false;
        if (lastUser && (lastUser.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING)) {
          if (!inputEl || (inputEl.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_PRECEDING)) return true;
        }
      } catch (e) {}
      const r = rectOnTopPage(el);
      if (inputRect && Math.abs((r.cy || 0) - (inputRect.cy || 0)) <= 180) return true;
      if (lastRespRect && r.bottom >= (lastRespRect.top - 80) && r.top <= (lastRespRect.bottom + 180)) return true;
      return false;
    };
    const seen = new Set();
    for (const item of queryAll(selectors)) {
      const el = item.el;
      if (seen.has(el)) continue;
      seen.add(el);
      if (!visible(el)) continue;
      if (inputEl && (el === inputEl || (typeof el.contains === 'function' && el.contains(inputEl)) || (typeof inputEl.contains === 'function' && inputEl.contains(el)))) continue;
      try { if (el.closest && el.closest(chromeSel)) continue; } catch (e) {}
      const text = (getText(el) || '').replace(/\s+/g, ' ').trim();
      const label = (labelOf(el) || '').replace(/\s+/g, ' ').trim();
      const selLower = String(item.selector || '').toLowerCase();
      const isBusyOrProgress = selLower.indexOf('aria-busy') >= 0 || selLower.indexOf('progressbar') >= 0;
      const structural = selLower.indexOf('loading-message') >= 0 ||
        selLower.indexOf('cot-') >= 0 ||
        selLower.indexOf('activity-panel') >= 0 ||
        selLower.indexOf('reasoning') >= 0 ||
        isBusyOrProgress;
      const isDetails = selLower === 'details' || selLower === 'summary';
      if (isDetails && !progressTextRx.test(text + ' ' + label)) continue;
      if (!structural && !pattern.test(text + ' ' + label)) continue;
      let inChatArea = false;
      try { inChatArea = !!el.closest('main,[role="main"],article,[data-message-author-role="assistant"],[data-content="ai-message"],.fai-CopilotMessage'); } catch (e) {}
      if (isBusyOrProgress && (!inChatArea || !isNearComposerOrLatestResponse(el))) continue;
      const semanticStatus = (el.getAttribute('role') || '').toLowerCase() === 'status' || !!el.getAttribute('aria-live') || el.getAttribute('aria-busy') === 'true' || (el.getAttribute('role') || '').toLowerCase() === 'progressbar';
      if (!structural && !inChatArea && !semanticStatus && !/thinking|generating/i.test(selLower)) continue;
      return { active:true, selector:item.selector, textLength:text.length, preview:text.slice(0, 120) };
    }
    // /home 会話エリア内の進捗テキスト（ユーザー発言より後・入力欄より前・ボタン除外）をフォールバック検出
    if (lastUser) {
      const protectedSel = RESPONSE_SELECTORS.concat([USER_MESSAGE_SELECTOR, '#m365-chat-editor-target-element', 'textarea', 'input', '[role="textbox"]', '[contenteditable="true"]', 'button', '[role="button"]', 'a']).join(',');
      for (const root of roots()) {
        let nodes = [];
        try { nodes = Array.from(root.querySelectorAll('div,span,p')); } catch (e) { nodes = []; }
        for (const el of nodes) {
          if (seen.has(el) || !visible(el)) continue;
          try {
            if (!(lastUser.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
            if (inputEl && !(inputEl.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_PRECEDING)) continue;
            if (el.closest(chromeSel) || el.closest(protectedSel) || el.querySelector(protectedSel)) continue;
          } catch (e) { continue; }
          const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
          if (!text || text.length > 120 || !progressTextRx.test(text)) continue;
          return { active:true, selector:'chat-progress-text', textLength:text.length, preview:text.slice(0, 120) };
        }
      }
    }
    return { active:false, selector:'', textLength:0, preview:'' };
  };
  const isExcludedStopLabel = (rawLabel) => /共有|shar(?:e|ing)|録音|録画|record|音声|voice|マイク|microphone|読み上げ|read\s*aloud|speak|dictat|ディクテーション/i.test(String(rawLabel || ''));
  const isStopLabel = (rawLabel) => {
    const s = String(rawLabel || '').replace(/\s+/g, ' ').trim();
    if (!s || s.length > 60) return false;
    if (isExcludedStopLabel(s)) return false;
    return /^(?:応答の?生成を停止|生成を停止|応答を停止|停止する|停止|Stop(?:\s+generating|\s+responding)?)(?:\s*[（(](?:Esc|Escape)[)）])?$/i.test(s);
  };
  const findStopButton = (strictOnly = false) => {
    const inputItem = findInput();
    const inputRect = inputItem ? rectOnTopPage(inputItem.el) : null;
    const inputScope = inputItem ? chatInputScope(inputItem.el) : null;
    const sendSlotRects = [];
    for (const sItem of queryAll(['.fai-SendButton', '[class*="SendButton"]'])) {
      if (visible(sItem.el)) sendSlotRects.push(rectOnTopPage(sItem.el));
    }
    const seen = new Set();
    const strictItems = queryAll(STOP_SELECTORS).map(x => ({ el:x.el, selector:x.selector, fromStopSelector:true }));
    const genericItems = strictOnly ? [] : queryAll(['button', '[role="button"]']).map(x => ({ el:x.el, selector:x.selector, fromStopSelector:false }));
    const candidates = strictItems.concat(genericItems);
    for (const item of candidates) {
      let el = item.el;
      try { el = item.el.closest('button,[role="button"],a') || item.el; } catch (e) {}
      if (!el || seen.has(el)) continue;
      seen.add(el);
      if (!visible(el) || el.disabled || el.getAttribute('aria-disabled') === 'true') continue;
      const dialog = closestDialog(el);
      if (dialog && !dialogContainsChatInput(dialog)) continue;
      try { if (el.closest('nav,aside,[role="navigation"],[role="complementary"]')) continue; } catch (e) {}
      const tag = (el.tagName || '').toLowerCase();
      const isControl = tag === 'button' || tag === 'a' || (el.getAttribute('role') || '').toLowerCase() === 'button';
      if (!isControl) continue;
      const ownLabels = [
        el.getAttribute('aria-label'),
        el.getAttribute('title'),
        el.innerText || el.textContent,
        item.el !== el ? item.el.getAttribute('aria-label') : '',
        item.el !== el ? item.el.getAttribute('title') : ''
      ];
      if (ownLabels.some(isExcludedStopLabel)) continue;
      const isExplicitStopStructural = item.fromStopSelector && (
        item.selector === '.fai-SendButton__stopBackground' ||
        item.selector === '[data-testid="stopGeneratingButton"]' ||
        item.selector === '[data-testid="stop-button"]'
      );
      const matchedStopLabel = ownLabels.some(isStopLabel);
      if (!matchedStopLabel && !isExplicitStopStructural) continue;
      const r = rectOnTopPage(el);
      const inMainChatArea = r.bottom > 0 && r.top < (window.innerHeight || 10000) + 120;
      let inInputScope = false;
      try { inInputScope = !!(inputScope && (inputScope.contains(el) || inputScope.contains(item.el))); } catch (e) {}
      const hasSendBtnClass = /fai-SendButton/i.test(String(el.className || '') + ' ' + String(item.el.className || ''));
      const nearSendSlot = sendSlotRects.some(sr => Math.abs((r.cx || 0) - (sr.cx || 0)) < 120 && Math.abs((r.cy || 0) - (sr.cy || 0)) < 100);
      const nearComposerSend = inputRect ? (Math.abs((r.cx || 0) - (inputRect.right || inputRect.cx || 0)) < 180 && Math.abs((r.cy || 0) - (inputRect.cy || inputRect.bottom || 0)) < 140) : false;
      const inComposerOrSendArea = inInputScope || hasSendBtnClass || nearSendSlot || nearComposerSend;
      const allowedArea = isExplicitStopStructural ? (inComposerOrSendArea || !inputItem) : inComposerOrSendArea;
      if (inMainChatArea && allowedArea) {
        const displayLabel = ownLabels.find(isStopLabel) || String(el.getAttribute('aria-label') || el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim();
        return { el, label:displayLabel.slice(0, 200), selector:item.selector, fromStopSelector:!!item.fromStopSelector, rect:r };
      }
    }
    return null;
  };
  const hasStop = () => !!findStopButton(false);
  const clickStopButton = async () => {
    // 応答完了時の自動停止クリックは STOP_SELECTORS 由来の厳密候補のみに限定する
    const c = findStopButton(true);
    if (!c) return { ok:false, reason:'stop_button_not_found' };
    const el = c.el;
    const before = state();
    try { el.scrollIntoView({ block:'center', inline:'nearest', behavior:'instant' }); } catch (e) {}
    await new Promise(r => setTimeout(r, 80));
    try {
      el.dispatchEvent(new PointerEvent('pointerdown', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('mousedown', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new MouseEvent('mouseup', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      try { el.click(); } catch (e) {}
    } catch (e) {
      try { el.click(); } catch (_) { return { ok:false, reason:'stop_click_failed', message:e.message, before }; }
    }
    await new Promise(r => setTimeout(r, 700));
    return { ok:true, method:'stop-button-click', label:c.label, button:describe(el, c.selector), before, after:state() };
  };
  const generating = () => hasStop();
  const actionableSendElement = (matchedEl) => {
    if (!matchedEl) return null;
    try {
      const direct = matchedEl.closest('button,[role="button"]');
      if (direct) return direct;
    } catch (e) {}
    return matchedEl;
  };
  const closestDialog = (el) => {
    if (!el) return null;
    try { return el.closest('[role="dialog"],[role="alertdialog"],.fui-DialogSurface,dialog[open]'); } catch (e) { return null; }
  };
  const dialogContainsChatInput = (dialog) => {
    if (!dialog) return false;
    const input = findInput();
    try { return !!(input && dialog.contains(input.el)); } catch (e) { return false; }
  };
  // R3-02：ダイアログ判定用（広い）。モーダルの文面にだけ使う（R2-04 で追加した本人確認・認証・承認・MFA 等を含む）。
  const isSecurityDialogText = (text) => /security\s*check|verify\s+(?:that\s+)?you(?:'re|\s+are)\s+(?:a\s+)?human|captcha|are\s+you\s+a\s+robot|not\s+a\s+robot|unusual\s+activity|\b(?:identity|verify|approve|mfa|2fa|authenticator)\b|セキュリティ\s*(?:チェック|確認)|ロボットではない|人間であることを確認|本人確認|追加の確認|多要素|認証|承認|不審なアクティビティ/i.test(String(text || ''));
  // R3-02：通知・バナー走査用（狭い）。CAPTCHA・セキュリティ確認・人間であることの確認など明確な語だけに一致させ、
  // 「認証」「承認」「verify」等を含む一般のお知らせで COPILOT_SECURITY_CHECK 停止しないようにする。
  const isSecurityNoticeText = (text) => /security\s*check|verify\s+(?:that\s+)?you(?:'re|\s+are)\s+(?:a\s+)?human|captcha|are\s+you\s+a\s+robot|not\s+a\s+robot|unusual\s+activity|セキュリティ\s*(?:チェック|確認)|ロボットではない|人間であることを確認|本人確認が必要|不審なアクティビティ/i.test(String(text || ''));
  const isLoginDialogText = (text) => /サインイン|ログイン|sign\s*in|log\s*in|セッション(?:の有効期限)?が切れ|session\s+(?:has\s+)?expired|再度サインイン|パスワード|password|verification\s*code|確認コード/i.test(String(text || ''));
  const isAnnouncementDialogText = (text) => /新機能|お知らせ|アップデート|新しいモデル|ヒント|チュートリアル|はじめよう|ようこそ|what'?s\s+new|new\s+feature|announcement|introducing|welcome\s+to|get\s+started|release\s+notes|\btips?\b/i.test(String(text || ''));
  const ownDialogButtonLabels = (b) => [b.getAttribute('aria-label'), b.getAttribute('title'), b.innerText || b.textContent]
    .map(v => String(v || '').replace(/\s+/g, ' ').trim())
    .filter(Boolean);
  const isExactSafeCloseButton = (b) => {
    const labels = ownDialogButtonLabels(b);
    if (!labels.length) return false;
    if (labels.some(l => /send|submit|\u9001\u4fe1|\u9001\u308b/i.test(l))) return false;
    return labels.some(l => /^(?:cancel|\u30ad\u30e3\u30f3\u30bb\u30eb|close|\u9589\u3058\u308b|[\u00d7\u2715x])$/i.test(l));
  };
  const blockingDialogs = () => {
    const found = [];
    const seen = new Set();
    for (const item of queryAll(['[role="dialog"]', '[role="alertdialog"]', '.fui-DialogSurface', 'dialog[open]'])) {
      const dialog = item.el;
      if (seen.has(dialog) || !visible(dialog) || dialogContainsChatInput(dialog)) continue;
      seen.add(dialog);
      const aria = String(dialog.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim();
      const text = (aria ? aria + ' ' : '') + getText(dialog).replace(/\s+/g, ' ').trim();
      const classText = String(dialog.className || '');
      const combined = classText + ' ' + text;
      const securityCheckLike = isSecurityDialogText(combined);
      const loginLike = !securityCheckLike && isLoginDialogText(combined);
      const surveyLike = !securityCheckLike && !loginLike && /obf-|\u3054\u610f\u898b|\u30d5\u30a3\u30fc\u30c9\u30d0\u30c3\u30af|\u52e7\u3081\u308b\u53ef\u80fd\u6027|survey|feedback|recommend/i.test(combined);
      const announcementLike = !securityCheckLike && !loginLike && !surveyLike && isAnnouncementDialogText(combined);
      const controls = Array.from(dialog.querySelectorAll('button,[role="button"]')).filter(visible);
      let safeClose = null;
      if (surveyLike || announcementLike) {
        safeClose = controls.find(isExactSafeCloseButton) || null;
        if (!safeClose && surveyLike) {
          safeClose = controls.find(b => {
            const joined = ownDialogButtonLabels(b).join(' ');
            return /cancel|\u30ad\u30e3\u30f3\u30bb\u30eb|close|\u9589\u3058\u308b/i.test(joined) && !/send|submit|\u9001\u4fe1|\u9001\u308b/i.test(joined);
          }) || null;
        }
      }
      found.push({ dialog, selector:item.selector, text:text.trim(), classText, surveyLike, announcementLike, securityCheckLike, loginLike, safeClose });
    }
    return found;
  };
  const blockingDialogInfo = () => {
    const dialogs = blockingDialogs();
    if (!dialogs.length) return null;
    const d = dialogs.find(x => x.securityCheckLike) || dialogs.find(x => x.loginLike) || dialogs.find(x => x.surveyLike) || dialogs.find(x => x.announcementLike) || dialogs[0];
    return {
      selector:d.selector,
      className:d.classText.slice(0, 260),
      textPreview:d.text.slice(0, 240),
      surveyLike:!!d.surveyLike,
      announcementLike:!!d.announcementLike,
      securityCheckLike:!!d.securityCheckLike,
      loginLike:!!d.loginLike,
      safeCloseAvailable:!!d.safeClose,
      safeCloseLabel:d.safeClose ? (ownDialogButtonLabels(d.safeClose)[0] || '').slice(0, 100) : ''
    };
  };
  const closeBlockingDialog = async () => {
    const dialogs = blockingDialogs();
    if (!dialogs.length) return { ok:true, reason:'no-blocking-dialog' };
    // セキュリティ確認・サインイン系ダイアログは絶対に自動クリックしない
    const sec = dialogs.find(x => x.securityCheckLike);
    if (sec) return { ok:false, reason:'security-check-dialog-not-auto-closed', dialog:blockingDialogInfo() };
    const loginDlg = dialogs.find(x => x.loginLike);
    if (loginDlg) return { ok:false, reason:'login-dialog-not-auto-closed', dialog:blockingDialogInfo() };
    // R2-04: 自動クローズはアンケートと既知のお知らせのみに限定。未分類ダイアログは閉じずに返す。
    const d = dialogs.find(x => x.surveyLike) || dialogs.find(x => x.announcementLike);
    if (!d) return { ok:false, reason:'unclassified-dialog-not-auto-closed', dialog:blockingDialogInfo() };
    if (!d.safeClose) return { ok:false, reason:'safe-close-control-not-found', dialog:blockingDialogInfo() };
    const label = (ownDialogButtonLabels(d.safeClose)[0] || labelOf(d.safeClose) || '').replace(/\s+/g, ' ').trim();
    if (/send|submit|\u9001\u4fe1|\u9001\u308b/i.test(label)) return { ok:false, reason:'unsafe-send-control-rejected', dialog:blockingDialogInfo() };
    try { d.safeClose.click(); } catch (e) { return { ok:false, reason:'safe-close-click-failed', message:String(e && e.message || e), dialog:blockingDialogInfo() }; }
    await new Promise(r => setTimeout(r, 500));
    const remaining = blockingDialogs();
    return { ok:remaining.length === 0, reason:remaining.length === 0 ? 'blocking-dialog-closed' : 'blocking-dialog-remains', clickedLabel:label, remainingCount:remaining.length, dialog:remaining.length ? blockingDialogInfo() : null };
  };
  const tempChatState = () => {
    const rx = /一時的なチャット|一時チャット|temporary chat/i;
    const lab = (e) => ((e.getAttribute('aria-label') || '') + ' ' + (e.getAttribute('title') || '') + ' ' + (e.textContent || '')).replace(/\s+/g, ' ').trim();
    const isOn = (e) => ['aria-pressed', 'aria-checked', 'aria-selected'].some(a => e.getAttribute(a) === 'true');
    const toggleSel = 'button,[role="button"],[role="switch"],[role="checkbox"],[role="menuitemcheckbox"],[role="tab"],[aria-pressed],[aria-checked]';
    const toggles = [];
    const seenToggles = new Set();
    for (const root of roots()) {
      let found = [];
      try { found = Array.from(root.querySelectorAll(toggleSel)); } catch (e) { found = []; }
      for (const e of found) {
        if (seenToggles.has(e)) continue;
        seenToggles.add(e);
        const l = lab(e);
        if (!l || l.length > 120 || !rx.test(l)) continue;
        toggles.push({ el:e, label:l.slice(0, 80), on:isOn(e) });
      }
    }
    const banners = [];
    const bannerSel = '[data-testid*="temporary" i],[data-testid*="tempchat" i],[data-testid*="temp-chat" i],[class*="temporarychat" i],[class*="temporary-chat" i],[class*="tempchat" i],[role="status"],[role="note"],[role="banner"],[role="alert"]';
    for (const root of roots()) {
      let found = [];
      try { found = Array.from(root.querySelectorAll(bannerSel)); } catch (e) { found = []; }
      for (const e of found) {
        if (!visible(e)) continue;
        try { if (e.matches(toggleSel)) continue; } catch (_) {}
        if (toggles.some(t => e.contains(t.el) || t.el.contains(e))) continue;
        const l = lab(e);
        if (!l || l.length > 200 || !rx.test(l) || /オフ|無効|\boff\b|disabled/i.test(l)) continue;
        banners.push(l.slice(0, 80));
      }
    }
    const pressed = toggles.filter(t => t.on);
    return {
      on: pressed.length > 0 || banners.length > 0,
      toggle: pressed.length ? pressed[0].label : '',
      pressedCount: pressed.length,
      toggleCount: toggles.length,
      banner: banners[0] || '',
      hasPressedToggle: pressed.length > 0
    };
  };
  const disableTempChat = async () => {
    const rx = /一時的なチャット|一時チャット|temporary chat/i;
    const lab = (e) => ((e.getAttribute('aria-label') || '') + ' ' + (e.getAttribute('title') || '') + ' ' + (e.textContent || '')).replace(/\s+/g, ' ').trim();
    const isOn = (e) => ['aria-pressed', 'aria-checked', 'aria-selected'].some(a => e.getAttribute(a) === 'true');
    const toggleSel = 'button,[role="button"],[role="switch"],[role="checkbox"],[role="menuitemcheckbox"],[role="tab"],[aria-pressed],[aria-checked]';
    for (const root of roots()) {
      let found = [];
      try { found = Array.from(root.querySelectorAll(toggleSel)); } catch (e) { found = []; }
      for (const e of found) {
        if (!visible(e) || !isOn(e)) continue;
        const l = lab(e);
        if (!l || l.length > 120 || !rx.test(l)) continue;
        try { e.click(); } catch (err) { return { clicked:false, reason:'temp_chat_toggle_click_failed', message:String(err && err.message || err), label:l.slice(0, 80) }; }
        await new Promise(r => setTimeout(r, 350));
        return { clicked:true, label:l.slice(0, 80), after:tempChatState() };
      }
    }
    return { clicked:false, reason:'temp_chat_toggle_not_found' };
  };
  const copilotIssueInfo = (latestRespObj) => {
    const dialogs = blockingDialogs();
    const sec = dialogs.find(d => d.securityCheckLike);
    if (sec) {
      return { kind:'security_check', errorCode:'COPILOT_SECURITY_CHECK', source:'dialog', preview:sec.text.slice(0, 200) };
    }
    // R3-B：上限は「達した」意味だけに一致させる（approaching / almost reached / 上限に達しそう 等の警告文には一致しない）。
    const rateLimitRx = /too\s+many\s+requests|rate[\s-]*limited|\b(?:limit|quota)\s+(?:has\s+been\s+|was\s+)?(?:reached|exceeded)|(?<!almost\s|nearly\s|close\s+to\s|approaching\s)(?:reached|hit|exceeded)\s+(?:your|the|our)\s+(?:daily\s+|weekly\s+|message\s+|usage\s+|conversation\s+|rate\s+)?(?:limit|quota)|リクエストが多すぎ|リクエスト数が上限に達|(?:利用|使用|メッセージ|会話)(?:の)?(?:回数)?(?:の)?上限に達し(?!そう|かけ)|制限に達し(?!そう|かけ)|しばらく(?:時間を(?:置|お)いて|して)から/i;
    const autoFallbackRx = /(?:Auto|自動)\s*を使用|using\s+(?:Auto|automatic)|switched\s+(?:you\s+)?to\s+(?:Auto|automatic)/i;
    const busyRx = /混み合って|混雑して|high\s+demand|temporarily\s+unavailable|service\s+is\s+(?:busy|overloaded)|サーバーが混雑|現在大変混み合って/i;
    const replyErrorRx = /申し訳ございません[。\s]*(?:問題が発生しました|エラーが発生しました)|問題が発生しました|エラーが発生しました|something\s+went\s+wrong|an\s+error\s+occurred|couldn['’]t\s+generate\s+a\s+response/i;
    const refusalRx = /^(?:申し訳ございません[\s\S]{0,400}(?:応答|回答|対応)できません(?:でした)?|それに応答できません(?:でした)?|(?:sorry[\s\S]{0,120})?(?:i\s+cannot|i\s+can't|unable\s+to)\s+(?:respond|complete|help|translate|assist)[\s\S]{0,400})[。.!?\s]*$/i;
    const noticeSel = '[role="alert"],[role="status"],.fui-MessageBar,[data-testid*="banner" i],[data-testid*="toast" i]';
    const protectedSel = RESPONSE_SELECTORS.concat([USER_MESSAGE_SELECTOR, REASONING_PANEL_SELECTOR, '#m365-chat-editor-target-element', 'textarea', 'input', '[role="textbox"]', '[contenteditable="true"]']).join(',');
    const navSel = 'nav,aside,[role="navigation"],[role="complementary"]';
    const outputMarkerRx = /YAKULINGO_END:|FULL_TEXT\s*:|JAPANESE_TEXT\s*:|\[\[ID:\d+\]\]/i;
    const noticeTexts = [];
    for (const item of queryAll([noticeSel])) {
      const n = item.el;
      if (!visible(n)) continue;
      // role の無い aria-live 領域（読み上げ用ライブリージョン等）は通知対象外にする
      if (n.hasAttribute('aria-live') && !String(n.getAttribute('role') || '').trim()) continue;
      try { if (n.closest(protectedSel) || n.querySelector(protectedSel) || n.closest(navSel)) continue; } catch (e) { continue; }
      const t = (getText(n) || '').replace(/\s+/g, ' ').trim();
      if (!t || t.length > 600 || outputMarkerRx.test(t) || noticeTexts.includes(t)) continue;
      noticeTexts.push(t);
    }
    for (const t of noticeTexts) {
      if (isSecurityNoticeText(t)) return { kind:'security_check', errorCode:'COPILOT_SECURITY_CHECK', source:'notice', preview:t.slice(0, 200) };
      if (rateLimitRx.test(t) && !autoFallbackRx.test(t)) return { kind:'rate_limit', errorCode:'COPILOT_RATE_LIMIT', source:'notice', preview:t.slice(0, 200) };
      if (busyRx.test(t)) return { kind:'busy', errorCode:'COPILOT_BUSY', source:'notice', preview:t.slice(0, 200) };
      if (replyErrorRx.test(t)) return { kind:'reply_error', errorCode:'COPILOT_REPLY_ERROR', source:'notice', preview:t.slice(0, 200) };
    }
    const latest = latestRespObj || latestResponse();
    const replyText = String((latest && latest.text) || '').trim();
    if (replyText && replyText.length <= 1200 && !outputMarkerRx.test(replyText)) {
      if (rateLimitRx.test(replyText) && !autoFallbackRx.test(replyText)) return { kind:'rate_limit', errorCode:'COPILOT_RATE_LIMIT', source:'reply', preview:replyText.slice(0, 200) };
      if (busyRx.test(replyText)) return { kind:'busy', errorCode:'COPILOT_BUSY', source:'reply', preview:replyText.slice(0, 200) };
      if (replyErrorRx.test(replyText)) return { kind:'reply_error', errorCode:'COPILOT_REPLY_ERROR', source:'reply', preview:replyText.slice(0, 200) };
      if (refusalRx.test(replyText)) return { kind:'refusal', errorCode:'COPILOT_REFUSAL', source:'reply', preview:replyText.slice(0, 200) };
    }
    return null;
  };
  const chatInputScope = (input) => {
    if (!input) return null;
    try {
      const explicit = input.closest('.fai-BebopLiteChatInput__inputWrapper,form,[data-testid*="chat-input" i]');
      if (explicit) return explicit;
    } catch (e) {}
    let node = input.parentElement;
    for (let depth = 0; node && depth < 8; depth++, node = node.parentElement) {
      if ((node.tagName || '').toLowerCase() === 'body') break;
      try { if (node.querySelector(SEND_BUTTON_SELECTORS.join(','))) return node; } catch (e) {}
    }
    return input.parentElement;
  };
  const rankSendButtons = () => {
    const inputItem = findInput();
    const inputRect = inputItem ? rectOnTopPage(inputItem.el) : null;
    const inputScope = inputItem ? chatInputScope(inputItem.el) : null;
    const raw = queryAll(SEND_BUTTON_SELECTORS);
    const seen = new Set();
    const out = [];
    for (const item of raw) {
      const matchedEl = item.el;
      const el = actionableSendElement(matchedEl) || matchedEl;
      if (seen.has(el)) continue;
      seen.add(el);
      const matchedLabel = labelOf(matchedEl);
      const actionLabel = labelOf(el);
      const label = (actionLabel + ' ' + matchedLabel).trim();
      const lower = label.toLowerCase();
      const r = rectOnTopPage(el);
      const reasons = [];
      const dialog = closestDialog(el) || closestDialog(matchedEl);
      if (dialog && !dialogContainsChatInput(dialog)) reasons.push('inside-non-chat-dialog');
      if (/obf-/i.test(String(el.className || '') + ' ' + String(matchedEl.className || '') + ' ' + String(dialog ? dialog.className : ''))) reasons.push('obf-survey-control');
      const sendAriaLabel = String(el.getAttribute('aria-label') || matchedEl.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim();
      let inChatScope = false;
      if (inputItem) {
        try {
          inChatScope = !!(inputScope && (inputScope.contains(el) || inputScope.contains(matchedEl)));
        } catch (e) {}
      }
      const strictSendAria = /^(送信|Send)$/i.test(sendAriaLabel);
      const scopedSendAria = inChatScope && /^(送信|Send|Send message.*|Send prompt.*|メッセージを送信|プロンプトを送信|Copilot\s*に送信)$/i.test(sendAriaLabel);
      if (!strictSendAria && !scopedSendAria) reasons.push('unverified-send-aria-label:' + sendAriaLabel.slice(0, 100));
      if (!visible(el)) reasons.push('not-visible-action-element');
      if (!visible(matchedEl)) reasons.push('not-visible-matched-element');
      if (el.disabled || el.getAttribute('aria-disabled') === 'true') reasons.push('disabled');
      if (/フィードバック|feedback|survey|アンケート|stop|cancel|停止|キャンセル|regenerate|再生成|attach|添付|microphone|voice|ボイス|音声|マイク|音声チャット|new chat|新しいチャット|clear|クリア|close|閉じる|search|検索|library|ライブラリ|file|ファイル|mail|メール|contact|連絡先|meeting|会議/.test(lower)) reasons.push('non-send-control:' + label.slice(0, 100));
      let score = 0;
      const hasLabelSend = /send|submit|送信|送る/.test(lower);
      const hasClassSend = /sendbutton|fai-sendbutton/.test(lower);
      const hasTestIdSend = /send/.test(String(el.getAttribute('data-testid') || '').toLowerCase()) || /send/.test(String(el.getAttribute('data-automation-id') || '').toLowerCase()) || /send/.test(String(matchedEl.getAttribute('data-testid') || '').toLowerCase()) || /send/.test(String(matchedEl.getAttribute('data-automation-id') || '').toLowerCase());
      const isActionable = ((el.tagName || '').toLowerCase() === 'button') || (el.getAttribute('role') || '').toLowerCase() === 'button';
      if (hasLabelSend) score += 420;
      if (hasClassSend) score += 420;
      if (hasTestIdSend) score += 320;
      if (isActionable) score += 160;
      if (/arrow|paper|plane|send-filled/.test(lower)) score += 70;
      if (inputRect) {
        const nearY = Math.abs((r.cy || 0) - (inputRect.cy || inputRect.bottom));
        const nearX = Math.abs((r.cx || 0) - inputRect.right);
        if (nearY < 180) score += 100;
        if (nearX < 320) score += 90;
      }
      if (r.top > window.innerHeight * 0.20) score += 20;
      if (!(hasLabelSend || hasClassSend || hasTestIdSend)) reasons.push('no-explicit-send-signal');
      if (r.width < 8 || r.height < 8) reasons.push('too-small');
      const descriptor = describe(el, item.selector);
      descriptor.label = label.slice(0, 260);
      descriptor.ariaLabel = sendAriaLabel;
      descriptor.score = score;
      descriptor.inChatScope = inChatScope;
      descriptor.actionElementUsed = matchedEl !== el;
      descriptor.matchedElement = matchedEl !== el ? describe(matchedEl, item.selector + ' matched') : null;
      descriptor.rejected = reasons.length > 0;
      descriptor.rejectReasons = reasons;
      out.push({ el, selector:item.selector, score, label:label.slice(0, 260), rect:r, descriptor, rejected:reasons.length > 0 });
    }
    out.sort((a,b) => a.score - b.score);
    return out;
  };
  const sendButtonCandidates = () => rankSendButtons().map(c => c.descriptor);
  const findSendButton = () => {
    const candidates = rankSendButtons().filter(c => !c.rejected);
    if (!candidates.length) return null;
    const scoped = candidates.filter(c => c.descriptor && c.descriptor.inChatScope);
    const pool = scoped.length ? scoped : candidates;
    pool.sort((a,b) => a.score - b.score);
    const selected = pool[pool.length - 1];
    selected.pageWideFallback = scoped.length === 0;
    return selected;
  };
  const sendButtonInfo = () => {
    const c = findSendButton();
    if (!c) return null;
    const d = describe(c.el, c.selector);
    d.label = c.label;
    d.score = c.score;
    d.inChatScope = !!(c.descriptor && c.descriptor.inChatScope);
    d.pageWideFallback = !!c.pageWideFallback;
    return d;
  };
  const voiceChatButtonInfo = () => {
    const selectors = [
      'button[aria-label*="ボイス チャット"]',
      'button[aria-label*="voice chat" i]'
    ];
    for (const item of queryAll(selectors)) {
      if (!visible(item.el) || item.el.disabled || item.el.getAttribute('aria-disabled') === 'true') continue;
      return describe(item.el, item.selector);
    }
    return null;
  };
  const clickSendButton = async () => {
    const c = findSendButton();
    if (!c) return { ok:false, error:'send_button_not_found' };
    const el = c.el;
    try { el.scrollIntoView({ block:'center', inline:'nearest', behavior:'instant' }); } catch (e) {}
    await new Promise(r => setTimeout(r, 80));
    const before = state();
    try {
      el.dispatchEvent(new PointerEvent('pointerdown', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('mousedown', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new MouseEvent('mouseup', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
    } catch (e) {
      try { el.click(); } catch (_) { return { ok:false, error:'click_failed', message:e.message, button:describe(el, c.selector), before }; }
    }
    await new Promise(r => setTimeout(r, 350));
    return { ok:true, method:'js-click', button:describe(el, c.selector), label:c.label, before, after:state() };
  };
  const stopButtonInfo = () => {
    const candidates = [];
    const selectors = STOP_SELECTORS.concat(['.fai-SendButton:not([disabled])', 'button[aria-label*="生成を停止"]', 'button[title*="生成を停止"]', 'button[aria-label*="Stop"]', 'button[title*="Stop"]']);
    for (const item of queryAll(selectors)) {
      let el = item.el;
      try { el = item.el.closest('button,[role="button"],a') || item.el; } catch (e) {}
      const label = (labelOf(el) + ' ' + labelOf(item.el)).trim();
      const tag = (el.tagName || '').toLowerCase();
      const isControl = tag === 'button' || tag === 'a' || (el.getAttribute('role') || '').toLowerCase() === 'button';
      if (!(visible(el) && isControl && /Stop generating|生成を停止|応答を停止|停止する|Cancel/i.test(label))) continue;
      const d = describe(el, item.selector);
      d.label = label.slice(0, 260);
      candidates.push({ el, descriptor:d });
    }
    return candidates.length ? candidates[candidates.length - 1] : null;
  };
  const clickStopGenerating = async () => {
    const c = stopButtonInfo();
    if (!c) return { ok:false, reason:'stop_button_not_found' };
    const el = c.el;
    try {
      el.dispatchEvent(new PointerEvent('pointerdown', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('mousedown', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new MouseEvent('mouseup', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      el.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, cancelable:true, pointerType:'mouse' }));
      el.dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, view:ownerWindow(el) }));
      try { el.click(); } catch (e) {}
      await new Promise(r => setTimeout(r, 250));
      return { ok:true, button:c.descriptor, stillGenerating:generating() };
    } catch (e) {
      return { ok:false, reason:'stop_click_failed', message:String(e && e.message || e), button:c.descriptor };
    }
  };
  const sampleInputs = () => {
    const out = [];
    const seen = new Set();
    for (const item of queryAll(INPUT_SELECTORS)) {
      if (seen.has(item.el)) continue;
      seen.add(item.el);
      out.push(describe(item.el, item.selector));
      if (out.length >= 10) break;
    }
    return out;
  };
  const modelSwitcherLabel = () => {
    let el = document.getElementById('gptModeSwitcher');
    if (!(el && visible(el))) el = document.querySelector('button[aria-label="モデル セレクター"]');
    if (!(el && visible(el))) {
      el = Array.from(document.querySelectorAll('button[aria-haspopup="menu"]')).find(c => {
        const label = labelOf(c);
        return visible(c) && (/モデル/.test(label) || /model/i.test(label));
      }) || null;
    }
    if (!el) return '';
    let display = null;
    try { display = Array.from(el.children || []).find(c => (c.tagName || '').toLowerCase() === 'div' && getText(c).trim()); } catch (e) {}
    return getText(display || el).replace(/\s+/g, ' ').trim();
  };
  const state = (includeResponseText = false) => {
    const input = findInput();
    const latest = includeResponseText ? latestResponse() : { text:'', selector:'', count:responseElementCount() };
    const main = document.querySelector('main') || document.body;
    const mainText = main ? (main.innerText || '') : '';
    // Login-page text is only needed while the editor is unavailable. Avoid
    // repeatedly reading the whole body during normal translation polling.
    const bodyText = input ? '' : (document.body ? document.body.innerText || '' : '').slice(0, 7000);
    const url = location.href || '';
    const host = String(location.hostname || '').toLowerCase();
    const onTrustedOrigin = (location.protocol === 'https:') && (host === 'm365.cloud.microsoft' || host === 'copilot.cloud.microsoft');
    const authHost = /^(?:login\.microsoftonline\.com|login\.microsoft\.com|login\.live\.com|login\.windows\.net|account\.live\.com|account\.microsoft\.com|aadcdn\.msauth\.net)$/.test(host);
    const hasAuthInput = queryAll(['input[type="password"]', 'input[name="loginfmt"]', 'input[name="passwd"]', 'input[autocomplete="one-time-code"]']).some(x => visible(x.el));
    const signInButton = input ? null : (queryAll(['button', 'a', '[role="button"]']).find(x => {
      if (!visible(x.el)) return false;
      const t = String(x.el.getAttribute('aria-label') || x.el.innerText || x.el.textContent || '').replace(/\s+/g, ' ').trim();
      return t.length > 0 && t.length <= 40 && /^(?:サインイン|ログイン|Sign\s*in|Log\s*in)(?:\s+.*)?$/i.test(t);
    }) || null);
    const loginHardDetected = authHost || hasAuthInput || (!onTrustedOrigin && /(?:login\.microsoftonline|login\.live|authn\.microsoft|account\.microsoft|signin|sign-in|oauth|authorize)/i.test(url));
    const loginButtonDetected = !input && onTrustedOrigin && !!signInButton;
    const loginDetected = loginHardDetected || loginButtonDetected;
    const sendInfo = sendButtonInfo();
    const voiceChatInfo = sendInfo ? null : voiceChatButtonInfo();
    const dialogs = loginHardDetected ? [] : blockingDialogs();
    const temp = tempChatState();
    const issue = loginHardDetected ? null : copilotIssueInfo(includeResponseText ? latest : null);
    return {
      url,
      title: document.title || '',
      inputReady: !!input,
      input: input ? describe(input.el, input.selector) : null,
      inputTextLength: input ? comparableInputText(input.el).trim().length : -1,
      inputPreview: input ? comparableInputText(input.el).trim().slice(0, 120) : '',
      sendButtonReady: !!sendInfo,
      sendButton: sendInfo,
      voiceChatButtonReady: !!voiceChatInfo,
      voiceChatButton: voiceChatInfo,
      composerReady: !!input && (!!sendInfo || !!voiceChatInfo),
      responseCount: latest.count,
      userMessageCount: userMessageCount(),
      latestResponseText: latest.text,
      latestResponseSelector: latest.selector,
      mainTextLength: mainText.length,
      generating: generating(),
      tempChatOn: !!temp.on,
      tempChatLabel: temp.toggle || temp.banner || '',
      modelSwitcherLabel: modelSwitcherLabel(),
      loginDetected,
      loginHardDetected,
      loginButtonDetected,
      onTrustedOrigin,
      blockingDialog: dialogs.length ? blockingDialogInfo() : null,
      blockingDialogCount: dialogs.length,
      copilotIssue: issue,
      sampleInputs: includeResponseText ? sampleInputs() : [],
      bodyPreview: bodyText.replace(/\s+/g, ' ').slice(0, 700)
    };
  };
  const diagnosticSnapshot = (label) => {
    const s = state(true);
    return {
      label: label || '',
      timestamp: new Date().toISOString(),
      url: location.href || '',
      title: document.title || '',
      viewport: { width: window.innerWidth, height: window.innerHeight, scrollX: Math.round(window.scrollX || 0), scrollY: Math.round(window.scrollY || 0) },
      state: s,
      inputCandidates: inputCandidates(),
      activeElement: activeElementInfo(),
      elementAtInputCenter: elementAtInputCenter(),
      selection: selectionInfo()
    };
  };
  const isTrustedCopilotLocation = () => {
    try {
      const u = new URL(String(location.href || ''));
      const host = String(u.hostname || '').toLowerCase();
      if (u.protocol !== 'https:') return false;
      if (host !== 'm365.cloud.microsoft' && host !== 'copilot.cloud.microsoft') return false;
      if (u.port && u.port !== '443') return false;
      if (u.username || u.password) return false;
      return /^\/(?:home|chat)(?:\/|$)/i.test(u.pathname || '');
    } catch (e) {
      return false;
    }
  };
  const enterSendGuard = () => {
    const item = findInput();
    const hasInput = !!item;
    const active = activeElementRaw();
    const focusedInInput = !!(item && isFocusedInInput(item.el));
    const dialogs = blockingDialogs();
    const blockingDialogCount = dialogs.length;
    const trustedLocation = isTrustedCopilotLocation();
    const ok = hasInput && focusedInInput && blockingDialogCount === 0 && trustedLocation;
    let reason = 'ok';
    if (!trustedLocation) reason = 'untrusted-location';
    else if (blockingDialogCount > 0) reason = dialogs.some(d => d.securityCheckLike) ? 'security-check-dialog-blocking' : (dialogs.some(d => d.loginLike) ? 'login-dialog-blocking' : 'blocking-dialog-present');
    else if (!hasInput) reason = 'input-not-found';
    else if (!focusedInInput) reason = 'focus-not-in-input';
    return {
      ok,
      reason,
      hasInput,
      focusedInInput,
      blockingDialogCount,
      trustedLocation,
      url: String(location.href || ''),
      activeElement: describe(active, 'deepActiveElement'),
      blockingDialog: blockingDialogCount ? blockingDialogInfo() : null
    };
  };
  const inputText = () => { const item = findInput(); return item ? comparableInputText(item.el) : ''; };
  return { roots, state, focusInput, clearInput, setTextDirect, findInput, getText, inputText, latestResponse, responseElements, responseElementCount, userMessageCount, extractText, thinkingInfo, generating, findStopButton, clickStopButton, findSendButton, sendButtonInfo, sendButtonCandidates, rankSendButtons, clickSendButton, blockingDialogInfo, closeBlockingDialog, tempChatState, disableTempChat, copilotIssueInfo, enterSendGuard, describe, rectOnTopPage, inputCandidates, activeElementInfo, elementAtInputCenter, elementFromPointInfo, selectionInfo, diagnosticSnapshot };
})();
'@
}

function New-YakuCopilotDomExpression {
    param([Parameter(Mandatory=$true)][string]$Body)
    return "(async () => {`n$(Get-YakuCopilotDomHelperScript)`n$Body`n})()"
}

function New-YakuAsyncJsExpression {
    # Runtime.evaluate はトップレベルの await/return を受け付けないため、
    # DOMヘルパー不要のスクリプトも必ず async IIFE でラップする。
    param([Parameter(Mandatory=$true)][string]$Body)
    return "(async () => {`n$Body`n})()"
}

function Get-YakuCopilotState {
    param([Parameter(Mandatory=$true)]$Page, [int]$TimeoutSeconds = 10, [switch]$IncludeResponseText)
    $stateArgument = if ($IncludeResponseText) { 'true' } else { 'false' }
    $expr = New-YakuCopilotDomExpression -Body "return YakuCopilotDom.state($stateArgument);"
    try {
        $state = Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds $TimeoutSeconds
        $normalized = ConvertTo-YakuCdpResultObject -Value $state -Context 'Get-YakuCopilotState'
        $hasOk = $false
        try {
            if ($normalized -is [System.Collections.IDictionary]) { $hasOk = $normalized.Contains('ok') }
            else { $hasOk = @($normalized.PSObject.Properties.Name) -contains 'ok' }
        } catch { $hasOk = $false }
        if (-not $hasOk) {
            if ($normalized -is [System.Collections.IDictionary]) { $normalized['ok'] = $true }
            else { $normalized | Add-Member -NotePropertyName ok -NotePropertyValue $true -Force }
        }
        try {
            $sendButton = Get-YakuObjectPropertyValue -Object $normalized -Name 'sendButton' -Default $null
            $sendClass = if ($sendButton) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendButton -Name 'className' -Default '') } else { '' }
            if ($sendClass -match 'obf-') { Write-YakuLog "Rejected survey-like send button escaped DOM filtering. class=$sendClass" 'WARN' }
            if ($sendButton -and (Get-YakuObjectPropertyValue -Object $sendButton -Name 'pageWideFallback' -Default $false) -eq $true) {
                if (-not $script:YakuCopilotPageWideSendFallbackWarned) {
                    $script:YakuCopilotPageWideSendFallbackWarned = $true
                    Write-YakuLog 'Copilot send button found only by page-wide fallback.' 'WARN'
                }
            }

            $fallbacks = New-Object System.Collections.Generic.List[string]
            foreach ($pair in @(@('input','input'), @('sendButton','sendButton'))) {
                $descriptor = Get-YakuObjectPropertyValue -Object $normalized -Name $pair[0] -Default $null
                if ($descriptor -and (Get-YakuObjectPropertyValue -Object $descriptor -Name 'selectorSource' -Default '') -eq 'fallback') {
                    $fallbacks.Add($pair[1]) | Out-Null
                }
            }
            if ($fallbacks.Count -gt 0) {
                $signature = ($fallbacks.ToArray() -join ',')
                if ($null -eq $script:YakuCopilotSelectorWarnings) { $script:YakuCopilotSelectorWarnings = @{} }
                if (-not $script:YakuCopilotSelectorWarnings.ContainsKey($signature)) {
                    $script:YakuCopilotSelectorWarnings[$signature] = $true
                    Write-YakuLog "Copilot UI layout changed: fallback selector used for $signature" 'WARN'
                }
            }
        } catch {}
        return $normalized
    } catch {
        return [pscustomobject]@{ ok=$false; error=$_.Exception.Message; context='Get-YakuCopilotState' }
    }
}

function Close-YakuCopilotBlockingDialog {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [AllowNull()]$State,
        [AllowNull()]$Warnings,
        [string]$Stage = 'unknown'
    )
    $State = ConvertTo-YakuCdpResultObject -Value $State -Context "Close-YakuCopilotBlockingDialog:$Stage"
    if ((Get-YakuObjectPropertyValue -Object $State -Name 'loginHardDetected' -Default $false) -eq $true) {
        $loginUrl = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $State -Name 'url' -Default '')
        Write-YakuLog "Copilot login page detected at blocking dialog check. stage=$Stage url=$loginUrl" 'WARN'
        throw "Copilotのサインインが必要です。開いているEdgeでサインインしてから、もう一度翻訳してください。Reason=login-required URL=$loginUrl"
    }
    if ((Get-YakuObjectPropertyValue -Object $State -Name 'loginDetected' -Default $false) -eq $true) { return $State }
    $count = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $State -Name 'blockingDialogCount' -Default 0) -Default 0
    if ($count -le 0) { return $State }
    $dialog = Get-YakuObjectPropertyValue -Object $State -Name 'blockingDialog' -Default $null
    $preview = if ($dialog) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $dialog -Name 'textPreview' -Default '') } else { '' }
    $securityLike = ($dialog -and (Get-YakuObjectPropertyValue -Object $dialog -Name 'securityCheckLike' -Default $false) -eq $true)
    if ($securityLike) {
        Write-YakuLog "Copilot security check dialog detected; refusing auto-close. stage=$Stage preview=$(ConvertTo-YakuShortLogLine -Value $preview -Max 180)" 'WARN'
        throw 'COPILOT_SECURITY_CHECK: Copilot画面にセキュリティ確認（本人確認・ロボット確認）が表示されています。開いているEdgeで手動確認を完了してから、もう一度翻訳してください。'
    }
    $loginLike = ($dialog -and (Get-YakuObjectPropertyValue -Object $dialog -Name 'loginLike' -Default $false) -eq $true)
    if ($loginLike) {
        Write-YakuLog "Copilot login dialog detected; refusing auto-close and stopping. stage=$Stage preview=$(ConvertTo-YakuShortLogLine -Value $preview -Max 180)" 'WARN'
        throw "Copilotのサインイン確認ダイアログが表示されています。開いているEdgeでサインインしてから、もう一度翻訳してください。Reason=login-required"
    }
    $surveyLike = ($dialog -and (Get-YakuObjectPropertyValue -Object $dialog -Name 'surveyLike' -Default $false) -eq $true)
    Write-YakuLog "Copilot blocking dialog detected. stage=$Stage count=$count surveyLike=$surveyLike preview=$(ConvertTo-YakuShortLogLine -Value $preview -Max 180)" 'INFO'
    $closeResult = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.closeBlockingDialog();') -TimeoutSeconds 10) -Context "Close-YakuCopilotBlockingDialog:${Stage}:close"
    if ((Get-YakuObjectPropertyValue -Object $closeResult -Name 'ok' -Default $false) -ne $true) {
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $closeResult -Name 'reason' -Default 'close-failed')
        if ($reason -eq 'security-check-dialog-not-auto-closed') {
            Write-YakuLog "Copilot security check dialog detected during close; refusing auto-close. stage=$Stage" 'WARN'
            throw 'COPILOT_SECURITY_CHECK: Copilot画面にセキュリティ確認（本人確認・ロボット確認）が表示されています。開いているEdgeで手動確認を完了してから、もう一度翻訳してください。'
        }
        if ($reason -eq 'login-dialog-not-auto-closed') {
            Write-YakuLog "Copilot login dialog detected during close; stopping. stage=$Stage" 'WARN'
            throw 'Copilotのサインイン確認ダイアログが表示されています。開いているEdgeでサインインしてから、もう一度翻訳してください。Reason=login-required'
        }
        Write-YakuLog "Copilot blocking dialog could not be closed safely. stage=$Stage reason=$reason" 'WARN'
        try { $State | Add-Member -NotePropertyName blockingDialogCloseFailed -NotePropertyValue $true -Force } catch {}
        return $State
    }
    Write-YakuLog "Copilot blocking dialog closed safely. stage=$Stage result=$(ConvertTo-YakuCompactJson $closeResult)" 'INFO'
    try {
        if ($Warnings -and (Get-Command Add-YakuWarning -ErrorAction SilentlyContinue)) {
            $warnMsg = if ($surveyLike) { 'アンケート・フィードバックダイアログを検出し、安全な閉じる操作を行いました。' } else { 'お知らせ等のダイアログを検出し、安全な閉じる操作を行いました。' }
            Add-YakuWarning -Warnings $Warnings -Warning $null -Category 'copilot-dialog' -Location $Stage -Details @{ Count=$count; Preview=$preview } -Message $warnMsg
        }
    } catch {}
    return (ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $Page -TimeoutSeconds 10) -Context "Close-YakuCopilotBlockingDialog:${Stage}:state")
}

function Invoke-YakuCdpKeyEvent {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Type,
        [Parameter(Mandatory=$true)][string]$Key,
        [Parameter(Mandatory=$true)][string]$Code,
        [int]$Vk,
        [int]$Modifiers = 0
    )
    $params = @{ type=$Type; key=$Key; code=$Code; windowsVirtualKeyCode=$Vk; nativeVirtualKeyCode=$Vk; modifiers=$Modifiers }
    $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Input.dispatchKeyEvent' -Params $params -TimeoutSeconds 10
}

function Invoke-YakuCdpPressEnter {
    param([Parameter(Mandatory=$true)]$Page)
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Enter' -Code 'Enter' -Vk 13
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Enter' -Code 'Enter' -Vk 13
}

function Invoke-YakuCdpPressCtrlEnter {
    param([Parameter(Mandatory=$true)]$Page)
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Control' -Code 'ControlLeft' -Vk 17 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Enter' -Code 'Enter' -Vk 13 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Enter' -Code 'Enter' -Vk 13 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Control' -Code 'ControlLeft' -Vk 17
}

function Clear-YakuCopilotInputVerified {
    param([Parameter(Mandatory=$true)]$Page)
    $focus = Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.focusInput();') -TimeoutSeconds 10
    if ((Get-YakuObjectPropertyValue -Object $focus -Name 'ok' -Default $false) -ne $true) { throw 'Copilot入力欄を再試行前にフォーカスできませんでした。' }
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Control' -Code 'ControlLeft' -Vk 17 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'a' -Code 'KeyA' -Vk 65 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'a' -Code 'KeyA' -Vk 65 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Control' -Code 'ControlLeft' -Vk 17
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Backspace' -Code 'Backspace' -Vk 8
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Backspace' -Code 'Backspace' -Vk 8
    Start-Sleep -Milliseconds 200
    $state = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10
    if ((Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -ne 0) {
        $null = Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.clearInput();') -TimeoutSeconds 10
        $state = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10
    }
    $length = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
    if ($length -ne 0) { throw "Copilot入力欄を空にできませんでした。InputTextLength=$length" }
    Write-YakuLog 'Copilot retry recovery cleared input with Ctrl+A/Backspace and verified empty state.' 'INFO'
    return $state
}

function Reset-YakuCopilotChatByNavigation {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Url,
        [Parameter(Mandatory=$true)][int]$Port,
        [int]$TimeoutSeconds = 45
    )
    $oldWs = Get-YakuCdpWebSocketUrl -Page $Page
    try { $null = Remove-YakuCdpCachedSocket -WebSocketUrl $oldWs } catch {}
    $nav = Invoke-YakuCdpMethod -WebSocketUrl $oldWs -Method 'Page.navigate' -Params @{ url=$Url } -TimeoutSeconds 15
    Write-YakuLog "Copilot Page.navigate fallback issued after repeated fresh-state-not-confirmed. url=$Url result=$(ConvertTo-YakuShortLogLine -Value $nav -Max 500)" 'WARN'
    try { $null = Remove-YakuCdpCachedSocket -WebSocketUrl $oldWs } catch {}
    Start-Sleep -Milliseconds 1200
    $newPage = Get-YakuCopilotPage -Port $Port -Url $Url
    $ready = Wait-YakuCopilotInputReadyState -Page $newPage -TimeoutSeconds $TimeoutSeconds -Label 'Copilot navigation recovery ready wait' -Port $Port -Url $Url
    $readyPage = Get-YakuObjectPropertyValue -Object $ready -Name 'Page' -Default $null
    if ($readyPage) { $newPage = $readyPage }
    if ((Get-YakuObjectPropertyValue -Object $ready -Name 'Ok' -Default $false) -ne $true) {
        throw '画面再読み込み後もCopilotの新しいチャットを確認できませんでした。'
    }
    $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $ready -Name 'State' -Default $null) -Context 'Reset-YakuCopilotChatByNavigation:state'
    if ((Get-YakuObjectPropertyValue -Object $state -Name 'tempChatOn' -Default $false) -eq $true) {
        Write-YakuLog 'Temporary chat remained ON after navigation recovery; toggling OFF.' 'WARN'
        try {
            $null = Invoke-YakuCdpEval -Page $newPage -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.disableTempChat();') -TimeoutSeconds 10
            Start-Sleep -Milliseconds 400
            $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $newPage -TimeoutSeconds 10) -Context 'Reset-YakuCopilotChatByNavigation:after-temp-off'
        } catch {}
    }
    $stateUrl = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'url' -Default '')
    $inputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
    $responseCount = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'responseCount' -Default -1) -Default -1
    $tempChatOn = (Get-YakuObjectPropertyValue -Object $state -Name 'tempChatOn' -Default $false) -eq $true
    if ($stateUrl -match '/(?:chat/)?conversation/' -or $inputLength -ne 0 -or $responseCount -ne 0 -or $tempChatOn) {
        throw "画面再読み込み後のCopilotが新しいチャット状態ではありません。URL=$stateUrl InputLength=$inputLength ResponseCount=$responseCount TempChatOn=$tempChatOn"
    }
    return [pscustomobject]@{ Page=$newPage; Ready=$ready; State=$state }
}

function Invoke-YakuCdpPressCtrlA {
    param([Parameter(Mandatory=$true)]$Page)
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Control' -Code 'ControlLeft' -Vk 17 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'a' -Code 'KeyA' -Vk 65 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'a' -Code 'KeyA' -Vk 65 -Modifiers 2
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Control' -Code 'ControlLeft' -Vk 17
}

function Invoke-YakuCdpPressBackspace {
    param([Parameter(Mandatory=$true)]$Page)
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'rawKeyDown' -Key 'Backspace' -Code 'Backspace' -Vk 8
    Invoke-YakuCdpKeyEvent -Page $Page -Type 'keyUp' -Key 'Backspace' -Code 'Backspace' -Vk 8
}

function Invoke-YakuCdpMouseClick {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][double]$X,
        [Parameter(Mandatory=$true)][double]$Y
    )
    $down = @{ type='mousePressed'; x=[double]$X; y=[double]$Y; button='left'; clickCount=1 }
    $up = @{ type='mouseReleased'; x=[double]$X; y=[double]$Y; button='left'; clickCount=1 }
    $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Input.dispatchMouseEvent' -Params $down -TimeoutSeconds 10
    Start-Sleep -Milliseconds 80
    $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Input.dispatchMouseEvent' -Params $up -TimeoutSeconds 10
}

function Invoke-YakuCdpInsertText {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Text
    )
    # Single CDP input path only.  Do not use Windows clipboard, DOM value
    # assignment, chunked insertText, or fallback input methods.  The previous
    # clipboard path could stall before writing the "clipboard-set" diagnostic
    # event, and the older chunked insertText path could truncate Lexical editor
    # content.  This function keeps the cause visible in diagnostics.
    $timeout = 30
    if ($Text.Length -gt 12000) { $timeout = 90 }
    elseif ($Text.Length -gt 5000) { $timeout = 60 }
    $null = Invoke-YakuCdpMethod -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) -Method 'Input.insertText' -Params @{ text = $Text } -TimeoutSeconds $timeout
}


function Get-YakuCopilotInputDiagnosticSnapshot {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [string]$Label = 'snapshot',
        [int]$TimeoutSeconds = 10
    )
    $labelJson = ConvertTo-Json -InputObject $Label -Compress
    $body = @'
const label = __LABEL_JSON__;
return YakuCopilotDom.diagnosticSnapshot(label);
'@
    $body = $body.Replace('__LABEL_JSON__', $labelJson)
    $expr = New-YakuCopilotDomExpression -Body $body
    return Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds $TimeoutSeconds
}



function Get-YakuCopilotSendDiagnosticSnapshot {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [string]$Label = 'send-snapshot',
        [int]$TimeoutSeconds = 10
    )
    $labelJson = ConvertTo-Json -InputObject $Label -Compress
    $body = @'
const label = __LABEL_JSON__;
return {
  label,
  timestamp: new Date().toISOString(),
  url: location.href || '',
  title: document.title || '',
  state: YakuCopilotDom.state(),
  sendButton: YakuCopilotDom.sendButtonInfo(),
  sendButtonCandidates: YakuCopilotDom.sendButtonCandidates(),
  inputCandidates: YakuCopilotDom.inputCandidates(),
  activeElement: YakuCopilotDom.activeElementInfo(),
  elementAtInputCenter: YakuCopilotDom.elementAtInputCenter(),
  elementAtSendButtonCenter: (() => {
    const b = YakuCopilotDom.sendButtonInfo();
    if (!b || !b.rect) return null;
    return YakuCopilotDom.elementFromPointInfo(b.rect.cx, b.rect.cy);
  })()
};
'@
    $body = $body.Replace('__LABEL_JSON__', $labelJson)
    $expr = New-YakuCopilotDomExpression -Body $body
    return Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds $TimeoutSeconds
}

function Wait-YakuCopilotInputReadyState {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [int]$TimeoutSeconds = 120,
        [string]$Label = 'Copilot ready wait',
        [int]$Port = 0,
        [string]$Url = ''
    )
    $timeoutMs = [int]([Math]::Max(10, $TimeoutSeconds) * 1000)
    $deadline = (Get-Date).AddMilliseconds($timeoutMs)
    $startedAt = Get-Date
    $lastPollLog = [datetime]'2000-01-01'
    $lastState = $null
    $softLoginStartedAt = $null
    $samples = New-Object System.Collections.Generic.List[object]
    Write-YakuLog "$Label started. timeout=${TimeoutSeconds}s pageUrl=$($Page.url) pageTitle=$($Page.title)" 'INFO'

    while ((Get-Date) -lt $deadline) {
        $remainingMs = [int][Math]::Ceiling(($deadline - (Get-Date)).TotalMilliseconds)
        if ($remainingMs -le 0) { break }
        $sliceMs = [int][Math]::Min(5000, [Math]::Max(400, $remainingMs))
        $body = @'
const timeoutMs = __TIMEOUT_MS__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const samples = [];
const pushSample = (state, error) => {
  if (samples.length >= 24) return;
  const s = state || {};
  samples.push({
    t: new Date().toLocaleTimeString('ja-JP', { hour12:false }),
    elapsedMs: Date.now() - start,
    url: s.url || location.href || '',
    title: s.title || document.title || '',
    inputReady: !!s.inputReady,
    inputTextLength: typeof s.inputTextLength === 'number' ? s.inputTextLength : -1,
    sendButtonReady: !!s.sendButtonReady,
    loginDetected: !!s.loginDetected,
    loginHardDetected: !!s.loginHardDetected,
    loginButtonDetected: !!s.loginButtonDetected,
    bodyPreview: s.bodyPreview || '',
    cdpOk: true,
    context: '',
    error: error || ''
  });
};
const start = Date.now();
let lastState = null;
let softLoginSince = 0;
while (Date.now() - start < timeoutMs) {
  try {
    const state = YakuCopilotDom.state();
    lastState = state;
    pushSample(state, '');
    if (state && state.inputReady) {
      return { ok:true, reason:'input-ready', state, samples, elapsedMs:Date.now() - start };
    }
    if (state && state.loginHardDetected) {
      return { ok:false, reason:'login-required', state, samples, elapsedMs:Date.now() - start };
    }
    if (state && state.loginButtonDetected) {
      if (!softLoginSince) softLoginSince = Date.now();
      if (Date.now() - softLoginSince >= 10000) {
        return { ok:false, reason:'login-required', state, samples, softLoginElapsedMs:Date.now() - softLoginSince, elapsedMs:Date.now() - start };
      }
    } else {
      softLoginSince = 0;
    }
  } catch (e) {
    pushSample(null, String(e && e.message || e));
  }
  await sleep(400);
}
return { ok:false, reason:'timeout', state:lastState, samples, softLoginElapsedMs:softLoginSince ? (Date.now() - softLoginSince) : 0, elapsedMs:Date.now() - start };
'@
        $body = $body.Replace('__TIMEOUT_MS__', [string]$sliceMs)
        $expr = New-YakuCopilotDomExpression -Body $body
        try {
            $wait = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]($sliceMs / 1000) + 10)) -Context ($Label + ':Wait-YakuCopilotInputReadyState')
            $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $wait -Name 'state' -Default $null) -Context ($Label + ':state')
            $lastState = $state
            foreach ($sample in @(Get-YakuObjectPropertyValue -Object $wait -Name 'samples' -Default @())) {
                if ($samples.Count -lt 24) { $samples.Add($sample) | Out-Null }
            }
            $ok = (Get-YakuObjectPropertyValue -Object $wait -Name 'ok' -Default $false) -eq $true
            $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $wait -Name 'reason' -Default '')
            $url = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'url' -Default '')
            $title = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'title' -Default '')
            $inputTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
            $sendButtonReady = (Get-YakuObjectPropertyValue -Object $state -Name 'sendButtonReady' -Default $false) -eq $true
            $inputReady = (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true
            $loginButtonDetected = (Get-YakuObjectPropertyValue -Object $state -Name 'loginButtonDetected' -Default $false) -eq $true
            $now = Get-Date
            if ((($now - $lastPollLog).TotalSeconds) -ge 5) {
                $elapsedMs = [int][Math]::Max(0, [Math]::Ceiling(($now - $startedAt).TotalMilliseconds))
                Write-YakuLog "$Label polling. sliceMs=$sliceMs elapsedMs=$elapsedMs url=$url title=$title inputReady=$inputReady" 'DEBUG'
                $lastPollLog = $now
            }
            if ($ok) {
                Write-YakuLog "$Label success. url=$url title=$title inputTextLength=$inputTextLength sendButtonReady=$sendButtonReady" 'INFO'
                return [pscustomobject]@{ Ok=$true; Reason='input-ready'; State=$state; Samples=@($samples.ToArray()); Page=$Page }
            }
            if ($reason -eq 'login-required') {
                Write-YakuLog "$Label detected login page. url=$url title=$title" 'WARN'
                return [pscustomobject]@{ Ok=$false; Reason='login-required'; State=$state; Samples=@($samples.ToArray()); Page=$Page }
            }
            $jsSoftLoginMs = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $wait -Name 'softLoginElapsedMs' -Default 0) -Default 0
            if ($loginButtonDetected) {
                if ($null -eq $softLoginStartedAt) {
                    $softLoginStartedAt = (Get-Date).AddMilliseconds(-[Math]::Max(0, $jsSoftLoginMs))
                }
                if (((Get-Date) - $softLoginStartedAt).TotalMilliseconds -ge 10000) {
                    Write-YakuLog "$Label detected persistent sign-in button on trusted origin. url=$url title=$title" 'WARN'
                    return [pscustomobject]@{ Ok=$false; Reason='login-required'; State=$state; Samples=@($samples.ToArray()); Page=$Page }
                }
            } else {
                $softLoginStartedAt = $null
            }
            if ((Get-Date) -lt $deadline) { continue }
            Write-YakuLog "$Label timeout. lastState=$(ConvertTo-YakuCompactJson $state)" 'WARN'
            return [pscustomobject]@{ Ok=$false; Reason='timeout'; State=$state; Samples=@($samples.ToArray()); Page=$Page }
        } catch {
            if ($samples.Count -lt 24) { $samples.Add([pscustomobject]@{ t=(Get-Date).ToString('HH:mm:ss'); error=$_.Exception.Message; context=($Label + ':ready-eval') }) | Out-Null }
            if ($Port -gt 0) {
                try {
                    if ([string]::IsNullOrWhiteSpace($Url)) { $reacquired = Get-YakuCopilotPage -Port $Port }
                    else { $reacquired = Get-YakuCopilotPage -Port $Port -Url $Url }
                    if ($reacquired) {
                        $Page = $reacquired
                        Write-YakuLog "$Label reacquired Copilot page after eval error. pageUrl=$($Page.url) pageTitle=$($Page.title)" 'DEBUG'
                    }
                } catch {}
            }
            $remainingAfterError = [int][Math]::Ceiling(($deadline - (Get-Date)).TotalMilliseconds)
            if ($remainingAfterError -le 0) { break }
            Write-YakuLog "$Label eval retry after error: $($_.Exception.Message)" 'DEBUG'
            Start-Sleep -Milliseconds 500
        }
    }
    Write-YakuLog "$Label timeout. lastState=$(ConvertTo-YakuCompactJson $lastState)" 'WARN'
    return [pscustomobject]@{ Ok=$false; Reason='timeout'; State=$lastState; Samples=@($samples.ToArray()); Page=$Page }
}

function Get-YakuCopilotInputText {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [int]$TimeoutSeconds = 10
    )
    $expr = New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.inputText();'
    $value = Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds $TimeoutSeconds
    return [string]$value
}


function Wait-YakuCopilotInputLength {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [int]$MinRequiredLength = 1,
        [int]$TimeoutMs = 4000
    )
    $body = @'
const minRequiredLength = __MIN_REQUIRED_LENGTH__;
const timeoutMs = __TIMEOUT_MS__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const start = Date.now();
const samples = [];
let text = '';
let reached = false;
while (Date.now() - start < timeoutMs) {
  try {
    text = YakuCopilotDom.inputText() || '';
    const comparable = String(text).replace(/[\u200B-\u200D\u2060\uFEFF]/g, '').replace(/\u00A0/g, ' ').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
    const compactLen = comparable.replace(/\s+/g, '').length;
    samples.push({ tMs: Date.now() - start, length: comparable.length, compactLength: compactLen, preview: comparable.slice(0, 100) });
    if (comparable.length >= minRequiredLength || compactLen >= minRequiredLength) { reached = true; break; }
  } catch (e) {
    samples.push({ tMs: Date.now() - start, error: String(e && e.message || e) });
  }
  await sleep(150);
}
return { ok:reached, inputText:text, samples, elapsedMs:Date.now() - start };
'@
    $body = $body.Replace('__MIN_REQUIRED_LENGTH__', [string]([Math]::Max(1, $MinRequiredLength))).Replace('__TIMEOUT_MS__', [string]([Math]::Max(150, $TimeoutMs)))
    $expr = New-YakuCopilotDomExpression -Body $body
    return (ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]($TimeoutMs / 1000) + 15)) -Context 'Wait-YakuCopilotInputLength')
}

function Test-YakuInputFilled {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Prompt
    )
    $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $Page -TimeoutSeconds 10) -Context 'Test-YakuInputFilled:Get-YakuCopilotState'
    $min = [Math]::Min(20, $Prompt.Trim().Length)
    $inputReady = (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true
    $inputTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
    return [pscustomobject]@{
        Ok = ($inputReady -and $inputTextLength -ge $min)
        State = $state
        Min = $min
    }
}

function Wait-YakuCopilotInputCondition {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [ValidateSet('focused','empty')][string]$Condition,
        [int]$TimeoutMs = 500
    )
    $body = @'
const condition = '__CONDITION__';
const timeoutMs = __TIMEOUT_MS__;
const sleep = ms => new Promise(r => setTimeout(r, ms));
const start = Date.now();
let state = null;
while (Date.now() - start < timeoutMs) {
  const item = YakuCopilotDom.findInput();
  state = YakuCopilotDom.state();
  if (item) {
    const active = document.activeElement;
    if (condition === 'focused' && (active === item.el || item.el.contains(active))) return { ok:true, state, elapsedMs:Date.now() - start };
    if (condition === 'empty' && YakuCopilotDom.getText(item.el).trim().length === 0) return { ok:true, state, elapsedMs:Date.now() - start };
  }
  await sleep(50);
}
return { ok:false, state, elapsedMs:Date.now() - start };
'@
    $body = $body.Replace('__CONDITION__', $Condition).Replace('__TIMEOUT_MS__', [string][Math]::Max(50, $TimeoutMs))
    $expr = New-YakuCopilotDomExpression -Body $body
    return (ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]($TimeoutMs / 1000) + 10)) -Context "Wait-YakuCopilotInputCondition:$Condition")
}


function Invoke-YakuCopilotFillPrompt {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Prompt,
        [AllowNull()]$ReadyState
    )
    $null = Assert-YakuCopilotPageTrusted -Page $Page -Stage 'input'
    $diagnosticsEnabled = Test-YakuFullTextDiagnosticsEnabled
    $diagPath = if ($diagnosticsEnabled) { New-YakuCopilotInputDiagnosticLogPath } else { '' }
    $promptPath = if ($diagnosticsEnabled) { New-YakuDiagnosticSidecarPath -BasePath $diagPath -Suffix 'prompt' -Extension '.txt' } else { '' }
    $actualPath = if ($diagnosticsEnabled) { New-YakuDiagnosticSidecarPath -BasePath $diagPath -Suffix 'actual-input' -Extension '.txt' } else { '' }
    $steps = New-Object System.Collections.Generic.List[object]
    $promptHash = Get-YakuTextSha256 -Text $Prompt
    $promptPreview = if ($Prompt.Length -gt 180) { $Prompt.Substring(0, 180) } else { $Prompt }
    $targetComparable = ConvertTo-YakuInputComparableText -Text $Prompt
    $targetLength = $targetComparable.Length
    $targetCompactLength = (ConvertTo-YakuInputCompactText -Text $targetComparable).Length
    $minRequiredLength = if ($targetCompactLength -gt 0) { $targetCompactLength } else { $targetLength }
    if ($minRequiredLength -lt 1) { $minRequiredLength = 1 }

    if ($diagnosticsEnabled) { Write-YakuLog "Copilot input diagnostic log created: $diagPath" 'INFO' }
    else { Write-YakuLog 'Copilot input full-text diagnostics disabled for this request.' 'DEBUG' }
    $null = Save-YakuDiagnosticTextFile -Path $promptPath -Text $Prompt
    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'session-start' -Data ([ordered]@{
        promptLength = $Prompt.Length
        promptComparableLength = $targetLength
        promptSha256 = $promptHash
        promptPreview = $promptPreview
        promptDumpPath = $promptPath
        method = 'single-cdp-insert-text'
        fallback = 'disabled'
        reasonForMethod = 'Browser Clipboard API caused Edge permission dialog edge://permission-request-dialog/ in this environment. This build uses only CDP Input.insertText for Copilot input; no Windows clipboard, no browser Clipboard API, no paste, no DOM assignment.'
        promptSummary = (Get-YakuTextSummary -Text $Prompt)
    })

    try {
        if (Test-YakuFullTextDiagnosticsEnabled) {
            $before = Get-YakuCopilotInputDiagnosticSnapshot -Page $Page -Label 'before-fill' -TimeoutSeconds 15
        } else {
            $beforeState = if ($ReadyState) { ConvertTo-YakuCdpResultObject -Value $ReadyState -Context 'Invoke-YakuCopilotFillPrompt:ready-state' } else { Get-YakuCopilotState -Page $Page -TimeoutSeconds 10 }
            $before = [pscustomobject]@{ label='before-fill'; lightweight=$true; state=$beforeState; elementAtInputCenter=$null }
        }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-before-fill' -Data $before
        $steps.Add([pscustomobject]@{ step='snapshot-before-fill'; result=$before }) | Out-Null

        if (!$before -or !$before.state -or $before.state.inputReady -ne $true -or !$before.state.input -or !$before.state.input.rect) {
            $stateObj = if ($before) { $before.state } else { $null }
            try {
                $failSnap = Get-YakuCopilotInputDiagnosticSnapshot -Page $Page -Label 'input-not-ready-final' -TimeoutSeconds 15
                Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-input-not-ready-final' -Data $failSnap
                $steps.Add([pscustomobject]@{ step='snapshot-input-not-ready-final'; result=$failSnap }) | Out-Null
            } catch {}
            $result = [pscustomobject]@{ ok=$false; method='single-cdp-insert-text'; reason='input-not-ready'; logPath=$diagPath; promptPath=$promptPath; actualInputPath=''; steps=@($steps); state=$stateObj }
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'result' -Data $result
            return $result
        }

        $rect = $before.state.input.rect
        $clickX = [double]$rect.cx
        $clickY = [double]$rect.cy
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'native-mouse-click-input' -Data ([ordered]@{ x=$clickX; y=$clickY; selectedInput=$before.state.input; elementAtInputCenter=$before.elementAtInputCenter })
        Invoke-YakuCdpMouseClick -Page $Page -X $clickX -Y $clickY
        $focusWait = Wait-YakuCopilotInputCondition -Page $Page -Condition focused -TimeoutMs 500
        $afterClickState = Get-YakuObjectPropertyValue -Object $focusWait -Name 'state' -Default $null
        $afterClick = [pscustomobject]@{ label='after-native-click'; lightweight=$true; state=$afterClickState }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-after-native-click' -Data $afterClick
        $steps.Add([pscustomobject]@{ step='snapshot-after-native-click'; result=$afterClick }) | Out-Null

        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'clear-with-ctrl-a-backspace' -Data ([ordered]@{ note='Browser-level key events only; no clipboard, no paste, no DOM assignment.' })
        Invoke-YakuCdpPressCtrlA -Page $Page
        Invoke-YakuCdpPressBackspace -Page $Page
        $clearWait = Wait-YakuCopilotInputCondition -Page $Page -Condition empty -TimeoutMs 500
        $afterClearState = Get-YakuObjectPropertyValue -Object $clearWait -Name 'state' -Default $null
        $afterClear = [pscustomobject]@{ label='after-clear'; lightweight=$true; state=$afterClearState }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-after-clear' -Data $afterClear
        $steps.Add([pscustomobject]@{ step='snapshot-after-clear'; result=$afterClear }) | Out-Null

        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'insert-text-start' -Data ([ordered]@{
            method='Input.insertText'
            expectedLength=$targetLength
            minRequiredLength=$minRequiredLength
            note='Single CDP Input.insertText path. No Windows clipboard, no browser Clipboard API, no paste, no direct DOM assignment, no fallback.'
        })
        Invoke-YakuCdpInsertText -Page $Page -Text $Prompt
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'insert-text-finished' -Data ([ordered]@{ method='Input.insertText' })

        $reflectionWaitMs = 4000 + ([int][Math]::Floor($Prompt.Length / 5000) * 1000)
        $lengthWait = Wait-YakuCopilotInputLength -Page $Page -MinRequiredLength $minRequiredLength -TimeoutMs $reflectionWaitMs
        $actualText = ConvertTo-YakuPlainString -Value (Get-YakuObjectPropertyValue -Object $lengthWait -Name 'inputText' -Default '')
        $lengthSamples = New-Object System.Collections.Generic.List[object]
        foreach ($sample in @(Get-YakuObjectPropertyValue -Object $lengthWait -Name 'samples' -Default @())) {
            $tMs = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $sample -Name 'tMs' -Default 0) -Default 0
            $err = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sample -Name 'error' -Default '')
            if ($err -ne '') {
                $lengthSamples.Add([pscustomobject]@{ tMs=$tMs; error=$err }) | Out-Null
            } else {
                $len = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $sample -Name 'length' -Default 0) -Default 0
                $preview = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sample -Name 'preview' -Default '')
                $lengthSamples.Add([pscustomobject]@{ tMs=$tMs; length=$len; sha256=''; preview=$preview }) | Out-Null
            }
        }
        $lengthSampleArray = @($lengthSamples.ToArray())
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'insert-text-length-samples' -Data ([ordered]@{ count=$lengthSampleArray.Count; samples=$lengthSampleArray })

        if (Test-YakuFullTextDiagnosticsEnabled) {
            $afterInsert = Get-YakuCopilotInputDiagnosticSnapshot -Page $Page -Label 'after-insert-text' -TimeoutSeconds 15
        } else {
            $afterInsertState = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10 -IncludeResponseText
            $afterInsert = [pscustomobject]@{ label='after-insert-text'; lightweight=$true; state=$afterInsertState }
        }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-after-insert-text' -Data $afterInsert
        $steps.Add([pscustomobject]@{ step='snapshot-after-insert-text'; result=$afterInsert }) | Out-Null

        if ([string]::IsNullOrEmpty($actualText)) {
            $actualText = Get-YakuCopilotInputText -Page $Page -TimeoutSeconds 10
        }
        $null = Save-YakuDiagnosticTextFile -Path $actualPath -Text $actualText
        $integrity = Test-YakuCopilotInputIntegrity -Expected $Prompt -Actual $actualText
        $actualComparable = ConvertTo-YakuInputComparableText -Text $actualText
        $actualLength = [int]$integrity.ActualLength
        $ratio = [double]$integrity.LengthRatio
        $targetHash = [string]$integrity.ExpectedSha256
        $actualHash = [string]$integrity.ActualSha256
        $exactComparableMatch = [bool]$integrity.ExactMatch
        $ok = [bool]$integrity.Ok
        $reason = if ($ok) { 'input-filled-exactly-by-single-cdp-insert-text' } else { 'cdp-insert-text-integrity-mismatch' }

        if (-not $ok) {
            try {
                $lengthFailSnap = Get-YakuCopilotInputDiagnosticSnapshot -Page $Page -Label 'input-length-insufficient-final' -TimeoutSeconds 15
                Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-input-length-insufficient-final' -Data $lengthFailSnap
                $steps.Add([pscustomobject]@{ step='snapshot-input-length-insufficient-final'; result=$lengthFailSnap }) | Out-Null
            } catch {}
        }

        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'actual-input-after-insert-text' -Data ([ordered]@{
            actualInputPath = $actualPath
            expectedLength = $targetLength
            actualLength = $actualLength
            minRequiredLength = $minRequiredLength
            lengthRatio = $ratio
            exactComparableMatch = $exactComparableMatch
            expectedSha256 = $targetHash
            actualSha256 = $actualHash
            firstMismatchIndex = [int]$integrity.FirstMismatchIndex
            commonPrefixLength = [int]$integrity.CommonPrefixLength
            commonSuffixLength = [int]$integrity.CommonSuffixLength
            expectedMismatchContext = [string]$integrity.ExpectedContext
            actualMismatchContext = [string]$integrity.ActualContext
            actualSummary = (Get-YakuTextSummary -Text $actualText)
        })

        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'clipboard-not-used' -Data ([ordered]@{
            attempted = $false
            ok = $true
            message = 'This build does not use clipboard read, write, paste, or restore operations for Copilot input.'
        })

        $beforeState = Get-YakuObjectPropertyValue -Object $before -Name 'state'
        $afterInsertState = Get-YakuObjectPropertyValue -Object $afterInsert -Name 'state'
        $beforeInputTextLength = -1
        $afterInsertInputTextLength = -1
        $afterInsertInputPreview = ''
        try { if ($null -ne $beforeState) { $beforeInputTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $beforeState -Name 'inputTextLength' -Default -1) -Default -1 } } catch {}
        try { if ($null -ne $afterInsertState) { $afterInsertInputTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $afterInsertState -Name 'inputTextLength' -Default -1) -Default -1 } } catch {}
        try { if ($null -ne $afterInsertState) { $afterInsertInputPreview = ConvertTo-YakuPlainString -Value (Get-YakuObjectPropertyValue -Object $afterInsertState -Name 'inputPreview' -Default '') } } catch { $afterInsertInputPreview = '' }
        $stepNames = @()
        try { $stepNames = @($steps.ToArray() | ForEach-Object { ConvertTo-YakuPlainString -Value (Get-YakuObjectPropertyValue -Object $_ -Name 'step' -Default '') }) } catch { $stepNames = @() }

        $result = [pscustomobject]@{
            ok = [bool]$ok
            method = 'single-cdp-insert-text'
            reason = $reason
            logPath = $diagPath
            promptPath = $promptPath
            actualInputPath = $actualPath
            minRequiredLength = $minRequiredLength
            promptLength = $Prompt.Length
            promptComparableLength = $targetLength
            promptCompactLength = [int]$integrity.ExpectedCompactLength
            promptSha256 = $promptHash
            beforeInputTextLength = $beforeInputTextLength
            afterInsertInputTextLength = $afterInsertInputTextLength
            actualInputComparableLength = $actualLength
            actualInputCompactLength = [int]$integrity.ActualCompactLength
            lengthRatio = $ratio
            exactComparableMatch = [bool]$exactComparableMatch
            compactMatch = [bool]$integrity.CompactMatch
            afterInsertInputPreview = $afterInsertInputPreview
            steps = $stepNames
            state = $afterInsertState
        }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'result' -Data $result
        return $result
    } catch {
        if ([string]$_.Exception.Message -match '^COPILOT_ORIGIN_MISMATCH:') { throw }
        $errorData = Get-YakuDiagnosticErrorData -ErrorRecord $_ -LogPath $diagPath
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'exception' -Data $errorData
        $stateAfterException = $null
        try {
            $exceptionSnap = Get-YakuCopilotInputDiagnosticSnapshot -Page $Page -Label 'exception-final' -TimeoutSeconds 15
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-exception-final' -Data $exceptionSnap
            $stateAfterException = Get-YakuObjectPropertyValue -Object $exceptionSnap -Name 'state'
        } catch {
            try { $stateAfterException = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10 } catch {}
        }
        return [pscustomobject]@{ ok=$false; method='single-cdp-insert-text'; reason='exception'; error=$_.Exception.Message; context='Invoke-YakuCopilotFillPrompt'; logPath=$diagPath; promptPath=$promptPath; actualInputPath=$actualPath; exception=$errorData; steps=@($steps); state=$stateAfterException }
    }
}


function Wait-YakuCopilotSendButton {
    param([Parameter(Mandatory=$true)]$Page, [int]$TimeoutMs = 6000)
    $body = @'
const timeoutMs = __TIMEOUT_MS__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const start = Date.now();
while (Date.now() - start < timeoutMs) {
  const b = YakuCopilotDom.sendButtonInfo();
  if (b && b.rect && b.rect.cx >= 0 && b.rect.cy >= 0) {
    return { ok: true, sendButton: b, state: YakuCopilotDom.state(), elapsedMs: Date.now() - start };
  }
  await sleep(150);
}
return { ok: false, state: YakuCopilotDom.state(),
         sendButtonCandidates: YakuCopilotDom.sendButtonCandidates(),
         elapsedMs: Date.now() - start };
'@
    $body = $body.Replace('__TIMEOUT_MS__', [string]$TimeoutMs)
    $expr = New-YakuCopilotDomExpression -Body $body
    return (ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]($TimeoutMs / 1000) + 15)) -Context 'Wait-YakuCopilotSendButton')
}

function Wait-YakuCopilotSendEstablished {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)]$BaselineState,
        [Parameter(Mandatory=$true)][string]$Prompt,
        [int]$TimeoutMs = 6000
    )
    $BaselineState = ConvertTo-YakuCdpResultObject -Value $BaselineState -Context 'Wait-YakuCopilotSendEstablished:baseline'
    $baselineJson = ConvertTo-Json -InputObject $BaselineState -Depth 30 -Compress
    $promptLength = [int]$Prompt.Length
    $body = @'
const baseline = __BASELINE_JSON__ || {};
const promptLength = __PROMPT_LENGTH__;
const timeoutMs = __TIMEOUT_MS__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const toInt = (v, d) => { const n = parseInt(v, 10); return Number.isFinite(n) ? n : d; };
const sentReason = (state) => {
  if (!state) return '';
  const baselineGenerating = baseline && baseline.generating === true;
  if (state.generating === true && !baselineGenerating) return 'generating-started';
  const currentInputLength = toInt(state.inputTextLength, -1);
  const baselineInputLength = toInt(baseline.inputTextLength, -1);
  if (baselineInputLength > 20 && currentInputLength <= 2) return 'input-cleared';
  if (toInt(state.responseCount, 0) > toInt(baseline.responseCount, 0)) return 'response-count-increased';
  const deltaRequired = Math.min(80, Math.max(20, promptLength / 4));
  if (toInt(state.mainTextLength, 0) > (toInt(baseline.mainTextLength, 0) + deltaRequired)) return 'main-text-increased';
  return '';
};
const start = Date.now();
let lastState = null;
let sendButtonMissingSamples = 0;
while (Date.now() - start < timeoutMs) {
  const state = YakuCopilotDom.state();
  lastState = state;
  const reason = sentReason(state);
  if (reason) return { ok:true, reason, state, elapsedMs:Date.now() - start };
  if (baseline && baseline.sendButtonReady === true && state && state.sendButtonReady === false) sendButtonMissingSamples += 1;
  else sendButtonMissingSamples = 0;
  if (sendButtonMissingSamples >= 3) return { ok:true, reason:'send-button-transitioned', state, elapsedMs:Date.now() - start };
  await sleep(150);
}
return { ok:false, reason:'send-not-confirmed-within-timeout', state:lastState || YakuCopilotDom.state(), elapsedMs:Date.now() - start };
'@
    $body = $body.Replace('__BASELINE_JSON__', $baselineJson).Replace('__PROMPT_LENGTH__', [string]$promptLength).Replace('__TIMEOUT_MS__', [string]$TimeoutMs)
    $expr = New-YakuCopilotDomExpression -Body $body
    return (ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]($TimeoutMs / 1000) + 15)) -Context 'Wait-YakuCopilotSendEstablished')
}

function Test-YakuCopilotSent {
    param(
        [Parameter(Mandatory=$true)]$State,
        [Parameter(Mandatory=$true)]$BaselineState,
        [Parameter(Mandatory=$true)][string]$Prompt
    )
    if (!$State) { return $false }
    $baselineGenerating = ($BaselineState -and $BaselineState.generating -eq $true)
    if ($State.generating -eq $true -and -not $baselineGenerating) { return $true }
    $baselineSendReady = (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'sendButtonReady' -Default $false) -eq $true
    $currentSendReady = (Get-YakuObjectPropertyValue -Object $State -Name 'sendButtonReady' -Default $false) -eq $true
    if ($baselineSendReady -and -not $currentSendReady) { return $true }
    $currentInputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $State -Name 'inputTextLength' -Default -1) -Default -1
    $baselineInputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'inputTextLength' -Default -1) -Default -1
    if ($baselineInputLength -gt 20 -and $currentInputLength -le 2) { return $true }
    if ((ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $State -Name 'responseCount' -Default 0) -Default 0) -gt (ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'responseCount' -Default 0) -Default 0)) { return $true }
    if ((ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $State -Name 'mainTextLength' -Default 0) -Default 0) -gt ((ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'mainTextLength' -Default 0) -Default 0) + [Math]::Min(80, [Math]::Max(20, $Prompt.Length / 4)))) { return $true }
    return $false
}

function Invoke-YakuCopilotSendPrompt {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)]$BaselineState,
        [Parameter(Mandatory=$true)][string]$Prompt
    )
    $null = Assert-YakuCopilotPageTrusted -Page $Page -Stage 'send'
    $diagnosticsEnabled = Test-YakuFullTextDiagnosticsEnabled
    $diagPath = if ($diagnosticsEnabled) { New-YakuCopilotSendDiagnosticLogPath } else { '' }
    if ($diagnosticsEnabled) { Write-YakuLog "Copilot send diagnostic log created: $diagPath" 'INFO' }
    else { Write-YakuLog 'Copilot send full-text diagnostics disabled for this request.' 'DEBUG' }
    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'session-start' -Data ([ordered]@{
        method = 'staged-synthetic-native-enter-send'
        fallback = 'synthetic click, native CDP mouse click, then guarded Enter when the full prompt remains'
        promptLength = $Prompt.Length
        baselineState = $BaselineState
        note = 'Use one shared verified send-button finder. Try synthetic events, then trusted CDP mouse, then guarded Enter with newline rollback.'
    })
    $attempts = New-Object System.Collections.Generic.List[object]
    try {
        $stateInitial = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $Page -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotSendPrompt:before-send-state'
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'state-before-send-button-poll' -Data ([ordered]@{ state=$stateInitial; lightweight=$true })
        $attempts.Add([pscustomobject]@{ step='state-before-send-button-poll'; result=$stateInitial }) | Out-Null

        $inputLength = -1
        try { $inputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stateInitial -Name 'inputTextLength' -Default -1) -Default -1 } catch { $inputLength = -1 }
        if (!$stateInitial -or $stateInitial.inputReady -ne $true -or $inputLength -lt 1) {
            $fullInitial = $null
            $initialSendCandidates = @()
            try {
                $fullInitial = Get-YakuCopilotSendDiagnosticSnapshot -Page $Page -Label 'input-not-filled-before-send-final' -TimeoutSeconds 15
                Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-input-not-filled-before-send-final' -Data $fullInitial
                $attempts.Add([pscustomobject]@{ step='snapshot-input-not-filled-before-send-final'; result=$fullInitial }) | Out-Null
                $initialSendCandidates = @(Get-YakuObjectPropertyValue -Object $fullInitial -Name 'sendButtonCandidates' -Default @())
            } catch {}
            $result = [pscustomobject]@{
                ok = $false
                method = 'staged-synthetic-native-enter-send'
                reason = 'input-not-filled-before-send'
                logPath = $diagPath
                beforeInputTextLength = $inputLength
                attempts = @($attempts.ToArray())
                state = $stateInitial
                sendButtonCandidates = $initialSendCandidates
            }
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'result' -Data $result
            return $result
        }

        $buttonWait = Wait-YakuCopilotSendButton -Page $Page -TimeoutMs 6000
        $buttonOk = (Get-YakuObjectPropertyValue -Object $buttonWait -Name 'ok' -Default $false) -eq $true
        $chosen = $null
        $sendX = -1.0
        $sendY = -1.0
        $sent = $false
        $sendReason = 'verified-send-button-not-found-after-input'
        $stateAfter = $stateInitial
        $afterCandidates = @()
        $retryAttempted = $false
        if (-not $buttonOk) {
            $fullWait = $null
            $stateAfter = Get-YakuObjectPropertyValue -Object $buttonWait -Name 'state' -Default $stateInitial
            $afterCandidates = @(Get-YakuObjectPropertyValue -Object $buttonWait -Name 'sendButtonCandidates' -Default @())
            try {
                $fullWait = Get-YakuCopilotSendDiagnosticSnapshot -Page $Page -Label 'send-button-not-found-final' -TimeoutSeconds 15
                Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-send-button-not-found-final' -Data $fullWait
                $attempts.Add([pscustomobject]@{ step='snapshot-send-button-not-found-final'; result=$fullWait }) | Out-Null
                if ($fullWait) {
                    $stateAfter = Get-YakuObjectPropertyValue -Object $fullWait -Name 'state' -Default $stateAfter
                    $afterCandidates = @(Get-YakuObjectPropertyValue -Object $fullWait -Name 'sendButtonCandidates' -Default $afterCandidates)
                }
            } catch {}
            Write-YakuLog "Copilot verified send button not found within 6s wait; proceeding to guarded Enter fallback. candidates=$($afterCandidates.Count)" 'WARN'
        } else {
            $chosen = Get-YakuObjectPropertyValue -Object $buttonWait -Name 'sendButton'
            $chosenState = Get-YakuObjectPropertyValue -Object $buttonWait -Name 'state' -Default $null
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'send-button-found' -Data ([ordered]@{
                elapsedMs = (Get-YakuObjectPropertyValue -Object $buttonWait -Name 'elapsedMs' -Default 0)
                sendButton = $chosen
                state = $chosenState
            })
            $attempts.Add([pscustomobject]@{ step='send-button-found'; result=$buttonWait }) | Out-Null

            $sendRect = Get-YakuObjectPropertyValue -Object $chosen -Name 'rect'
            $sendX = [double](Get-YakuObjectPropertyValue -Object $sendRect -Name 'cx' -Default -1)
            $sendY = [double](Get-YakuObjectPropertyValue -Object $sendRect -Name 'cy' -Default -1)
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'synthetic-click-send-button' -Data ([ordered]@{
                x = $sendX
                y = $sendY
                selectedSendButton = $chosen
                chosenSnapshot = $buttonWait
                note = 'Stage 1: DOM synthetic pointer/mouse click on the verified send button.'
            })
            $syntheticClick = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.clickSendButton();') -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotSendPrompt:synthetic-click'
            try {
                $syntheticClick | Add-Member -NotePropertyName clickX -NotePropertyValue $sendX -Force
                $syntheticClick | Add-Member -NotePropertyName clickY -NotePropertyValue $sendY -Force
                $syntheticClick | Add-Member -NotePropertyName selectorSource -NotePropertyValue (Get-YakuObjectPropertyValue -Object $chosen -Name 'selectorSource' -Default '') -Force
                $syntheticClick | Add-Member -NotePropertyName selectedText -NotePropertyValue (Get-YakuObjectPropertyValue -Object $chosen -Name 'text' -Default '') -Force
                $syntheticClick | Add-Member -NotePropertyName beforeInputTextLength -NotePropertyValue $inputLength -Force
            } catch {}
            $attempts.Add([pscustomobject]@{ step='synthetic-click-send-button'; result=$syntheticClick }) | Out-Null

            $sentWait = Wait-YakuCopilotSendEstablished -Page $Page -BaselineState $BaselineState -Prompt $Prompt -TimeoutMs 1800
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'synthetic-send-established-wait' -Data $sentWait
            $sentWaitOk = (Get-YakuObjectPropertyValue -Object $sentWait -Name 'ok' -Default $false) -eq $true
            $stateAfter = Get-YakuObjectPropertyValue -Object $sentWait -Name 'state' -Default $null
            if (-not $sentWaitOk) {
                $after = Get-YakuCopilotSendDiagnosticSnapshot -Page $Page -Label 'after-send-button-click' -TimeoutSeconds 15
                Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-after-send-button-click' -Data $after
                $attempts.Add([pscustomobject]@{ step='snapshot-after-send-button-click'; result=$after }) | Out-Null
                try {
                    if ($after) {
                        $stateAfter = Get-YakuObjectPropertyValue -Object $after -Name 'state'
                        $afterCandidates = @(Get-YakuObjectPropertyValue -Object $after -Name 'sendButtonCandidates' -Default @())
                    }
                } catch { $afterCandidates = @() }
            } else {
                $attempts.Add([pscustomobject]@{ step='send-established-wait'; result=$sentWait }) | Out-Null
            }

            $sent = $sentWaitOk
            if (-not $sent) { $sent = Test-YakuCopilotSent -State $stateAfter -BaselineState $BaselineState -Prompt $Prompt }
            $sendReason = 'verified-send-button-click-did-not-start-send'
            if ($sent) {
                $sendReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sentWait -Name 'reason' -Default '')
                if ([string]::IsNullOrWhiteSpace($sendReason) -or $sendReason -eq 'send-not-confirmed-within-timeout') { $sendReason = 'verified-send-button-click-started-send-or-cleared-input' }
            }
            if (-not $sent) {
                $currentInputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stateAfter -Name 'inputTextLength' -Default -1) -Default -1
                $currentSendReady = (Get-YakuObjectPropertyValue -Object $stateAfter -Name 'sendButtonReady' -Default $false) -eq $true
                $retryMinLength = [Math]::Max(20, [int][Math]::Floor($inputLength * 0.8))
                if ($currentSendReady -and $currentInputLength -ge $retryMinLength) {
                    $retryAttempted = $true
                    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'safe-send-retry-start' -Data ([ordered]@{
                        reason = 'full-prompt-still-present-and-send-button-ready'
                        currentInputTextLength = $currentInputLength
                        requiredInputTextLength = $retryMinLength
                        state = $stateAfter
                    })
                    $retryButtonWait = Wait-YakuCopilotSendButton -Page $Page -TimeoutMs 1500
                    $attempts.Add([pscustomobject]@{ step='safe-send-retry-button-wait'; result=$retryButtonWait }) | Out-Null
                    if ((Get-YakuObjectPropertyValue -Object $retryButtonWait -Name 'ok' -Default $false) -eq $true) {
                        $retryButton = Get-YakuObjectPropertyValue -Object $retryButtonWait -Name 'sendButton'
                        $retryRect = Get-YakuObjectPropertyValue -Object $retryButton -Name 'rect'
                        $retryX = [double](Get-YakuObjectPropertyValue -Object $retryRect -Name 'cx' -Default -1)
                        $retryY = [double](Get-YakuObjectPropertyValue -Object $retryRect -Name 'cy' -Default -1)
                        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'native-mouse-click-send-button-stage2' -Data ([ordered]@{ x=$retryX; y=$retryY; selectedSendButton=$retryButton; inputTextLength=$currentInputLength })
                        Invoke-YakuCdpMouseClick -Page $Page -X $retryX -Y $retryY
                        $retryWait = Wait-YakuCopilotSendEstablished -Page $Page -BaselineState $BaselineState -Prompt $Prompt -TimeoutMs 2200
                        try {
                            $retryWait | Add-Member -NotePropertyName clickX -NotePropertyValue $retryX -Force
                            $retryWait | Add-Member -NotePropertyName clickY -NotePropertyValue $retryY -Force
                            $retryWait | Add-Member -NotePropertyName selectorSource -NotePropertyValue (Get-YakuObjectPropertyValue -Object $retryButton -Name 'selectorSource' -Default '') -Force
                            $retryWait | Add-Member -NotePropertyName selectedText -NotePropertyValue (Get-YakuObjectPropertyValue -Object $retryButton -Name 'text' -Default '') -Force
                            $retryWait | Add-Member -NotePropertyName beforeInputTextLength -NotePropertyValue $currentInputLength -Force
                        } catch {}
                        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'native-send-established-wait' -Data $retryWait
                        $attempts.Add([pscustomobject]@{ step='native-send-established-wait'; result=$retryWait }) | Out-Null
                        $stateAfter = Get-YakuObjectPropertyValue -Object $retryWait -Name 'state' -Default $stateAfter
                        $sent = (Get-YakuObjectPropertyValue -Object $retryWait -Name 'ok' -Default $false) -eq $true
                        if (-not $sent) { $sent = Test-YakuCopilotSent -State $stateAfter -BaselineState $BaselineState -Prompt $Prompt }
                        if ($sent) {
                            $retryEstablishedReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $retryWait -Name 'reason' -Default '')
                            if ([string]::IsNullOrWhiteSpace($retryEstablishedReason)) { $retryEstablishedReason = 'state-transition-confirmed' }
                            $sendReason = 'safe-retry-' + $retryEstablishedReason
                        } else {
                            $sendReason = 'verified-send-button-retry-did-not-start-send'
                        }
                    } else {
                        $sendReason = 'verified-send-button-disappeared-before-safe-retry'
                    }
                }
            }
        }
        $enterAttempted = $false
        $enterRolledBack = $false
        if (-not $sent) {
            $null = Assert-YakuCopilotPageTrusted -Page $Page -Stage 'enter-fallback'
            $beforeEnterState = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $Page -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotSendPrompt:before-enter'
            $beforeEnterLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $beforeEnterState -Name 'inputTextLength' -Default -1) -Default -1
            $enterMinLength = [Math]::Max(20, [int][Math]::Floor($inputLength * 0.8))
            if ($beforeEnterLength -ge $enterMinLength) {
                $focusResult = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return await YakuCopilotDom.focusInput();') -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotSendPrompt:enter-focus'
                $focusOk = (Get-YakuObjectPropertyValue -Object $focusResult -Name 'ok' -Default $false) -eq $true
                # Enter 直前に 1 回の JS 評価で入力欄存在・deepActiveElement・ダイアログ0件・信頼オリジンを一括検証する
                $enterGuard = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body 'return YakuCopilotDom.enterSendGuard();') -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotSendPrompt:enter-guard'
                $enterGuardOk = (Get-YakuObjectPropertyValue -Object $enterGuard -Name 'ok' -Default $false) -eq $true
                $enterGuardReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $enterGuard -Name 'reason' -Default '')
                if (-not $focusOk -or -not $enterGuardOk) {
                    $sent = $false
                    $sendReason = if (-not $enterGuardOk -and -not [string]::IsNullOrWhiteSpace($enterGuardReason)) { 'guarded-enter-aborted-' + $enterGuardReason } else { 'guarded-enter-aborted-focus-failed' }
                    Write-YakuLog "Copilot Stage 3 Enter fallback aborted by pre-send guard. focusOk=$focusOk guardOk=$enterGuardOk reason=$sendReason" 'WARN'
                    $guardAbortRecord = [pscustomobject]@{ ok=$false; reason=$sendReason; selectorSource='focused-chat-input'; beforeInputTextLength=$beforeEnterLength; focus=$focusResult; guard=$enterGuard; state=$beforeEnterState }
                    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'guarded-enter-aborted' -Data $guardAbortRecord
                    $attempts.Add([pscustomobject]@{ step='guarded-enter-aborted'; result=$guardAbortRecord }) | Out-Null
                    $stateAfter = $beforeEnterState
                } else {
                    $enterAttempted = $true
                    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'guarded-enter-send-stage3' -Data ([ordered]@{ beforeInputTextLength=$beforeEnterLength; focus=$focusResult; guard=$enterGuard; note='Stage 3: unmodified Enter via CDP key events; rollback with Backspace if input length grows.' })
                    Invoke-YakuCdpPressEnter -Page $Page
                    $enterWait = Wait-YakuCopilotSendEstablished -Page $Page -BaselineState $BaselineState -Prompt $Prompt -TimeoutMs 2200
                    $stateAfter = Get-YakuObjectPropertyValue -Object $enterWait -Name 'state' -Default $beforeEnterState
                    $afterEnterLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stateAfter -Name 'inputTextLength' -Default -1) -Default -1
                    if ($afterEnterLength -gt $beforeEnterLength) {
                        Invoke-YakuCdpPressBackspace -Page $Page
                        Start-Sleep -Milliseconds 150
                        $stateAfter = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10
                        $enterRolledBack = $true
                        $sent = $false
                        $sendReason = 'guarded-enter-inserted-newline-rolled-back'
                    } else {
                        $sent = (Get-YakuObjectPropertyValue -Object $enterWait -Name 'ok' -Default $false) -eq $true
                        if (-not $sent) { $sent = Test-YakuCopilotSent -State $stateAfter -BaselineState $BaselineState -Prompt $Prompt }
                        if ($sent) { $sendReason = 'guarded-enter-started-send' }
                        else { $sendReason = 'all-send-stages-did-not-start-send' }
                    }
                    $enterRecord = [pscustomobject]@{ selectorSource='focused-chat-input'; beforeInputTextLength=$beforeEnterLength; afterInputTextLength=$afterEnterLength; rolledBack=$enterRolledBack; wait=$enterWait; state=$stateAfter }
                    Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'guarded-enter-send-result' -Data $enterRecord
                    $attempts.Add([pscustomobject]@{ step='guarded-enter-send'; result=$enterRecord }) | Out-Null
                }
            }
        }
        $attemptStages = @($attempts.ToArray() | ForEach-Object {
            $stageResult = Get-YakuObjectPropertyValue -Object $_ -Name 'result' -Default $null
            $stageState = if ($stageResult) { Get-YakuObjectPropertyValue -Object $stageResult -Name 'state' -Default $null } else { $null }
            [pscustomobject]@{
                step = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $_ -Name 'step' -Default '')
                ok = if ($stageResult) { (Get-YakuObjectPropertyValue -Object $stageResult -Name 'ok' -Default $false) -eq $true } else { $false }
                reason = if ($stageResult) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $stageResult -Name 'reason' -Default '') } else { '' }
                inputTextLength = if ($stageState) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stageState -Name 'inputTextLength' -Default -1) -Default -1 } else { -1 }
                clickX = if ($stageResult) { Get-YakuObjectPropertyValue -Object $stageResult -Name 'clickX' -Default $null } else { $null }
                clickY = if ($stageResult) { Get-YakuObjectPropertyValue -Object $stageResult -Name 'clickY' -Default $null } else { $null }
                selectorSource = if ($stageResult) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $stageResult -Name 'selectorSource' -Default '') } else { '' }
                selectedText = if ($stageResult) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $stageResult -Name 'selectedText' -Default '') } else { '' }
                beforeInputTextLength = if ($stageResult) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stageResult -Name 'beforeInputTextLength' -Default -1) -Default -1 } else { -1 }
                afterInputTextLength = if ($stageResult) { ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $stageResult -Name 'afterInputTextLength' -Default -1) -Default -1 } else { -1 }
            }
        })
        $result = [pscustomobject]@{
            ok = [bool]$sent
            method = 'staged-synthetic-native-enter-send'
            reason = $sendReason
            logPath = $diagPath
            beforeInputTextLength = $inputLength
            clickedSendButton = $chosen
            clickX = $sendX
            clickY = $sendY
            retryAttempted = [bool]$retryAttempted
            enterAttempted = [bool]$enterAttempted
            enterRolledBack = [bool]$enterRolledBack
            attempts = @($attempts.ToArray())
            attemptStages = $attemptStages
            state = $stateAfter
            sendButtonCandidates = $afterCandidates
        }
        if (-not $sent) { Write-YakuLog "Copilot staged send failed. reason=$sendReason stages=$(ConvertTo-YakuCompactJson $attemptStages)" 'WARN' }
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'result' -Data $result
        return $result
    } catch {
        if ([string]$_.Exception.Message -match '^COPILOT_ORIGIN_MISMATCH:') { throw }
        $errorData = Get-YakuDiagnosticErrorData -ErrorRecord $_ -LogPath $diagPath
        Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'exception' -Data $errorData
        $stateAfterException = $null
        try {
            $exceptionSnap = Get-YakuCopilotSendDiagnosticSnapshot -Page $Page -Label 'send-exception-final' -TimeoutSeconds 15
            Write-YakuCopilotInputDiagnosticEvent -Path $diagPath -Event 'snapshot-send-exception-final' -Data $exceptionSnap
            $stateAfterException = Get-YakuObjectPropertyValue -Object $exceptionSnap -Name 'state'
        } catch {
            try { $stateAfterException = Get-YakuCopilotState -Page $Page -TimeoutSeconds 10 } catch {}
        }
        return [pscustomobject]@{ ok=$false; method='staged-synthetic-native-enter-send'; reason='exception'; logPath=$diagPath; error=$_.Exception.Message; context='Invoke-YakuCopilotSendPrompt'; exception=$errorData; attempts=@($attempts.ToArray()); state=$stateAfterException }
    }
}

function Invoke-YakuCopilotResponseSlice {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)]$BaselineState,
        [AllowNull()][string]$RequestId,
        [int]$TimeoutSeconds = 600,
        [ValidateSet('labeled','numbered')][string]$AnswerFormat = 'labeled'
    )
    $BaselineState = ConvertTo-YakuCdpResultObject -Value $BaselineState -Context 'Wait-YakuCopilotResponse:baseline'
    $baseline = [ordered]@{
        latestResponseText = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'latestResponseText' -Default '')
        responseCount = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'responseCount' -Default 0) -Default 0
        mainTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'mainTextLength' -Default 0) -Default 0
        requestId = ConvertTo-YakuSafeString -Value $RequestId
    }
    $baselineJson = $baseline | ConvertTo-Json -Depth 10 -Compress
    $answerFormatJson = $AnswerFormat | ConvertTo-Json -Compress
    $timeoutMs = [int]([Math]::Max(1, $TimeoutSeconds) * 1000)
    $body = @'
const baseline = __BASELINE_JSON__;
const timeoutMs = __TIMEOUT_MS__;
const answerFormat = __ANSWER_FORMAT__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const requestId = String(baseline.requestId || '');
const labelRe = /(^|\n)\s*(FULL_TEXT|BRIEF_TEXT|JAPANESE_TEXT|FULL_NOTES|BRIEF_NOTES|JAPANESE_NOTES)\s*:/i;
const startLabelRe = /(^|\n)\s*(FULL_TEXT|JAPANESE_TEXT)\s*:/i;
const endMarkerRe = requestId
  ? new RegExp('YAKULINGO_END:' + requestId, 'i')
  : /\bYAKULINGO\\?_(?:END|DONE)\b/i;
const jsonKeyRe = /"(?:full_text|brief_text|japanese_text|FULL_TEXT|BRIEF_TEXT|JAPANESE_TEXT)"\s*:/;
const numberedItemRe = /(^|\n)\s*(?:\[\[ID:\d+\]\]\s*)?\d{1,4}\.\s|\[\[ID:\d+\]\]\s*\d{1,4}\.\s/;
const idMarkerRe = /\[\[ID:\d+\]\]/;
const echoEndMarkers = ['SOURCE_END:', '===END_INPUT_TEXT:', 'SOURCE_ITEMS_END'];
const diagnosticTailLength = answerFormat === 'numbered' ? 20000 : 2000;
const stripMdEscapes = (s) => String(s || '').replace(/\\([\\\[\]_*<>#+\-.!()`~|{}])/g, '$1');
const mainText = () => ((document.querySelector('main') || document.body)?.innerText || '');
const repairJsonText = (text) => String(text || '')
  .replace(/full\\_text/g, 'full_text')
  .replace(/full\\_notes/g, 'full_notes')
  .replace(/brief\\_text/g, 'brief_text')
  .replace(/brief\\_notes/g, 'brief_notes')
  .replace(/japanese\\_text/g, 'japanese_text')
  .replace(/japanese\\_notes/g, 'japanese_notes');
const isLikelyOutputJson = (text) => {
  try {
    const obj = JSON.parse(repairJsonText(text));
    if (!obj || typeof obj !== 'object') return false;
    if ((obj.full_text || obj.FULL_TEXT) && (obj.brief_text || obj.BRIEF_TEXT)) return true;
    if (obj.japanese_text || obj.JAPANESE_TEXT) return true;
    return false;
  } catch (e) { return false; }
};
const extractFirstJsonObject = (text) => {
  const t = String(text || '');
  for (let start = 0; start < t.length; start++) {
    if (t[start] !== '{') continue;
    let depth = 0, inStr = false, esc = false;
    for (let i = start; i < t.length; i++) {
      const ch = t[i];
      if (inStr) {
        if (esc) esc = false;
        else if (ch === '\\') esc = true;
        else if (ch === '"') inStr = false;
      } else {
        if (ch === '"') inStr = true;
        else if (ch === '{') depth++;
        else if (ch === '}') {
          depth--;
          if (depth === 0) {
            const cand = repairJsonText(t.slice(start, i + 1).trim());
            if (jsonKeyRe.test(cand) && isLikelyOutputJson(cand)) return cand;
            break;
          }
        }
      }
    }
  }
  return '';
};
const cutFromFirstOutputLabel = (text) => {
  const t = String(text || '');
  const m = t.match(startLabelRe);
  if (m && typeof m.index === 'number') {
    const rest = t.slice(m.index + (m[1] || '').length);
    const end = rest.search(endMarkerRe);
    if (end >= 0) {
      const tail = rest.slice(end).match(endMarkerRe);
      const markerLen = tail ? tail[0].length : 'YAKULINGO_END'.length;
      return rest.slice(0, end + markerLen);
    }
    return rest;
  }
  return t;
};
const trimPromptEcho = (text) => {
  let t = String(text || '');
  let cutIndex = -1, cutLen = 0;
  for (const m of echoEndMarkers) {
    const idx = t.lastIndexOf(m);
    if (idx > cutIndex) { cutIndex = idx; cutLen = m.length; }
  }
  if (cutIndex >= 0) t = t.slice(cutIndex + cutLen);
  return t;
};
const cutFromFirstNumberedItem = (text) => {
  const t = String(text || '');
  const m = t.match(numberedItemRe);
  if (m && typeof m.index === 'number') {
    const rest = t.slice(m.index + (m[1] || '').length);
    const end = rest.search(endMarkerRe);
    if (end >= 0) {
      const tail = rest.slice(end).match(endMarkerRe);
      const markerLen = tail ? tail[0].length : 'YAKULINGO_END'.length;
      return rest.slice(0, end + markerLen);
    }
    return rest;
  }
  return t;
};
const cleanCandidate = (text) => {
  let t = stripMdEscapes(text).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  if (!t) return '';
  t = trimPromptEcho(t).trim();
  const json = extractFirstJsonObject(t);
  if (json) return json;
  if (answerFormat === 'numbered' && numberedItemRe.test(t)) return cutFromFirstNumberedItem(t).trim();
  if (startLabelRe.test(t)) return cutFromFirstOutputLabel(t).trim();
  return t;
};
const looksLikePrompt = (text) => /SOURCE_BEGIN|SOURCE_END|SOURCE_START|SOURCE_ITEMS_BEGIN|SOURCE_ITEMS_END|===INPUT_TEXT===|===END_INPUT_TEXT===|Rules\s*\(critical\)|Rules\s*:|Do not skip, merge, reorder|Do not add, delete, merge, split, or renumber|Output must be ONLY the numbered list|Required output|Treat source text|Treat SOURCE as text|Treat SOURCE_ITEMS|Treat INPUT_TEXT|Translation-only|Output exactly one answer block|Return one JSON object|Return exactly one JSON object/i.test(String(text || ''));
const looksLikePromptStructural = (text) => /SOURCE_BEGIN|SOURCE_END|SOURCE_START|SOURCE_ITEMS_BEGIN|SOURCE_ITEMS_END|===INPUT_TEXT===|===END_INPUT_TEXT===|<translation for item|\{translation for item|Output format\s*:/i.test(String(text || ''));
const labeledValue = (text, label) => {
  const labels = 'FULL_TEXT|BRIEF_TEXT|JAPANESE_TEXT|FULL_NOTES|BRIEF_NOTES|JAPANESE_NOTES';
  const re = new RegExp('(^|\\n)\\s*' + label + '\\s*:\\s*([\\s\\S]*?)(?=\\n\\s*(?:' + labels + ')\\s*:|\\n?\\s*YAKULINGO\\\\?_(?:END|DONE)\\b|$)', 'i');
  const m = String(text || '').match(re);
  return m ? String(m[2] || '').trim() : '';
};
const hasUsefulLabeledOutput = (text) => {
  const t = String(text || '');
  if (/FULL_TEXT\s*:/i.test(t) || /BRIEF_TEXT\s*:/i.test(t)) {
    return labeledValue(t, 'FULL_TEXT').length > 0 && labeledValue(t, 'BRIEF_TEXT').length > 0;
  }
  if (/JAPANESE_TEXT\s*:/i.test(t)) return labeledValue(t, 'JAPANESE_TEXT').length > 0;
  return false;
};
const hasUsableNumberedOutput = (text) => {
  const t = String(text || '');
  return idMarkerRe.test(t) && numberedItemRe.test(t);
};
const hasCompleteNumberedOutput = (text) => {
  const t = String(text || '');
  return endMarkerRe.test(t) && hasUsableNumberedOutput(t);
};
const hasUsableOutput = (text) => {
  if (answerFormat === 'numbered') return hasUsableNumberedOutput(text);
  const t = String(text || '');
  if (isLikelyOutputJson(t)) return true;
  return hasUsefulLabeledOutput(t);
};
const hasCompleteLabeledOutput = (text) => {
  const t = String(text || '');
  if (!endMarkerRe.test(t)) return false;
  return hasUsefulLabeledOutput(t);
};
const hasCompleteOutput = (text) => answerFormat === 'numbered' ? hasCompleteNumberedOutput(text) : hasCompleteLabeledOutput(text);
const responseTextSoFar = () => {
  const t = mainText();
  let after = t.length > Math.max(0, baseline.mainTextLength || 0)
    ? t.substring(Math.max(0, baseline.mainTextLength || 0)) : '';
  let cutIndex = -1, cutLen = 0;
  for (const m of echoEndMarkers) {
    const idx = after.lastIndexOf(m);
    if (idx > cutIndex) { cutIndex = idx; cutLen = m.length; }
  }
  // Until an input-end marker appears, the page is still echoing the prompt.
  if (cutIndex < 0) return after;
  return after.slice(cutIndex + cutLen);
};
const answerLengthSoFar = () => responseTextSoFar().length;
const latestFromCopilotTail = () => {
  const afterBaseline = responseTextSoFar();
  if (!afterBaseline) return '';
  const json = extractFirstJsonObject(afterBaseline);
  if (json) return json;
  const labelMatch = afterBaseline.match(labelRe);
  if (labelMatch && typeof labelMatch.index === 'number') return afterBaseline.slice(labelMatch.index + (labelMatch[1] || '').length);
  return afterBaseline;
};
const candidateList = () => {
  const out = [];
  const latest = YakuCopilotDom.latestResponse();
  if (latest && latest.text && (latest.count > (baseline.responseCount || 0) || latest.text !== (baseline.latestResponseText || ''))) {
    out.push({ text: latest.text, source: 'latest-response:' + latest.selector, responseCount: latest.count });
  }
  const tail = latestFromCopilotTail();
  if (tail) out.push({ text: tail, source: 'main-diff-after-baseline', responseCount: latest ? latest.count : 0 });
  return out;
};
const start = Date.now();
let previous = '';
let stable = 0;
let lastCandidate = '';
let lastMeta = null;
let sawBusy = false;
let sawActivity = false;
let activityMeta = null;
let notBusyTicksAfterOutput = 0;
let notBusyTicksAfterBusyNoOutput = 0;
while (Date.now() - start < timeoutMs) {
  const busy = YakuCopilotDom.generating();
  if (busy) sawBusy = true;
  const activityLatest = YakuCopilotDom.latestResponse();
  const activityLatestText = String((activityLatest && activityLatest.text) || '');
  const responseActivity = activityLatestText && !looksLikePromptStructural(activityLatestText) &&
    (activityLatest.count > (baseline.responseCount || 0) || activityLatestText !== (baseline.latestResponseText || ''));
  const thinkingActivity = YakuCopilotDom.thinkingInfo ? YakuCopilotDom.thinkingInfo() : { active:false };
  const thinkingNow = !!(thinkingActivity && thinkingActivity.active);
  const issueNow = YakuCopilotDom.copilotIssueInfo ? YakuCopilotDom.copilotIssueInfo(activityLatest) : null;
  if (issueNow && issueNow.kind === 'security_check') {
    return { answerFormat, ok:false, stopped:true, timeout:false, reason:'security-check', errorCode:'COPILOT_SECURITY_CHECK', copilotIssue:issueNow, text:'', elapsedMs:Date.now() - start, sawBusy, sawActivity, activityMeta, finalBusy:busy, finalThinking:thinkingNow, finalState:YakuCopilotDom.state(), mainTail:mainText().slice(-diagnosticTailLength), answerLengthSoFar:answerLengthSoFar() };
  }
  if (responseActivity || thinkingNow || busy) {
    sawActivity = true;
    if (!activityMeta) {
      activityMeta = responseActivity
        ? { kind:'assistant-response', responseCount:activityLatest.count || 0, textLength:String(activityLatest.text || '').length, elapsedMs:Date.now() - start }
        : (thinkingNow
          ? { kind:'thinking-status', selector:thinkingActivity.selector || '', textLength:thinkingActivity.textLength || 0, elapsedMs:Date.now() - start }
          : { kind:'stop-button-visible', elapsedMs:Date.now() - start });
    }
  }
  let sawCandidateThisRound = false;
  const seenCandidatesThisRound = new Set();
  for (const raw of candidateList()) {
    const rawText = String(raw.text || '');
    if (!rawText.trim()) continue;
    const candidate = cleanCandidate(rawText);
    if (!candidate || !hasUsableOutput(candidate)) continue;
    if (answerFormat === 'numbered') {
      // Numbered file-translation answers may legitimately contain content such as
      // "(Source: Autodata)".  Reject only structural prompt echoes; a complete
      // numbered answer without structural markers must be accepted.
      if (looksLikePromptStructural(candidate)) continue;
    } else if (looksLikePrompt(candidate)) continue;
    // The same answer is commonly visible through both the assistant-message
    // node and the main-text delta. Count it once per poll so stability cannot
    // be reached inside a single sampling cycle.
    if (seenCandidatesThisRound.has(candidate)) continue;
    seenCandidatesThisRound.add(candidate);
    sawCandidateThisRound = true;
    lastCandidate = candidate;
    lastMeta = { source: raw.source, busy, sawBusy, responseCount: raw.responseCount || 0, elapsedMs: Date.now() - start };
    if (hasCompleteOutput(candidate)) {
      let stopResult = null;
      if (busy && YakuCopilotDom.clickStopButton) {
        try { stopResult = await YakuCopilotDom.clickStopButton(); await sleep(900); } catch (e) { stopResult = { ok:false, reason:'stop_exception', message:String(e && e.message || e) }; }
      }
      const completeTag = answerFormat === 'numbered' ? 'numbered-complete' : 'labeled-complete';
      return { answerFormat, ok:true, text:candidate, source: raw.source + (busy ? ':' + completeTag + '-stop' : ':' + completeTag), elapsedMs: Date.now() - start, responseCount: raw.responseCount || 0, sawBusy, completedBy: busy ? completeTag + '-stop-clicked' : completeTag, stopResult, answerLengthSoFar: answerLengthSoFar() };
    }
    if (candidate === previous) stable += 1; else stable = 0;
    previous = candidate;
  }
  if (!busy && lastCandidate) {
    notBusyTicksAfterOutput++;
    notBusyTicksAfterBusyNoOutput = 0;
    // Keep polling: a stable or stopped-looking candidate is incomplete until
    // the request-scoped YAKULINGO_END marker is present.
  } else if (!busy && !thinkingNow && sawBusy && !lastCandidate) {
    notBusyTicksAfterBusyNoOutput++;
    if (notBusyTicksAfterBusyNoOutput >= 8) {
      return { answerFormat, ok:false, stopped:true, timeout:false, reason:'stopped-no-usable-output', text:'', elapsedMs: Date.now() - start, sawBusy, sawActivity, activityMeta, finalBusy:false, finalThinking:false, finalState:YakuCopilotDom.state(), mainTail: mainText().slice(-diagnosticTailLength), answerLengthSoFar: answerLengthSoFar() };
    }
  } else if (busy || thinkingNow || !sawCandidateThisRound) {
    notBusyTicksAfterOutput = 0;
    if (busy || thinkingNow) notBusyTicksAfterBusyNoOutput = 0;
  }
  await sleep(busy ? 450 : 350);
}
const finalLatest = YakuCopilotDom.latestResponse();
const finalBusyNow = YakuCopilotDom.generating();
const finalThinkingNow = !!(YakuCopilotDom.thinkingInfo && YakuCopilotDom.thinkingInfo().active);
const finalIssueNow = YakuCopilotDom.copilotIssueInfo ? YakuCopilotDom.copilotIssueInfo(finalLatest) : null;
if (lastCandidate) return { answerFormat, ok:false, timeout:true, text:lastCandidate, meta:lastMeta, elapsedMs:Date.now() - start, completedBy:'slice-timeout-with-output', sawBusy, sawActivity, activityMeta, finalBusy:finalBusyNow, finalThinking:finalThinkingNow, copilotIssue:finalIssueNow, finalState:YakuCopilotDom.state(), mainTail:mainText().slice(-diagnosticTailLength), answerLengthSoFar:answerLengthSoFar() };
return { answerFormat, ok:false, timeout:true, text:lastCandidate, meta:lastMeta, elapsedMs:Date.now() - start, sawBusy, sawActivity, activityMeta, finalBusy:finalBusyNow, finalThinking:finalThinkingNow, copilotIssue:finalIssueNow, finalState:YakuCopilotDom.state(), mainTail:mainText().slice(-diagnosticTailLength), answerLengthSoFar:answerLengthSoFar() };
'@
    $body = $body.Replace('__BASELINE_JSON__', $baselineJson).Replace('__TIMEOUT_MS__', [string]$timeoutMs).Replace('__ANSWER_FORMAT__', $answerFormatJson)
    $expr = New-YakuCopilotDomExpression -Body $body
    try {
        $wait = Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds ([int]([Math]::Max(10, $TimeoutSeconds) + 15))
        return (ConvertTo-YakuCdpResultObject -Value $wait -Context 'Invoke-YakuCopilotResponseSlice')
    } catch {
        return [pscustomobject]@{ ok=$false; reason='exception'; error=$_.Exception.Message; context='Invoke-YakuCopilotResponseSlice'; timeout=$false; text='' }
    }
}

function Invoke-YakuCopilotSilentStartConfirmation {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)]$BaselineState,
        [int]$ConfirmMilliseconds = 2000
    )
    $BaselineState = ConvertTo-YakuCdpResultObject -Value $BaselineState -Context 'Invoke-YakuCopilotSilentStartConfirmation:baseline'
    $baseline = [ordered]@{
        latestResponseText = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'latestResponseText' -Default '')
        responseCount = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $BaselineState -Name 'responseCount' -Default 0) -Default 0
    }
    $baselineJson = $baseline | ConvertTo-Json -Depth 10 -Compress
    $confirmMs = [int][Math]::Max(1000, [Math]::Min(5000, $ConfirmMilliseconds))
    $body = @'
const baseline = __BASELINE_JSON__;
const confirmMs = __CONFIRM_MS__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const started = Date.now();
const samples = [];
const promptEchoRe = /SOURCE_BEGIN|SOURCE_END|SOURCE_START|SOURCE_ITEMS_BEGIN|SOURCE_ITEMS_END|===INPUT_TEXT===|===END_INPUT_TEXT===|<translation for item/i;
const selectorCount = (selector) => { try { return document.querySelectorAll(selector).length; } catch (e) { return -1; } };
const getDetectionCounts = () => ({
  loadingMessage: selectorCount('[data-testid="loading-message"]'),
  roleStatus: selectorCount('[role="status"]'),
  ariaLive: selectorCount('[aria-live]'),
  assistantResponses: (YakuCopilotDom.latestResponse().count || 0),
  stopButtonVisible: YakuCopilotDom.generating ? !!YakuCopilotDom.generating() : false
});
const getActivity = () => {
  const latest = YakuCopilotDom.latestResponse();
  const latestText = String((latest && latest.text) || '');
  const responseChanged = !!(latestText && !promptEchoRe.test(latestText) &&
    (latest.count > (baseline.responseCount || 0) || latestText !== (baseline.latestResponseText || '')));
  const thinking = YakuCopilotDom.thinkingInfo ? YakuCopilotDom.thinkingInfo() : { active:false };
  const busyNow = YakuCopilotDom.generating ? YakuCopilotDom.generating() : false;
  return {
    active: responseChanged || !!(thinking && thinking.active) || busyNow,
    kind: responseChanged ? 'assistant-response'
        : ((thinking && thinking.active) ? 'thinking-status'
        : (busyNow ? 'stop-button-visible' : '')),
    responseCount: latest ? (latest.count || 0) : 0,
    responseTextLength: latest ? String(latest.text || '').length : 0,
    thinkingSelector: thinking ? (thinking.selector || '') : '',
    thinkingTextLength: thinking ? (thinking.textLength || 0) : 0
  };
};
while (Date.now() - started < confirmMs) {
  const activity = getActivity();
  if (samples.length < 6) samples.push({ elapsedMs:Date.now() - started, active:activity.active, kind:activity.kind, responseCount:activity.responseCount, responseTextLength:activity.responseTextLength, thinkingTextLength:activity.thinkingTextLength });
  if (activity.active) return { silent:false, activity, elapsedMs:Date.now() - started, samples };
  await sleep(500);
}
const finalActivity = getActivity();
if (finalActivity.active) return { silent:false, activity:finalActivity, elapsedMs:Date.now() - started, samples };
// 停止ボタンが見えている＝生成中なら絶対に打ち切らない（クリックしない）
const stopNow = YakuCopilotDom.findStopButton ? YakuCopilotDom.findStopButton() : null;
if (stopNow) {
  return {
    silent:false,
    activity:{ active:true, kind:'stop-button-visible', responseCount:finalActivity.responseCount, responseTextLength:finalActivity.responseTextLength, thinkingSelector:'', thinkingTextLength:0 },
    elapsedMs:Date.now() - started,
    samples
  };
}
const detectionCounts = getDetectionCounts();
return { silent:true, misdetected:false, activity:finalActivity, elapsedMs:Date.now() - started, samples, stopResult:null, detectionCounts, finalState:YakuCopilotDom.state() };
'@
    $body = $body.Replace('__BASELINE_JSON__', $baselineJson).Replace('__CONFIRM_MS__', [string]$confirmMs)
    $expr = New-YakuCopilotDomExpression -Body $body
    try {
        $result = Invoke-YakuCdpEval -Page $Page -Expression $expr -TimeoutSeconds 12
        return (ConvertTo-YakuCdpResultObject -Value $result -Context 'Invoke-YakuCopilotSilentStartConfirmation')
    } catch {
        return [pscustomobject]@{ silent=$false; error=$_.Exception.Message; context='Invoke-YakuCopilotSilentStartConfirmation'; confirmationFailed=$true }
    }
}

function Set-YakuCopilotProgressPhase {
    param(
        [AllowNull()]$ProgressState,
        [Parameter(Mandatory=$true)][string]$Phase,
        [Parameter(Mandatory=$true)][string]$Label,
        [AllowNull()][string]$Detail = '',
        [int]$Progress = 0
    )
    if ($null -eq $ProgressState) { return }
    try {
        $displayProgress = [int]$Progress
        $displayLabel = [string]$Label
        $displayDetail = [string]$Detail
        $batchCurrent = 0; $batchTotal = 0; $batchStart = 0; $batchEnd = 0; $batchInputLength = 0
        try { $batchCurrent = [int]$ProgressState['batch_current']; $batchTotal = [int]$ProgressState['batch_total']; $batchStart = [int]$ProgressState['batch_progress_start']; $batchEnd = [int]$ProgressState['batch_progress_end']; $batchInputLength = [int]$ProgressState['batch_input_length'] } catch {}
        if ($batchCurrent -ge 1 -and $batchEnd -gt $batchStart) {
            $localProgress = [Math]::Min(100, [Math]::Max(0, [int]$Progress))
            $displayProgress = $batchStart + [int][Math]::Floor((($batchEnd - $batchStart) * $localProgress) / 100.0)
            if ($batchTotal -gt 1) { $displayLabel = "バッチ $($batchCurrent)/$($batchTotal): $Label" }
            $inputDetail = if ($batchInputLength -gt 0) { "入力 $($batchInputLength)字" } else { '' }
            $displayDetail = if ([string]::IsNullOrWhiteSpace($Detail)) { $inputDetail } elseif ([string]::IsNullOrWhiteSpace($inputDetail)) { [string]$Detail } else { "$inputDetail / $Detail" }
        }
        $current = 0
        try { $current = [int]$ProgressState['progress'] } catch { $current = 0 }
        $filePrefix = ''
        try { $filePrefix = [string]$ProgressState['file_progress_prefix'] } catch {}
        if (-not [string]::IsNullOrWhiteSpace($filePrefix) -and $Phase -eq 'generating') {
            $displayLabel = $filePrefix
            $displayDetail = if ([string]::IsNullOrWhiteSpace($displayDetail)) { '生成中' } else { "生成中: $displayDetail" }
        }
        $ProgressState['phase'] = $Phase
        $ProgressState['label'] = $displayLabel
        $ProgressState['detail'] = $displayDetail
        $ProgressState['progress'] = [int][Math]::Max($current, [Math]::Min(99, [Math]::Max(0, $displayProgress)))
        $ProgressState['updated_at'] = (Get-Date).ToString('s')
        try { Write-YakuProgressStateFile -ProgressState $ProgressState } catch {}
    } catch {}
}

function Wait-YakuCopilotResponse {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)]$BaselineState,
        [AllowNull()][string]$RequestId,
        [int]$TimeoutSeconds = 600,
        [ValidateSet('labeled','numbered')][string]$AnswerFormat = 'labeled',
        [int]$Port = 0,
        [string]$Url = '',
        [int]$FirstActivityTimeoutMs = 45000,
        [AllowNull()]$ProgressState
    )
    $deadline = (Get-Date).AddSeconds([Math]::Max(30, $TimeoutSeconds))
    $startedAt = Get-Date
    $sliceCount = 0
    $reacquireCount = 0
    $lastRecoveryReason = ''
    $lastCandidate = ''
    $lastCandidateChangedAt = $null
    $lastMeta = $null
    $lastMainTail = ''
    $echoBaseLen = -1
    $maxAnswerLen = 0
    $sawBusy = $false
    $firstActivitySeen = $false
    $firstActivityTimeoutMs = [int][Math]::Max(5000, [Math]::Min(180000, $FirstActivityTimeoutMs))
    $silentConfirmMs = 2000
    $incompleteIdleStopSeconds = 25
    $notBusyNoOutputSlices = 0
    $issueStreakKind = ''
    $issueStreakStartedAt = $null

    while ((Get-Date) -lt $deadline) {
        try { $null = Assert-YakuCopilotPageTrusted -Page $Page -Stage 'response-read' }
        catch {
            $trustError = [string]$_.Exception.Message
            if ($trustError -match '^COPILOT_ORIGIN_MISMATCH:') {
                return [pscustomobject]@{ ok=$false; reason='origin-mismatch'; error=$trustError; context='Wait-YakuCopilotResponse'; timeout=$false; text=''; mainTail=''; sliceCount=$sliceCount; reacquireCount=$reacquireCount; errorCode='COPILOT_ORIGIN_MISMATCH' }
            }
            $lastRecoveryReason = $trustError
            if ($Port -gt 0) {
                try {
                    if ([string]::IsNullOrWhiteSpace($Url)) { $Page = Get-YakuCopilotPage -Port $Port }
                    else { $Page = Get-YakuCopilotPage -Port $Port -Url $Url }
                    $reacquireCount++
                    Write-YakuLog "Copilot response watcher reacquired page after unknown origin state. reacquireCount=$reacquireCount" 'WARN'
                    continue
                } catch { $lastRecoveryReason = $_.Exception.Message }
            }
            Start-Sleep -Milliseconds 350
            continue
        }
        $remainingSeconds = [int][Math]::Ceiling(($deadline - (Get-Date)).TotalSeconds)
        if ($remainingSeconds -le 0) { break }
        # V77: keep the conservative 2-second initial slices and reduce the
        # active-response completion interval from 5s to 3s. Completion rules
        # (request ID + end marker) are unchanged.
        $sliceLimit = if ($firstActivitySeen) { 3 } else { 2 }
        $sliceSeconds = [int][Math]::Min($sliceLimit, [Math]::Max(1, $remainingSeconds))
        $sliceCount++
        $slice = Invoke-YakuCopilotResponseSlice -Page $Page -BaselineState $BaselineState -RequestId $RequestId -TimeoutSeconds $sliceSeconds -AnswerFormat $AnswerFormat
        $slice = ConvertTo-YakuCdpResultObject -Value $slice -Context 'Wait-YakuCopilotResponse:slice'
        $sliceOk = (Get-YakuObjectPropertyValue -Object $slice -Name 'ok' -Default $false) -eq $true
        $sliceReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $slice -Name 'reason' -Default '')
        $sliceError = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $slice -Name 'error' -Default '')
        $sliceText = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $slice -Name 'text' -Default '')
        $sliceTail = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $slice -Name 'mainTail' -Default '')
        if (-not [string]::IsNullOrWhiteSpace($sliceTail)) { $lastMainTail = $sliceTail }
        $sliceAnswerLen = 0
        try { $sliceAnswerLen = [int](Get-YakuObjectPropertyValue -Object $slice -Name 'answerLengthSoFar' -Default 0) } catch {}
        if ($echoBaseLen -lt 0) { $echoBaseLen = $sliceAnswerLen }
        $netAnswerLen = [Math]::Max(0, $sliceAnswerLen - $echoBaseLen)
        if ($netAnswerLen -gt $maxAnswerLen) { $maxAnswerLen = $netAnswerLen }
        if ($ProgressState) {
            $approxChars = $maxAnswerLen
            $expectedChars = 0.0
            try { $expectedChars = [double]$ProgressState['batch_expected_chars'] } catch { $expectedChars = 0.0 }
            $charBased = if ($expectedChars -gt 0) {
                42 + [int][Math]::Floor(46.0 * [Math]::Min(1.0, ($approxChars / $expectedChars)))
            } else { 42 }
            $timeFloor = [Math]::Min(60, 42 + $sliceCount)
            $generationProgress = [Math]::Min(88, [Math]::Max($charBased, $timeFloor))
            Set-YakuCopilotProgressPhase -ProgressState $ProgressState -Phase 'generating' -Label '生成中' -Detail "Copilotが応答を生成しています ($approxChars/$([int][Math]::Ceiling($expectedChars))字目安)" -Progress $generationProgress
        }
        if (-not [string]::IsNullOrWhiteSpace($sliceText)) {
            if ($sliceText -ne $lastCandidate) {
                $lastCandidate = $sliceText
                $lastCandidateChangedAt = Get-Date
            }
            $lastMeta = Get-YakuObjectPropertyValue -Object $slice -Name 'meta' -Default $lastMeta
        }
        if ((Get-YakuObjectPropertyValue -Object $slice -Name 'sawBusy' -Default $false) -eq $true) { $sawBusy = $true }
        if ((Get-YakuObjectPropertyValue -Object $slice -Name 'sawActivity' -Default $false) -eq $true) { $firstActivitySeen = $true }
        if ($sliceOk) {
            try {
                $slice | Add-Member -NotePropertyName sliceCount -NotePropertyValue $sliceCount -Force
                $slice | Add-Member -NotePropertyName reacquireCount -NotePropertyValue $reacquireCount -Force
                $slice | Add-Member -NotePropertyName lastRecoveryReason -NotePropertyValue $lastRecoveryReason -Force
                $slice | Add-Member -NotePropertyName deadlineExceeded -NotePropertyValue $false -Force
            } catch {}
            return $slice
        }
        $sliceErrorCode = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $slice -Name 'errorCode' -Default '')
        $sliceIssue = Get-YakuObjectPropertyValue -Object $slice -Name 'copilotIssue' -Default $null
        if (-not [string]::IsNullOrWhiteSpace($sliceErrorCode) -and $sliceErrorCode -match '^COPILOT_(?:SECURITY_CHECK|RATE_LIMIT|BUSY|REPLY_ERROR|REFUSAL|REFUSAL_OR_LOGIN)$') {
            try {
                $slice | Add-Member -NotePropertyName sliceCount -NotePropertyValue $sliceCount -Force
                $slice | Add-Member -NotePropertyName reacquireCount -NotePropertyValue $reacquireCount -Force
                $slice | Add-Member -NotePropertyName lastRecoveryReason -NotePropertyValue $lastRecoveryReason -Force
                $slice | Add-Member -NotePropertyName deadlineExceeded -NotePropertyValue $false -Force
            } catch {}
            return $slice
        }

        $recoverable = (($sliceReason -eq 'exception' -and (Test-YakuCdpContextDestroyedMessage -Message $sliceError)) -or ($sliceError -match '(?i)websocket.*closed|CDP response timed out|Cannot find context|No target with given id'))
        if ($recoverable -and $Port -gt 0) {
            $lastRecoveryReason = if ([string]::IsNullOrWhiteSpace($sliceError)) { $sliceReason } else { $sliceError }
            try { $null = Remove-YakuCdpCachedSocket -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $Page) } catch {}
            try {
                if ([string]::IsNullOrWhiteSpace($Url)) { $Page = Get-YakuCopilotPage -Port $Port }
                else { $Page = Get-YakuCopilotPage -Port $Port -Url $Url }
                $reacquireCount++
                Write-YakuLog "Copilot response watcher reacquired page. slice=$sliceCount reacquireCount=$reacquireCount reason=$lastRecoveryReason" 'WARN'
                continue
            } catch {
                $lastRecoveryReason = $_.Exception.Message
                Write-YakuLog "Copilot response watcher page reacquire failed. slice=$sliceCount error=$lastRecoveryReason" 'WARN'
                Start-Sleep -Milliseconds 350
                continue
            }
        }
        if ($sliceReason -eq 'exception') {
            return [pscustomobject]@{ ok=$false; reason='exception'; error=$sliceError; context='Wait-YakuCopilotResponse'; timeout=$false; text=$lastCandidate; mainTail=$lastMainTail; sliceCount=$sliceCount; reacquireCount=$reacquireCount; lastRecoveryReason=$lastRecoveryReason; sawBusy=$sawBusy; deadlineExceeded=$false }
        }

        $responseElapsedMs = [int]((Get-Date) - $startedAt).TotalMilliseconds
        if (-not $firstActivitySeen -and $responseElapsedMs -ge $firstActivityTimeoutMs) {
            Write-YakuLog "Copilot first activity not detected; starting silent confirmation. elapsedMs=$responseElapsedMs confirmMs=$silentConfirmMs" 'WARN'
            $confirmation = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCopilotSilentStartConfirmation -Page $Page -BaselineState $BaselineState -ConfirmMilliseconds $silentConfirmMs) -Context 'Wait-YakuCopilotResponse:silent-confirmation'
            if ((Get-YakuObjectPropertyValue -Object $confirmation -Name 'silent' -Default $false) -eq $true) {
                $stopResult = Get-YakuObjectPropertyValue -Object $confirmation -Name 'stopResult' -Default $null
                $misdetected = (Get-YakuObjectPropertyValue -Object $confirmation -Name 'misdetected' -Default $false) -eq $true
                $silentReason = if ($misdetected) { 'silent-start-timeout-but-generating' } else { 'silent-start-timeout' }
                $detectionCounts = Get-YakuObjectPropertyValue -Object $confirmation -Name 'detectionCounts' -Default $null
                Write-YakuLog "Copilot silent start confirmed (stop click skipped). reason=$silentReason elapsedMs=$responseElapsedMs detectionCounts=$(ConvertTo-YakuCompactJson $detectionCounts)" 'WARN'
                return [pscustomobject]@{
                    answerFormat = $AnswerFormat
                    ok = $false
                    stopped = $true
                    retryable = $true
                    timeout = $false
                    reason = $silentReason
                    errorCode = 'COPILOT_SILENT_START_TIMEOUT'
                    text = ''
                    mainTail = $lastMainTail
                    elapsedMs = [int]((Get-Date) - $startedAt).TotalMilliseconds
                    firstActivityTimeoutMs = $firstActivityTimeoutMs
                    confirmationMs = $silentConfirmMs
                    confirmation = $confirmation
                    stopResult = $stopResult
                    sliceCount = $sliceCount
                    reacquireCount = $reacquireCount
                    lastRecoveryReason = $lastRecoveryReason
                    sawBusy = $sawBusy
                    sawActivity = $false
                    deadlineExceeded = $false
                }
            }
            $confirmationActivity = Get-YakuObjectPropertyValue -Object $confirmation -Name 'activity' -Default $null
            if ($confirmationActivity -and (Get-YakuObjectPropertyValue -Object $confirmationActivity -Name 'active' -Default $false) -eq $true) {
                $firstActivitySeen = $true
                Write-YakuLog "Copilot first activity appeared during silent confirmation. elapsedMs=$responseElapsedMs" 'INFO'
            } elseif ((Get-YakuObjectPropertyValue -Object $confirmation -Name 'confirmationFailed' -Default $false) -eq $true) {
                # A confirmation-evaluation failure must not cause repeated stop
                # attempts. Fall back to the existing request timeout/recovery.
                $firstActivitySeen = $true
                $lastRecoveryReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $confirmation -Name 'error' -Default 'silent confirmation failed')
                Write-YakuLog "Copilot silent confirmation failed; falling back to normal watcher. error=$lastRecoveryReason" 'WARN'
            }
        }

        $finalBusy = (Get-YakuObjectPropertyValue -Object $slice -Name 'finalBusy' -Default $false) -eq $true
        $finalThinking = (Get-YakuObjectPropertyValue -Object $slice -Name 'finalThinking' -Default $false) -eq $true
        if ($finalThinking) { $firstActivitySeen = $true }
        if ($sliceIssue -and -not $finalBusy -and -not $finalThinking -and [string]::IsNullOrWhiteSpace($lastCandidate)) {
            $issueKind = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sliceIssue -Name 'kind' -Default '')
            $issueCode = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sliceIssue -Name 'errorCode' -Default '')
            if ($issueKind -eq 'security_check') {
                return [pscustomobject]@{ answerFormat=$AnswerFormat; ok=$false; stopped=$true; timeout=$false; reason='security-check'; errorCode='COPILOT_SECURITY_CHECK'; copilotIssue=$sliceIssue; text=''; mainTail=$lastMainTail; elapsedMs=[int]((Get-Date)-$startedAt).TotalMilliseconds; sliceCount=$sliceCount; reacquireCount=$reacquireCount; lastRecoveryReason=$lastRecoveryReason; sawBusy=$sawBusy; finalBusy=$false; deadlineExceeded=$false }
            }
            if (-not [string]::IsNullOrWhiteSpace($issueKind) -and -not [string]::IsNullOrWhiteSpace($issueCode)) {
                if ($issueStreakKind -ne $issueKind) {
                    $issueStreakKind = $issueKind
                    $issueStreakStartedAt = Get-Date
                } elseif (((Get-Date) - $issueStreakStartedAt).TotalMilliseconds -ge 3500) {
                    Write-YakuLog "Copilot persistent issue detected during response wait. kind=$issueKind errorCode=$issueCode" 'WARN'
                    return [pscustomobject]@{ answerFormat=$AnswerFormat; ok=$false; stopped=$true; timeout=$false; reason=('copilot-issue-' + $issueKind); errorCode=$issueCode; copilotIssue=$sliceIssue; text=''; mainTail=$lastMainTail; elapsedMs=[int]((Get-Date)-$startedAt).TotalMilliseconds; sliceCount=$sliceCount; reacquireCount=$reacquireCount; lastRecoveryReason=$lastRecoveryReason; sawBusy=$sawBusy; finalBusy=$false; deadlineExceeded=$false }
                }
            }
        } else {
            $issueStreakKind = ''
            $issueStreakStartedAt = $null
        }
        if (-not [string]::IsNullOrWhiteSpace($lastCandidate)) {
            if ($finalBusy -or $finalThinking) {
                $lastCandidateChangedAt = Get-Date
            } elseif ($null -ne $lastCandidateChangedAt -and (((Get-Date) - $lastCandidateChangedAt).TotalSeconds -ge $incompleteIdleStopSeconds)) {
                Write-YakuLog "Copilot output stopped without end marker for ${incompleteIdleStopSeconds}s while idle; exiting early. answerLength=$($lastCandidate.Length)" 'WARN'
                return [pscustomobject]@{ answerFormat=$AnswerFormat; ok=$false; stopped=$true; timeout=$false; reason='incomplete-output-stopped'; text=$lastCandidate; meta=$lastMeta; mainTail=$lastMainTail; elapsedMs=[int]((Get-Date)-$startedAt).TotalMilliseconds; sliceCount=$sliceCount; reacquireCount=$reacquireCount; lastRecoveryReason=$lastRecoveryReason; sawBusy=$sawBusy; finalBusy=$false; deadlineExceeded=$false }
            }
        }
        if ($firstActivitySeen -and $sawBusy -and -not $finalBusy -and -not $finalThinking -and [string]::IsNullOrWhiteSpace($lastCandidate)) {
            $notBusyNoOutputSlices++
            if ($notBusyNoOutputSlices -ge 2) {
                return [pscustomobject]@{ answerFormat=$AnswerFormat; ok=$false; stopped=$true; timeout=$false; reason='stopped-no-usable-output'; text=''; mainTail=$lastMainTail; elapsedMs=[int]((Get-Date)-$startedAt).TotalMilliseconds; sliceCount=$sliceCount; reacquireCount=$reacquireCount; lastRecoveryReason=$lastRecoveryReason; sawBusy=$sawBusy; finalBusy=$false; deadlineExceeded=$false }
            }
        } elseif ($finalBusy -or $finalThinking) {
            $notBusyNoOutputSlices = 0
        }
    }

    return [pscustomobject]@{
        answerFormat = $AnswerFormat
        ok = $false
        timeout = $true
        reason = 'deadline-exceeded'
        text = $lastCandidate
        meta = $lastMeta
        mainTail = $lastMainTail
        elapsedMs = [int]((Get-Date) - $startedAt).TotalMilliseconds
        sliceCount = $sliceCount
        reacquireCount = $reacquireCount
        lastRecoveryReason = $lastRecoveryReason
        sawBusy = $sawBusy
        deadlineExceeded = $true
    }
}

function Get-YakuFirstJsonObjectText {
    param([AllowNull()][string]$Text)
    $text = [string]$Text
    if ([string]::IsNullOrWhiteSpace($text)) { return '' }
    for ($start = 0; $start -lt $text.Length; $start++) {
        if ($text[$start] -ne '{') { continue }
        $depth = 0
        $inString = $false
        $escape = $false
        for ($i = $start; $i -lt $text.Length; $i++) {
            $ch = $text[$i]
            if ($inString) {
                if ($escape) { $escape = $false }
                elseif ($ch -eq '\') { $escape = $true }
                elseif ($ch -eq '"') { $inString = $false }
            } else {
                if ($ch -eq '"') { $inString = $true }
                elseif ($ch -eq '{') { $depth++ }
                elseif ($ch -eq '}') {
                    $depth--
                    if ($depth -eq 0) {
                        $candidate = $text.Substring($start, $i - $start + 1).Trim()
                        $candidate = $candidate.Replace('full\_text','full_text').Replace('full\_notes','full_notes').Replace('brief\_text','brief_text').Replace('brief\_notes','brief_notes').Replace('japanese\_text','japanese_text').Replace('japanese\_notes','japanese_notes')
                        if ($candidate -match '"(full_text|brief_text|japanese_text|FULL_TEXT|JAPANESE_TEXT)"\s*:') {
                            try { $null = $candidate | ConvertFrom-Json; return $candidate } catch {}
                        }
                        break
                    }
                }
            }
        }
    }
    return ''
}

function Clean-YakuCopilotAnswer {
    param([AllowNull()][string]$Text, [AllowNull()][string]$RequestId, [switch]$PreserveEndMarker)
    $text = [string]$Text
    $firstJson = Get-YakuFirstJsonObjectText -Text $text
    if (![string]::IsNullOrWhiteSpace($firstJson)) { return $firstJson }
    try {
        if (Get-Command Remove-YakuMarkdownEscapes -ErrorAction SilentlyContinue) {
            $text = Remove-YakuMarkdownEscapes -Text $text
        }
    } catch {}
    if ($RequestId -and -not $PreserveEndMarker) {
        $escaped = [regex]::Escape($RequestId)
        $text = [regex]::Replace($text, "(?im)^\s*Request\s*ID\s*:\s*$escaped\s*$", '')
        $text = $text.Replace($RequestId, '')
    }
    $text = [regex]::Replace($text, '(?im)^\s*Do not include the request ID in your answer\.?\s*$', '')
    if (-not $PreserveEndMarker) {
        $text = [regex]::Replace($text, '(?im)^\s*YAKULINGO\\?_(?:END|DONE)\s*$', '')
        $text = [regex]::Replace($text, 'YAKULINGO\\?_(?:END|DONE)', '')
    }
    $noise = @(
        'Copilot uses AI. Check for mistakes.',
        'AI によって生成されたコンテンツは誤りを含む可能性があります。',
        'AI-generated content may be incorrect.'
    )
    foreach ($n in $noise) { $text = $text.Replace($n, '') }
    return $text.Trim()
}



function Get-YakuNumberedMainTailSalvageText {
    param([AllowNull()][string]$Tail, [AllowNull()][string]$RequestId)
    $tail = [string]$Tail
    if ([string]::IsNullOrWhiteSpace($tail)) { return '' }
    try {
        if (Get-Command Remove-YakuMarkdownEscapes -ErrorAction SilentlyContinue) {
            $tail = Remove-YakuMarkdownEscapes -Text $tail
        }
    } catch {}
    $tail = $tail.Replace("`r`n", "`n").Replace("`r", "`n")
    foreach ($marker in @('SOURCE_END','===END_INPUT_TEXT===','SOURCE_ITEMS_END')) {
        $idx = $tail.LastIndexOf($marker, [System.StringComparison]::Ordinal)
        if ($idx -ge 0) { $tail = $tail.Substring($idx + $marker.Length) }
    }

    $candidate = ''
    $endPattern = if ([string]::IsNullOrWhiteSpace($RequestId)) {
        'YAKULINGO\\?_(?:END|DONE)\b'
    } else {
        [regex]::Escape('YAKULINGO_END:' + $RequestId)
    }
    $id1 = $tail.LastIndexOf('[[ID:1]]', [System.StringComparison]::OrdinalIgnoreCase)
    if ($id1 -ge 0) {
        $afterId1 = $tail.Substring($id1)
        $endMatches = [regex]::Matches($afterId1, $endPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($endMatches.Count -gt 0) {
            $lastEnd = $endMatches[$endMatches.Count - 1]
            $candidate = $afterId1.Substring(0, $lastEnd.Index + $lastEnd.Length).Trim()
        }
    }

    if ([string]::IsNullOrWhiteSpace($candidate)) {
        $fallback = [regex]::Match($tail, ('(?is)\[\[ID:\d+\]\].*?' + $endPattern))
        if ($fallback.Success) { $candidate = $fallback.Value.Trim() }
    }

    if ([string]::IsNullOrWhiteSpace($candidate)) { return '' }
    if ($candidate -match '(?i)<\s*translation\s+for\s+item') { return '' }
    return $candidate
}

function Save-YakuCopilotWaitMainTailDiagnostic {
    param(
        [AllowNull()][string]$MainTail,
        [AllowNull()][string]$Reason,
        [AllowNull()][string]$AnswerFormat
    )
    if (-not (Test-YakuFullTextDiagnosticsEnabled)) { return '' }
    try {
        if ([string]::IsNullOrWhiteSpace($MainTail)) { return '' }
        $dir = Get-YakuSubDir 'logs'
        $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss-fff')
        $path = Join-Path $dir "copilot-wait-diagnostic-$stamp-mainTail.txt"
        $header = "reason=$Reason`nanswerFormat=$AnswerFormat`nlength=$($MainTail.Length)`n--- mainTail ---`n"
        if (Save-YakuDiagnosticTextFile -Path $path -Text ($header + [string]$MainTail)) {
            Write-YakuLog "Copilot wait mainTail diagnostic saved: $path reason=$Reason answerFormat=$AnswerFormat length=$($MainTail.Length)" 'WARN'
            return $path
        }
    } catch {
        try { Write-YakuLog "Failed to save Copilot wait mainTail diagnostic: $($_.Exception.Message)" 'WARN' } catch {}
    }
    return ''
}

function ConvertTo-YakuMockMarkdownEscapedResponse {
    param([AllowNull()][string]$Text)
    if ($env:YAKULINGO_MOCK_ESCAPE -ne '1') { return [string]$Text }
    $escaped = [string]$Text
    $escaped = $escaped.Replace('\', '\\')
    $escaped = $escaped.Replace('[', '\[').Replace(']', '\]')
    $escaped = $escaped.Replace('_', '\_')
    return $escaped
}

function Invoke-YakuMockCopilotPrompt {
    param([Parameter(Mandatory=$true)][string]$Prompt)
    $contractMatch = [regex]::Match($Prompt, 'YAKULINGO_END:([a-fA-F0-9]{32})')
    $endMarker = if ($contractMatch.Success) { 'YAKULINGO_END:' + $contractMatch.Groups[1].Value } else { 'YAKULINGO_END' }
    if ($contractMatch.Success -and $Prompt -match 'Reply in this exact plain-text contract' -and $Prompt -match 'FULL_TEXT:' -and $Prompt -match 'BRIEF_TEXT:') {
        return "FULL_TEXT:`nYAKULINGO_OK`nBRIEF_TEXT:`nYAKULINGO_OK`n$endMarker"
    }
    if ($Prompt -match '===INPUT_TEXT(?::[a-fA-F0-9]{32})?===|SOURCE_ITEMS_BEGIN') {
        $m = [regex]::Match($Prompt, '(?ms)^===INPUT_TEXT(?<scope>:[a-fA-F0-9]{32}|)===\r?\n(.*?)\r?\n===END_INPUT_TEXT\k<scope>===\s*$')
        if (!$m.Success) { $m = [regex]::Match($Prompt, '(?s)SOURCE_ITEMS_BEGIN\s*(.*?)\s*SOURCE_ITEMS_END') }
        $section = if ($m.Success) { [string]$m.Groups[1].Value } else { [string]$Prompt }
        $items = New-Object System.Collections.Generic.List[object]
        $currentId = $null
        $currentNumber = $null
        $buf = New-Object System.Collections.Generic.List[string]
        foreach ($line in ($section.Replace("`r`n", "`n").Replace("`r", "`n") -split "`n", -1)) {
            $mi = [regex]::Match([string]$line, '^\s*(\[\[ID:(\d+)\]\]\s*)?(\d+)\.\s*(.*)$')
            if ($mi.Success) {
                if ($null -ne $currentNumber) {
                    $idValue = if ($null -ne $currentId) { [int]$currentId } else { [int]$currentNumber }
                    $items.Add([pscustomobject]@{ Id=$idValue; HasId=($null -ne $currentId); Number=[int]$currentNumber; Text=(($buf.ToArray()) -join "`n").Trim() }) | Out-Null
                }
                $currentId = if ($mi.Groups[2].Success -and -not [string]::IsNullOrWhiteSpace($mi.Groups[2].Value)) { [int]$mi.Groups[2].Value } else { $null }
                $currentNumber = [int]$mi.Groups[3].Value
                $buf = New-Object System.Collections.Generic.List[string]
                $buf.Add([string]$mi.Groups[4].Value) | Out-Null
            } elseif ($null -ne $currentNumber -and ([string]$line).StartsWith('    ')) {
                $buf.Add(([string]$line).Substring(4)) | Out-Null
            }
        }
        if ($null -ne $currentNumber) {
            $idValue = if ($null -ne $currentId) { [int]$currentId } else { [int]$currentNumber }
            $items.Add([pscustomobject]@{ Id=$idValue; HasId=($null -ne $currentId); Number=[int]$currentNumber; Text=(($buf.ToArray()) -join "`n").Trim() }) | Out-Null
        }
        $toEn = ($Prompt -match 'Japanese to concise natural business English|Japanese to English|from Japanese to English')
        $prefix = if ($toEn) { '[EN] ' } else { '[JP] ' }
        $out = New-Object System.Collections.Generic.List[string]
        foreach ($item in @($items.ToArray())) {
            $translated = if ($toEn) { $prefix + 'Mock translation ' + [string]$item.Number } else { $prefix + [string]$item.Text }
            $parts = $translated.Replace("`r`n", "`n").Replace("`r", "`n") -split "`n", -1
            $idPrefix = if ($item.HasId) { "[[ID:$($item.Id)]] " } else { '' }
            $out.Add("$idPrefix$($item.Number). $($parts[0])") | Out-Null
            if ($parts.Count -gt 1) {
                for ($i = 1; $i -lt $parts.Count; $i++) { $out.Add('    ' + [string]$parts[$i]) | Out-Null }
            }
        }
        $out.Add($endMarker) | Out-Null
        return (ConvertTo-YakuMockMarkdownEscapedResponse -Text (($out.ToArray()) -join "`n"))
    }
    if ($Prompt -match '\[\[ID:') {
        $items = New-Object System.Collections.Generic.List[object]
        $currentId = $null
        $currentNumber = $null
        $buf = New-Object System.Collections.Generic.List[string]
        foreach ($line in ($Prompt.Replace("`r`n", "`n").Replace("`r", "`n") -split "`n", -1)) {
            $m = [regex]::Match([string]$line, '^\s*\[\[ID:(\d+)\]\]\s*(\d+)\.\s*(.*)$')
            if ($m.Success) {
                if ($null -ne $currentId) { $items.Add([pscustomobject]@{ Id=[int]$currentId; Number=[int]$currentNumber; Text=(($buf.ToArray()) -join "`n").Trim() }) | Out-Null }
                $currentId = [int]$m.Groups[1].Value
                $currentNumber = [int]$m.Groups[2].Value
                $buf = New-Object System.Collections.Generic.List[string]
                $buf.Add([string]$m.Groups[3].Value) | Out-Null
            } elseif ($null -ne $currentId -and ([string]$line).StartsWith('    ')) {
                $buf.Add(([string]$line).Substring(4)) | Out-Null
            }
        }
        if ($null -ne $currentId) { $items.Add([pscustomobject]@{ Id=[int]$currentId; Number=[int]$currentNumber; Text=(($buf.ToArray()) -join "`n").Trim() }) | Out-Null }
        $prefix = if ($Prompt -match 'Japanese to concise natural business English|Japanese to English') { '[EN] ' } else { '[JP] ' }
        $out = New-Object System.Collections.Generic.List[string]
        foreach ($item in @($items.ToArray())) {
            $translated = if ($prefix -eq '[EN] ') { $prefix + 'Mock translation ' + [string]$item.Number } else { $prefix + [string]$item.Text }
            $parts = $translated.Replace("`r`n", "`n").Replace("`r", "`n") -split "`n", -1
            $out.Add("[[ID:$($item.Id)]] $($item.Number). $($parts[0])") | Out-Null
            if ($parts.Count -gt 1) {
                for ($i = 1; $i -lt $parts.Count; $i++) { $out.Add('    ' + [string]$parts[$i]) | Out-Null }
            }
        }
        $out.Add($endMarker) | Out-Null
        return (ConvertTo-YakuMockMarkdownEscapedResponse -Text (($out.ToArray()) -join "`n"))
    }
    # テキスト翻訳のプロンプト。原文を返し、伏せ字（数値マスク）もそのまま戻す。
    $sourceMatch = [regex]::Match($Prompt, '(?s)SOURCE_BEGIN:[a-fA-F0-9]{32}\r?\n(.*?)\r?\nSOURCE_END:[a-fA-F0-9]{32}')
    if ($sourceMatch.Success) {
        $source = ([string]$sourceMatch.Groups[1].Value).Replace("`r`n", "`n").Replace("`r", "`n")
        if ($Prompt -match '(?m)^FULL_TEXT:\s*$' -and $Prompt -match '(?m)^BRIEF_TEXT:\s*$') {
            return (ConvertTo-YakuMockMarkdownEscapedResponse -Text ("FULL_TEXT:`n[EN] " + $source + "`nBRIEF_TEXT:`n[EN] " + $source + "`n" + $endMarker))
        }
        if ($Prompt -match '(?m)^JAPANESE_TEXT:\s*$') {
            return (ConvertTo-YakuMockMarkdownEscapedResponse -Text ("JAPANESE_TEXT:`n[JP] " + $source + "`n" + $endMarker))
        }
    }
    if ($Prompt -match 'Task:\s*Japanese to English') {
        return (ConvertTo-YakuMockMarkdownEscapedResponse -Text ("FULL_TEXT:`nHello.`nBRIEF_TEXT:`nHello.`n" + $endMarker))
    }
    if ($Prompt -match 'Task:\s*Non-Japanese to Japanese') {
        return (ConvertTo-YakuMockMarkdownEscapedResponse -Text ("JAPANESE_TEXT:`nこれはモック翻訳です。`n" + $endMarker))
    }
    return (ConvertTo-YakuMockMarkdownEscapedResponse -Text ("JAPANESE_TEXT:`nこれはモック応答です。`n" + $endMarker))
}
function Test-YakuCdpContextDestroyedMessage {
    param([AllowNull()][string]$Message)
    $msg = [string]$Message
    if ([string]::IsNullOrWhiteSpace($msg)) { return $false }
    return ($msg -match 'Execution context was destroyed' -or $msg -match '\-32000')
}

function Invoke-YakuCopilotFreshChat {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string]$Url,
        [switch]$ClickOnly,
        [switch]$SuppressContextDestroyedWarn
    )
    $safeUrlJson = $Url | ConvertTo-Json -Compress
    $clickOnlyJson = if ($ClickOnly) { 'true' } else { 'false' }
    $body = @'
const baseUrl = __BASE_URL__;
const clickOnly = __CLICK_ONLY__;
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const FRESH_MAIN_TEXT_MAX = 4000;
const mainTextLength = () => (((document.querySelector('main')||document.body)?.innerText || '').length);
const isConversationUrl = (u) => /\/(?:chat\/)?conversation\//i.test(String(u || ''));
const isHomeRoute = (u) => {
  try {
    const p = new URL(String(u || location.href)).pathname;
    return /^\/home\/?$/i.test(p);
  } catch (e) {
    return false;
  }
};
const isFreshState = (s, mainLen) => {
  if (!s || !s.inputReady || (s.inputTextLength|0) !== 0 || (s.responseCount|0) !== 0 || s.generating) return false;
  if (s.tempChatOn) return false;
  if ((s.userMessageCount|0) > 0) return false;
  const curUrl = s.url || location.href || '';
  if (isConversationUrl(curUrl)) return false;
  // 空の /home ルートのみ、おすすめカード等で本文が 4000 字を超えても fresh と認める。
  // 旧 /chat ルートは従来どおり 4000 字上限の安全網を維持する。
  return isHomeRoute(curUrl) || mainLen <= FRESH_MAIN_TEXT_MAX;
};
const visible = (el) => {
  if (!el) return false;
  const r = el.getBoundingClientRect();
  const cs = getComputedStyle(el);
  return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none';
};
const waitFreshState = async (maxMs) => {
  const t0 = Date.now();
  let lastState = null;
  while (Date.now() - t0 < maxMs) {
    try {
      const s = YakuCopilotDom.state();
      lastState = s;
      const mainLength = mainTextLength();
      // An empty composer shows the voice-chat button in the send-button
      // position. Require the verified send button only after filling text.
      if (isFreshState(s, mainLength)) {
        return { ok:true, waitedMs: Date.now() - t0, state: s, mainTextLength: mainLength };
      }
    } catch (e) {}
    await sleep(150);
  }
  return { ok:false, waitedMs: Date.now() - t0, state: lastState };
};
const clickNewChat = async () => {
  const okRx = /^(新しいチャット|新規チャット|新規|New chat|New conversation)$/i;
  const startRx = /^(新しいチャット|新規チャット|New chat)(?:\s|$|[（(])/i;
  const badRx = /一時|temporary|temp\b|incognito|プライベート|private|ボイス|voice|音声|マイク|履歴|history|最近|recent|設定|settings|共有|share|エクスポート|export|ピン|pin|削除|delete|その他|more|検索|search|ライブラリ|library|フィードバック|feedback/i;
  const clean = (v) => String(v || '').replace(/\s+/g, ' ').trim();
  const nodes = YakuCopilotDom.roots().flatMap(r => {
    try { return Array.from(r.querySelectorAll('a,button,[role="button"],[role="link"],[role="menuitem"]')); }
    catch (e) { return []; }
  });
  const seen = new Set();
  const scored = [];
  for (const el of nodes) {
    if (seen.has(el)) continue;
    seen.add(el);
    if (!visible(el)) continue;
    if (el.disabled || el.getAttribute('aria-disabled') === 'true') continue;
    if (el.hasAttribute('aria-pressed') || el.hasAttribute('aria-checked') || el.hasAttribute('aria-haspopup')) continue;
    if (/^(switch|checkbox|menuitemcheckbox)$/i.test(el.getAttribute('role') || '')) continue;
    try { if (el.closest('[role="tree"],[role="treeitem"],[role="listitem"],[role="option"]')) continue; } catch (e) {}
    const href = (el.tagName || '').toLowerCase() === 'a' ? (el.getAttribute('href') || '') : '';
    if (href) {
      let path = href;
      try { path = new URL(href, location.href).pathname; } catch (e) {}
      if (/\/conversation\/|\/chat\/[^/?#]+/i.test(path)) continue;
    }
    const aria = clean(el.getAttribute('aria-label'));
    const txt = clean(el.innerText || el.textContent);
    const title = clean(el.getAttribute('title'));
    const label = aria || txt;
    if (!label) continue;
    if ([aria, txt, title].some(s => s && badRx.test(s))) continue;
    const labels = [aria, txt].filter(Boolean);
    const exact = labels.some(s => okRx.test(s));
    const starts = labels.some(s => startRx.test(s));
    if (!exact && !starts) continue;
    let score = exact ? 1000 : 400;
    let primary = false;
    try { primary = el.matches('a[aria-label="新しいチャット"],a[aria-label="新規"],a[aria-label="New chat"],a.fai-CopilotNavItem[href="/chat"],a.fai-CopilotNavItem[href="/home"]'); } catch (e) {}
    if (primary) score += 600;
    scored.push({ el, label, score, primary, rect: el.getBoundingClientRect() });
  }
  scored.sort((a,b) => b.score - a.score);
  const hit = scored[0];
  if (!hit) return { clicked:false, reason:'new_chat_button_not_found' };
  try { hit.el.scrollIntoView({ block:'center', inline:'nearest', behavior:'instant' }); } catch(e) {}
  await sleep(100);
  // トグル誤爆や二重遷移を防ぐため click() の 1 回のみ発火する
  try { hit.el.click(); } catch(e) { return { clicked:false, reason:'new_chat_click_failed', message:e.message, label:hit.label }; }
  const waitAfterClick = await waitFreshState(clickOnly ? 1000 : 2500);
  return { clicked:true, label:hit.label, selectorSource:hit.primary ? 'primary' : 'fallback', waitedMs: waitAfterClick.waitedMs, waitAfterClick };
};
const before = { url: location.href, title: document.title, mainTextLength: mainTextLength() };
let initialState = null;
try { initialState = YakuCopilotDom.state(); } catch (e) {}
if (initialState) {
  before.inputReady = !!initialState.inputReady;
  before.inputTextLength = initialState.inputTextLength|0;
  before.responseCount = initialState.responseCount|0;
  before.userMessageCount = initialState.userMessageCount|0;
  before.generating = !!initialState.generating;
  before.tempChatOn = !!initialState.tempChatOn;
}
if (isFreshState(initialState, before.mainTextLength)) {
  return { ok:true, reason:'already-fresh-verified', before, after:initialState, navigated:false, alreadyFresh:true,
           clickResult:{ clicked:false, reason:'already-fresh' }, finalWait:{ ok:true, waitedMs:0, state:initialState } };
}
let navigated = false;
let navigateWait = null;
let tempChatOffResult = null;
if (initialState && initialState.tempChatOn) {
  tempChatOffResult = await YakuCopilotDom.disableTempChat();
  const afterTempOff = await waitFreshState(1500);
  if (afterTempOff.ok) {
    return { ok:true, reason:'fresh-state-confirmed', before, after:afterTempOff.state, navigated:false, alreadyFresh:false,
             tempChatOffResult, clickResult:{ clicked:false, reason:'temp-chat-disabled' }, finalWait:afterTempOff };
  }
  if (!clickOnly) {
    try { location.href = baseUrl; navigated = true; } catch (e) {}
    navigateWait = await waitFreshState(4000);
  }
}
if (!navigated && !clickOnly && isConversationUrl(location.href)) {
  try { location.href = baseUrl; navigated = true; } catch(e) {}
  navigateWait = await waitFreshState(4000);
}
let clickResult = { clicked:false, reason:'skipped-after-navigate' };
if (!(navigateWait && navigateWait.ok)) {
  clickResult = await clickNewChat();
}
let finalWait = null;
if (clickResult.clicked) {
  finalWait = await waitFreshState(1000);
} else if (!navigated) {
  await sleep(300);
}
let domState = null;
try { domState = YakuCopilotDom.state(); } catch(e) {}
const input = document.querySelector('#m365-chat-editor-target-element,[role="textbox"][contenteditable],textarea');
const fallbackLength = input ? ((input.innerText || input.textContent || input.value || '').replace(/[\u200B-\u200D\u2060\uFEFF]/g, '').replace(/\u00A0/g, ' ').trim().length) : -1;
const afterInputLength = domState ? (domState.inputTextLength|0) : fallbackLength;
const after = {
  url: location.href,
  title: document.title,
  inputReady: domState ? !!domState.inputReady : !!input,
  inputTextLength: afterInputLength,
  inputLength: afterInputLength,
  responseCount: domState ? (domState.responseCount|0) : null,
  userMessageCount: domState ? (domState.userMessageCount|0) : 0,
  generating: domState ? !!domState.generating : false,
  tempChatOn: domState ? !!domState.tempChatOn : false,
  mainTextLength: mainTextLength()
};
const freshVerified = isFreshState(after, after.mainTextLength);
return { ok:freshVerified, reason:freshVerified ? 'fresh-state-confirmed' : 'fresh-state-not-confirmed', before, after, navigated, navigateWait, finalWait, clickResult, tempChatOffResult };
'@
    $body = $body.Replace('__BASE_URL__', $safeUrlJson).Replace('__CLICK_ONLY__', $clickOnlyJson)
    try {
        $result = Invoke-YakuCdpEval -Page $Page -Expression (New-YakuCopilotDomExpression -Body $body) -TimeoutSeconds 15
        Write-YakuLog "Copilot fresh chat result: $(ConvertTo-YakuCompactJson $result)" 'INFO'
        Write-YakuLog "Copilot fresh chat diagnostic: $(Get-YakuCopilotFreshChatSummary -Result $result)" 'INFO'
        try {
            $clickResult = Get-YakuObjectPropertyValue -Object $result -Name 'clickResult' -Default $null
            if ($clickResult -and (Get-YakuObjectPropertyValue -Object $clickResult -Name 'selectorSource' -Default '') -eq 'fallback') {
                Write-YakuLog 'Copilot UI layout changed: fallback selector used for newChat' 'WARN'
            }
        } catch {}
        return $result
    } catch {
        $err = [string]$_.Exception.Message
        $contextDestroyed = Test-YakuCdpContextDestroyedMessage -Message $err
        if ($SuppressContextDestroyedWarn -and $contextDestroyed) {
            Write-YakuLog "Copilot fresh chat context destroyed; retryable: $err" 'DEBUG'
        } else {
            Write-YakuLog "Copilot fresh chat preparation failed: $err" 'WARN'
        }
        return [pscustomobject]@{ ok=$false; error=$err; contextDestroyed=$contextDestroyed }
    }
}

# 'GPT:latest'（別名 'GPT最新'）は、GPTサブメニュー内でバージョン番号が最大のモデル
# （クイック応答系は除外、同一バージョンなら Think Deeper 系を優先）を選ぶ特殊指定。
$script:YakuCopilotResolvedLatestModel = ''

function Test-YakuCopilotLatestModelToken {
    param([AllowNull()][string]$Value)
    return (([string]$Value).Trim() -match '^(?i)gpt\s*[:：]\s*latest$|^(?i)gpt\s*最新$')
}

function Test-YakuCopilotModelLabelMatch {
    param([AllowNull()][string]$Label, [AllowNull()][string[]]$ModelPriority)
    $shown = ([string]$Label -replace '\s+', ' ').Trim() -replace '[…‥]|\.{3}$', ''
    if ([string]::IsNullOrWhiteSpace($shown)) { return $false }
    foreach ($candidate in @($ModelPriority)) {
        # 最新指定はメニューで解決済みのモデル名でのみ照合する（未解決なら一致扱いしない）
        if (Test-YakuCopilotLatestModelToken -Value $candidate) { $candidate = [string]$script:YakuCopilotResolvedLatestModel }
        $wanted = ([string]$candidate -replace '\s+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($wanted)) { continue }
        if ($shown.Equals($wanted, [System.StringComparison]::OrdinalIgnoreCase) -or
            $shown.IndexOf($wanted, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 -or
            ($shown.Length -ge 6 -and $wanted.IndexOf($shown, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)) { return $true }
    }
    return $false
}

function Set-YakuCopilotModel {
    param(
        [Parameter(Mandatory=$true)]$Page,
        [Parameter(Mandatory=$true)][string[]]$ModelPriority
    )
    $ModelPriority = @($ModelPriority | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($ModelPriority.Count -eq 0) {
        return [pscustomobject]@{ ok=$true; changed=$false; reason='model_not_configured' }
    }
    if ($ModelPriority.Count -eq 1) { $modelsJson = '[' + ($ModelPriority[0] | ConvertTo-Json -Compress) + ']' }
    else { $modelsJson = ConvertTo-Json -InputObject @($ModelPriority) -Compress }
    $body = @'
const candidates = __MODEL_NAMES__;
const operationDeadline = Date.now() + 15000;
const ensureBudget = () => { if (Date.now() > operationDeadline) throw new Error('MODEL_SELECTION_DEADLINE'); };
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
const norm = (s) => (s || '').replace(/\s+/g, ' ').trim();
const visible = (el) => {
  if (!el) return false;
  const r = el.getBoundingClientRect();
  const cs = getComputedStyle(el);
  return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none';
};
const fireClick = (el) => {
  try {
    el.dispatchEvent(new PointerEvent('pointerdown', { bubbles:true, cancelable:true, pointerType:'mouse' }));
    el.dispatchEvent(new MouseEvent('mousedown', { bubbles:true, cancelable:true, view:window }));
    el.dispatchEvent(new MouseEvent('mouseup', { bubbles:true, cancelable:true, view:window }));
    el.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, cancelable:true, pointerType:'mouse' }));
    el.dispatchEvent(new MouseEvent('click', { bubbles:true, cancelable:true, view:window }));
    try { el.click(); } catch (e) {}
    return true;
  } catch (e) { return false; }
};
const fireMenuClick = async (el) => {
  try {
    const r = el.getBoundingClientRect();
    const cx = r.x + r.width / 2, cy = r.y + r.height / 2;
    const base = { bubbles:true, cancelable:true, view:window, clientX:cx, clientY:cy };
    el.dispatchEvent(new PointerEvent('pointerover', { ...base, pointerType:'mouse' }));
    el.dispatchEvent(new MouseEvent('mouseover', base));
    el.dispatchEvent(new PointerEvent('pointermove', { ...base, pointerType:'mouse' }));
    el.dispatchEvent(new MouseEvent('mousemove', base));
    try { el.focus(); } catch (e) {}
    await sleep(60);
    el.dispatchEvent(new PointerEvent('pointerdown', { ...base, pointerType:'mouse', button:0 }));
    el.dispatchEvent(new MouseEvent('mousedown', { ...base, button:0 }));
    el.dispatchEvent(new PointerEvent('pointerup', { ...base, pointerType:'mouse', button:0 }));
    el.dispatchEvent(new MouseEvent('mouseup', { ...base, button:0 }));
    el.dispatchEvent(new MouseEvent('click', { ...base, button:0 }));
    try { el.click(); } catch (e) {}
    return true;
  } catch (e) { return false; }
};
const fireEnter = (el) => {
  try {
    el.focus();
    const opts = { key:'Enter', code:'Enter', keyCode:13, which:13, bubbles:true, cancelable:true };
    el.dispatchEvent(new KeyboardEvent('keydown', opts));
    el.dispatchEvent(new KeyboardEvent('keyup', opts));
    return true;
  } catch (e) { return false; }
};
const pressEscape = () => {
  try {
    const opts = { key:'Escape', code:'Escape', keyCode:27, which:27, bubbles:true, cancelable:true };
    const target = document.activeElement || document.body;
    target.dispatchEvent(new KeyboardEvent('keydown', opts));
    target.dispatchEvent(new KeyboardEvent('keyup', opts));
  } catch (e) {}
};
const findSwitcher = () => {
  let el = document.getElementById('gptModeSwitcher');
  if (el && visible(el)) return el;
  el = document.querySelector('button[aria-label="モデル セレクター"]');
  if (el && visible(el)) return el;
  const cands = Array.from(document.querySelectorAll('button[aria-haspopup="menu"]'));
  for (const c of cands) {
    const label = norm(c.getAttribute('aria-label') || '');
    if (visible(c) && (/モデル/.test(label) || /model/i.test(label))) return c;
  }
  return null;
};
const primaryLabel = (el) => {
  const p = el.querySelector('.fai-CapabilityPickerMenuItem__primaryContentWrapper');
  if (p) return norm(p.innerText);
  const c = el.querySelector('.fui-MenuItem__content > span:first-child');
  if (c) return norm(c.innerText);
  return norm((el.innerText || '').split('\n')[0]);
};
const subTextOf = (el) => {
  const s = el.querySelector('.fai-CapabilityPickerMenuItem__subText');
  return s ? norm(s.innerText) : '';
};
const eq = (a, b) => a.toLowerCase() === b.toLowerCase();
const has = (a, b) => a.toLowerCase().indexOf(b.toLowerCase()) !== -1;
const stripTail = (s) => norm((s || '').replace(/[…‥]|\.{3}$/g, ''));
const isLatest = (c) => /^gpt\s*[:：]\s*latest$|^gpt\s*最新$/i.test(norm(c));
const verOf = (s) => { const m = /(\d+(?:\.\d+)*)/.exec(s || ''); return m ? m[1].split('.').map(Number) : null; };
const cmpVer = (a, b) => { for (let i = 0; i < Math.max(a.length, b.length); i++) { const d = (a[i] || 0) - (b[i] || 0); if (d) return d; } return 0; };
const isQuick = (s) => /クイック|quick/i.test(s || '');
const deepScore = (s) => /think\s*deeper/i.test(s || '') ? 1 : 0;
const pickLatest = (xs) => {
  let best = null;
  for (const x of xs) {
    if (isQuick(x.label)) continue;
    const v = verOf(x.label);
    if (!v) continue;
    const c = best ? cmpVer(v, best.v) : 1;
    if (c > 0 || (c === 0 && deepScore(x.label) > deepScore(best.x.label))) best = { x, v };
  }
  return best ? best.x : null;
};
const matchesModel = (shown, cand, picked) => {
  const a = stripTail(shown);
  if (!a) return false;
  if (eq(a, cand) || has(a, cand)) return true;
  if (picked && (eq(a, picked) || has(a, picked))) return true;
  if (a.length >= 6 && (has(cand, a) || (picked && has(picked, a)))) return true;
  return false;
};
const itemSelector = '[role="menuitem"],[role="menuitemradio"],[role="menuitemcheckbox"],[role="option"]';
const menuRoot = () => document.querySelector('.fui-MenuPopover') || document.querySelector('[data-portal-node] [role="menu"]');
const collectItems = () => {
  const root = menuRoot();
  if (!root) return [];
  return Array.from(root.querySelectorAll(itemSelector)).filter(visible);
};
const collectItemsAll = () => {
  const roots = Array.from(document.querySelectorAll('.fui-MenuPopover, [data-portal-node] [role="menu"]')).filter(visible);
  return Array.from(new Set(roots.flatMap(root => Array.from(root.querySelectorAll(itemSelector)).filter(visible))));
};
const labelItems = (xs) => xs.map(el => ({ el, label:primaryLabel(el), submenu:el.getAttribute('aria-haspopup') === 'menu', testId:el.getAttribute('data-test-id') || '' })).filter(x => x.label);
const menuDiagnostics = (xs) => xs.slice(0, 16).map(x => ({ label:x.label, testId:x.testId, submenu:x.submenu, checked:x.el.getAttribute('aria-checked') === 'true', raw:norm(x.el.innerText).slice(0, 60) }));
const isGptTrigger = (x) => /^gptSubMenuModelTrigger/i.test(x.testId) || (x.submenu && /^gpt/i.test(x.label)) || (x.submenu && has(subTextOf(x.el), 'OpenAI'));
const findHit = (xs, cand) => {
  let hit = xs.find(x => eq(x.label, cand)) || xs.find(x => has(x.label, cand));
  if (!hit && /^gpt/i.test(cand)) hit = xs.find(isGptTrigger);
  return hit;
};
let btn = findSwitcher();
let switcherWaitedMs = 0;
if (!btn) {
  for (let i = 0; i < 10 && !btn; i++) {
    await sleep(500);
    switcherWaitedMs += 500;
    btn = findSwitcher();
  }
}
if (!btn) return { ok:true, changed:false, reason:'switcher_not_found', switcherWaitedMs };
const current = norm(btn.innerText);
if (candidates.length && !isLatest(candidates[0]) && matchesModel(current, candidates[0], '')) {
  return { ok:true, changed:false, reason:'already_selected', current, picked:candidates[0], priorityIndex:0 };
}
fireClick(btn);
let items = [];
for (let i = 0; i < 20; i++) {
  items = collectItems();
  if (items.length > 0) break;
  await sleep(100);
}
if (items.length > 0) {
  await sleep(150);
  const again = collectItems();
  if (again.length) items = again;
}
if (items.length === 0) {
  pressEscape();
  return { ok:true, changed:false, reason:'menu_not_found', current };
}
let labeled = labelItems(items);
let menuItems = menuDiagnostics(labeled);
const skipped = [];
let observedSubMenuItems = [];
const clickAndConfirm = async (hit, cand) => {
  const beforeItems = new Set(collectItemsAll());
  fireClick(hit.el);
  let picked = hit.label;
  let subMenuItems = [];
  let clickedEl = hit.el;
  let clickMethod = 'pointer';
  if (hit.submenu) {
    let newItems = [];
    for (let i = 0; i < 20; i++) {
      newItems = collectItemsAll().filter(el => !beforeItems.has(el));
      if (newItems.length) break;
      await sleep(100);
    }
    if (newItems.length) {
      const sub = newItems.map(el => ({ el, label: primaryLabel(el) })).filter(x => x.label);
      subMenuItems = sub.map(x => x.label).slice(0, 16);
      const suffix = cand.replace(/^GPT[\s-]*[\d.]*\s*/i, '');
      if (isLatest(cand)) {
        const latestHit = pickLatest(sub);
        if (!latestHit) return { applied:false, reason:'submenu_no_latest', after:'', picked, waitedMs:0, subMenuItems };
        if (latestHit.el.getAttribute('aria-checked') === 'true') {
          pressEscape(); await sleep(150); pressEscape();
          return { applied:true, alreadySelected:true, after:current, picked:latestHit.label, waitedMs:0, subMenuItems, confirmSamples:[], menuStillOpen:false, clickMethod:'none' };
        }
      }
      const subHit = isLatest(cand) ? pickLatest(sub) : sub.find(x => eq(x.label, cand))
        || sub.find(x => has(x.label, cand))
        || sub.find(x => eq(x.label, suffix))
        || sub.find(x => suffix && has(x.label, suffix))
        || sub.find(x => has(cand, x.label) && x.label.length >= 4);
      if (!subHit) return { applied:false, reason:'submenu_no_match', after:'', picked, waitedMs:3000, subMenuItems };
      picked = subHit.label;
      clickedEl = subHit.el;
      await fireMenuClick(clickedEl);
    }
  }
  let after = '';
  const t0 = Date.now();
  const timeoutMs = hit.submenu ? 5000 : 2000;
  const confirmSamples = [];
  let keyboardTried = false;
  let menuStillOpen = false;
  let firstCheck = true;
  while (Date.now() - t0 < timeoutMs) {
    await sleep(firstCheck ? 50 : 100);
    firstCheck = false;
    after = norm((findSwitcher() || { innerText:'' }).innerText);
    const elapsed = Date.now() - t0;
    if (confirmSamples.length < 10) confirmSamples.push({ t:elapsed, text:after });
    if (matchesModel(after, cand, picked)) return { applied:true, after, picked, waitedMs:elapsed, subMenuItems, confirmSamples, menuStillOpen:false, clickMethod };
    menuStillOpen = menuRoot() !== null;
    if (hit.submenu && !matchesModel(after, cand, picked) && menuStillOpen && !keyboardTried && elapsed >= 800) {
      keyboardTried = true;
      clickMethod = 'keyboard';
      fireEnter(clickedEl);
    }
  }
  menuStillOpen = menuRoot() !== null;
  return { applied:false, reason:'confirm_failed', after, picked, waitedMs:Date.now() - t0, subMenuItems, confirmSamples, menuStillOpen, clickMethod };
};
for (let pi = 0; pi < candidates.length; pi++) {
  ensureBudget();
  const cand = candidates[pi];
  const hit = findHit(labeled, cand);
  if (!hit) { skipped.push({ cand, reason:'not_matched' }); continue; }
  if (!hit.submenu && hit.el.getAttribute('aria-checked') === 'true') {
    pressEscape();
    return { ok:true, changed:false, reason:'already_selected', current, picked:hit.label, priorityIndex:pi, menuItems, skipped };
  }
  const r = await clickAndConfirm(hit, cand);
  if (r.subMenuItems && r.subMenuItems.length) observedSubMenuItems = r.subMenuItems;
  if (r.alreadySelected) return { ok:true, changed:false, reason:'already_selected', current, picked:r.picked, priorityIndex:pi, menuItems, skipped, subMenuItems:observedSubMenuItems };
  if (r.applied) return { ok:true, changed:true, reason:'selected', before:current, after:r.after, picked:r.picked, priorityIndex:pi, waitedMs:r.waitedMs, menuItems, skipped, subMenuItems:observedSubMenuItems, confirmSamples:r.confirmSamples, menuStillOpen:r.menuStillOpen, clickMethod:r.clickMethod };
  pressEscape(); await sleep(150); pressEscape();
  await sleep(700);
  const after2 = norm((findSwitcher() || { innerText:'' }).innerText);
  const lateApplied = matchesModel(after2, cand, r.picked || '');
  if (lateApplied) return { ok:true, changed:true, reason:'selected_late', before:current, after:after2, picked:r.picked, priorityIndex:pi, waitedMs:r.waitedMs + 700, menuItems, skipped, subMenuItems:observedSubMenuItems, confirmSamples:r.confirmSamples, menuStillOpen:r.menuStillOpen, clickMethod:r.clickMethod };
  skipped.push({ cand, reason:r.reason || 'confirm_failed', confirmSamples:r.confirmSamples || [], menuStillOpen:r.menuStillOpen === true, clickMethod:r.clickMethod || 'pointer' });
  const switcher = findSwitcher();
  if (!switcher) break;
  fireClick(switcher); await sleep(300);
  items = collectItems();
  if (!items.length) break;
  labeled = labelItems(items);
  menuItems = menuDiagnostics(labeled);
}
pressEscape(); await sleep(200);
return { ok:true, changed:false, reason:'model_not_in_menu', current, tried:candidates, menuItems, skipped, subMenuItems:observedSubMenuItems };
'@
    $body = $body.Replace('__MODEL_NAMES__', $modelsJson)
    try {
        $result = Invoke-YakuCdpEval -Page $Page -Expression (New-YakuAsyncJsExpression -Body $body) -TimeoutSeconds 22
        Write-YakuLog "Copilot model select result: $(ConvertTo-YakuCompactJson $result)" 'INFO'
        return $result
    } catch {
        Write-YakuLog "Copilot model select failed: $($_.Exception.Message)" 'WARN'
        return [pscustomobject]@{ ok=$false; changed=$false; reason='eval_failed'; error=$_.Exception.Message }
    }
}

function Invoke-YakuCopilotPrompt {
    param(
        [Parameter(Mandatory=$true)][string]$Prompt,
        [Parameter(Mandatory=$true)]$Settings,
        [switch]$SkipFreshChatWait,
        [ValidateSet('labeled','numbered')][string]$AnswerFormat = 'labeled',
        [switch]$PreserveEndMarker,
        [AllowNull()]$Warnings,
        [AllowNull()]$ProgressState
    )
    try { $script:YakuDiagnosticsLevel = Get-YakuDiagnosticsLevel -Settings $Settings } catch { $script:YakuDiagnosticsLevel = 'standard' }
    $script:YakuFullTextDiagnosticsEnabled = ($script:YakuDiagnosticsLevel -eq 'full')
    if ($env:YAKULINGO_MOCK -eq '1') {
        $mock = Invoke-YakuMockCopilotPrompt -Prompt $Prompt
        $script:YakuLastCopilotWaitResult = [pscustomobject]@{ ok=$true; reason='mock'; completedBy='mock'; answerFormat=$AnswerFormat; text=$mock }
        if ($PreserveEndMarker) { return $mock }
        return (Clean-YakuCopilotAnswer -Text $mock -RequestId '')
    }

    $port = Get-YakuCdpPort -Settings $Settings
    $copilotUrl = Get-YakuCopilotUrl -Settings $Settings
    if (-not (Test-YakuCopilotUrl -Url $copilotUrl)) { throw 'COPILOT_URL_REJECTED: 承認済みのMicrosoft 365 Copilot URLを選択してください。' }
    $timeout = [int]([Math]::Max(30, [int]$Settings.request_timeout))
    $promptCharLimit = 0
    try { if ($Settings.copilotPromptCharLimit) { $promptCharLimit = [int]$Settings.copilotPromptCharLimit } } catch {}
    if ($promptCharLimit -gt 0 -and $Prompt.Length -gt $promptCharLimit) {
        throw "PROMPT_TRUNCATED_BY_INPUT_LIMIT: Copilot入力欄でプロンプトが切り詰められる可能性があります（貼付$($Prompt.Length)字→設定上限${promptCharLimit}字）。この環境の入力上限を超えています。M365 Copilotライセンスの有無・入力上限をご確認ください。"
    }
    try {
        if ($Settings -and ($Settings.PSObject.Properties.Name -contains 'copilot_cdp_socket_cache_enabled')) { Set-YakuCdpSocketCacheEnabled -Enabled $Settings.copilot_cdp_socket_cache_enabled }
        else { Set-YakuCdpSocketCacheEnabled -Enabled $true }
    } catch { Set-YakuCdpSocketCacheEnabled -Enabled $true }
    $requestSw = [System.Diagnostics.Stopwatch]::StartNew()
    $requestId = ''
    $requestIdMatch = [regex]::Match($Prompt, 'YAKULINGO_END:([a-fA-F0-9]{32})')
    if ($requestIdMatch.Success) { $requestId = $requestIdMatch.Groups[1].Value.ToLowerInvariant() }
    Write-YakuLog "Copilot request started. requestId=$requestId promptLength=$($Prompt.Length) timeout=$timeout port=$port skipFreshChatWait=$($SkipFreshChatWait.IsPresent) answerFormat=$AnswerFormat preserveEndMarker=$($PreserveEndMarker.IsPresent) cdpSocketCache=$($script:YakuCdpSocketCacheEnabled)" 'INFO'

    $port = Start-YakuCopilotEdge -Port $port -DisplayMode ([string]$Settings.browser_display_mode) -Url $copilotUrl -WindowSize ([string]$Settings.edge_window_size)
    $page = Get-YakuCopilotPage -Port $port -Url $copilotUrl
    if ($script:YakuLastEdgeStarted) {
        try {
            $keepTargetId = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $page -Name 'id' -Default '')
            if (-not [string]::IsNullOrWhiteSpace($keepTargetId)) { Close-YakuSurplusCopilotTargets -Port $port -KeepTargetId $keepTargetId }
        } catch { Write-YakuLog "Request-path surplus Copilot tab cleanup failed. reason=$($_.Exception.Message)" 'WARN' }
        $script:YakuLastEdgeStarted = $false
    }
    $page = Repair-YakuCopilotPageResponsiveness -Page $page -Port $port -Url $copilotUrl
    $null = Assert-YakuCopilotPageTrusted -Page $page -Stage 'page-selection'
    # Do not resize or manipulate the Edge window during translation.

    $readyTimeout = if ($SkipFreshChatWait) { 10 } else { [int]([Math]::Min([Math]::Max(75, $timeout), 180)) }
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $ready = Wait-YakuCopilotInputReadyState -Page $page -TimeoutSeconds $readyTimeout -Label 'Copilot request ready wait' -Port $port -Url $copilotUrl
    $readyPage = Get-YakuObjectPropertyValue -Object $ready -Name 'Page' -Default $null
    if ($readyPage) { $page = $readyPage }
    $phaseSw.Stop(); Write-YakuLog "Copilot phase ready elapsedMs=$($phaseSw.ElapsedMilliseconds)" 'INFO'
    $readyOk = (Get-YakuObjectPropertyValue -Object $ready -Name 'Ok' -Default $false) -eq $true
    $state = if ($readyOk) { ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $ready -Name 'State' -Default $null) -Context 'Invoke-YakuCopilotPrompt:request-ready-state' } else { $null }
    $stateInputReady = ($state -and (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true)

    if ($readyOk -and $stateInputReady -and $script:YakuCopilotNeedsSendRecovery) {
        Write-YakuLog 'Copilot send-not-confirmed recovery started before fresh chat.' 'WARN'
        $state = Clear-YakuCopilotInputVerified -Page $page
        $script:YakuCopilotNeedsSendRecovery = $false
    }

    if ($readyOk -and $stateInputReady) {
        # M365 Copilot keeps prior turns in the same conversation. Reusing a
        # translation-instruction conversation made Copilot continue/revise output.
        # For later batches in the same job, click the New chat button only and
        # use a short readiness wait because the previous response has completed.
        # V51: if fresh chat destroys the current CDP execution context, reacquire
        # the Copilot target before retrying; do not continue on the stale page.
        $freshTimeout = if ($SkipFreshChatWait) { 10 } else { 45 }
        $freshReady = $false
        $freshLast = $null
        $freshLastError = ''
        $freshStateNotConfirmedCount = 0
        for ($freshAttempt = 0; $freshAttempt -le 2; $freshAttempt++) {
            if ($freshAttempt -gt 0) {
                Start-Sleep -Milliseconds 1500
                try {
                    $page = Get-YakuCopilotPage -Port $port -Url $copilotUrl
                } catch {
                    $freshLastError = $_.Exception.Message
                    $freshLast = [pscustomobject]@{ ok=$false; error=$freshLastError; context='Invoke-YakuCopilotPrompt:Get-YakuCopilotPage'; contextDestroyed=$true }
                    continue
                }
            }
            try {
                $freshLast = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCopilotFreshChat -Page $page -Url $copilotUrl -ClickOnly:$SkipFreshChatWait -SuppressContextDestroyedWarn) -Context 'Invoke-YakuCopilotPrompt:fresh-chat'
                Write-YakuLog "Copilot fresh chat attempt. requestId=$requestId attempt=$freshAttempt shortWait=$($SkipFreshChatWait.IsPresent) $(Get-YakuCopilotFreshChatSummary -Result $freshLast)" 'INFO'
                $freshOk = (Get-YakuObjectPropertyValue -Object $freshLast -Name 'ok' -Default $false) -eq $true
                if (-not $freshOk) {
                    $freshReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $freshLast -Name 'reason' -Default '')
                    $freshLastError = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $freshLast -Name 'error' -Default $freshReason)
                    $freshClickObj = Get-YakuObjectPropertyValue -Object $freshLast -Name 'clickResult' -Default $null
                    $freshClickReason = if ($freshClickObj) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $freshClickObj -Name 'reason' -Default '') } else { '' }
                    if ($freshReason -eq 'fresh-state-not-confirmed') {
                        $freshStateNotConfirmedCount++
                        if ($freshClickReason -eq 'new_chat_button_not_found' -or $freshStateNotConfirmedCount -ge 2) {
                            $navRecovery = Reset-YakuCopilotChatByNavigation -Page $page -Url $copilotUrl -Port $port -TimeoutSeconds ([Math]::Max(45, $freshTimeout))
                            $page = Get-YakuObjectPropertyValue -Object $navRecovery -Name 'Page' -Default $page
                            $ready = Get-YakuObjectPropertyValue -Object $navRecovery -Name 'Ready' -Default $ready
                            $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $navRecovery -Name 'State' -Default $null) -Context 'Invoke-YakuCopilotPrompt:navigation-recovery-state'
                            $freshReady = $true
                            break
                        }
                    }
                    continue
                }

                $clickResult = Get-YakuObjectPropertyValue -Object $freshLast -Name 'clickResult' -Default $null
                $freshChangedPage = ((Get-YakuObjectPropertyValue -Object $freshLast -Name 'navigated' -Default $false) -eq $true -or ($clickResult -and (Get-YakuObjectPropertyValue -Object $clickResult -Name 'clicked' -Default $false) -eq $true))
                if ($freshChangedPage) {
                    try { $null = Remove-YakuCdpCachedSocket -WebSocketUrl (Get-YakuCdpWebSocketUrl -Page $page) } catch {}
                    $ready = Wait-YakuCopilotInputReadyState -Page $page -TimeoutSeconds $freshTimeout -Label 'Copilot fresh chat ready wait' -Port $port -Url $copilotUrl
                    $readyPage = Get-YakuObjectPropertyValue -Object $ready -Name 'Page' -Default $null
                    if ($readyPage) { $page = $readyPage }
                    $readyOk = (Get-YakuObjectPropertyValue -Object $ready -Name 'Ok' -Default $false) -eq $true
                    $state = if ($readyOk) { ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $ready -Name 'State' -Default $null) -Context 'Invoke-YakuCopilotPrompt:fresh-ready-state' } else { $null }
                } else {
                    $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $page -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotPrompt:fresh-state'
                    $stateInputReadyNow = (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true
                    $freshStateReason = if ($stateInputReadyNow) { 'fresh-chat-state' } else { 'fresh-chat-input-not-ready' }
                    $ready = [pscustomobject]@{ Ok=$stateInputReadyNow; Reason=$freshStateReason; State=$state; Samples=@() }
                    $readyOk = $stateInputReadyNow
                }

                $state = ConvertTo-YakuCdpResultObject -Value $state -Context 'Invoke-YakuCopilotPrompt:fresh-state-normalized'
                $stateUrl = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'url' -Default '')
                if ([string]::IsNullOrWhiteSpace($stateUrl)) {
                    $after = Get-YakuObjectPropertyValue -Object $freshLast -Name 'after' -Default $null
                    if ($after) { $stateUrl = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $after -Name 'url' -Default '') }
                }
                if ($stateUrl -match '/(?:chat/)?conversation/') {
                    $freshLastError = "fresh chat still on conversation URL: $stateUrl"
                    Write-YakuLog "Copilot fresh chat still on conversation URL after attempt=$freshAttempt url=$stateUrl" 'WARN'
                    continue
                }
                $stateInputReady = ($state -and (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true)
                # NOTE: 空入力時は送信ボタンの位置にボイスチャットボタンが表示されるため、
                # fill前の状態でsendButtonReadyを要求してはならない（V82-V84の教訓）。
                if (Test-YakuCopilotFreshReadyState -ReadyOk $readyOk -State $state) {
                    if ($freshAttempt -gt 0) { Write-YakuLog "Copilot fresh chat retried after context destroyed. attempt=$freshAttempt" 'INFO' }
                    Write-YakuLog "Copilot fresh chat accepted. requestId=$requestId attempt=$freshAttempt state=$(Get-YakuCopilotStateSummary -State $state) evidence=$(Get-YakuCopilotFreshChatSummary -Result $freshLast)" 'INFO'
                    $freshReady = $true
                    break
                }
                $stateComposerReady = if ($state) { Get-YakuObjectPropertyValue -Object $state -Name 'composerReady' -Default $false } else { $false }
                $sendReadyDiagnostic = if ($state) { Get-YakuObjectPropertyValue -Object $state -Name 'sendButtonReady' -Default $false } else { $false }
                $freshLastError = "fresh chat not accepted. readyOk=$readyOk inputReady=$stateInputReady composerReady=$stateComposerReady sendButtonReady=$sendReadyDiagnostic"
            } catch {
                $freshLastError = $_.Exception.Message
                $freshLast = [pscustomobject]@{ ok=$false; error=$freshLastError; context='Invoke-YakuCopilotPrompt:fresh-chat-loop'; contextDestroyed=(Test-YakuCdpContextDestroyedMessage -Message $freshLastError) }
            }
        }
        if (-not $freshReady) {
            Write-YakuLog "Copilot fresh chat request failed after retries. error=$freshLastError result=$(Get-YakuCopilotActionSummary -Result $freshLast)" 'WARN'
            throw "新しいチャットの準備に失敗しました。EdgeのCopilot画面でアンケート等のダイアログを閉じ、「新しいチャット」を開いてから再実行してください。Detail=$freshLastError"
        }
    }

    $readyOk = (Get-YakuObjectPropertyValue -Object $ready -Name 'Ok' -Default $false) -eq $true
    $state = if ($state) { ConvertTo-YakuCdpResultObject -Value $state -Context 'Invoke-YakuCopilotPrompt:ready-state-final' } elseif ($readyOk) { ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $ready -Name 'State' -Default $null) -Context 'Invoke-YakuCopilotPrompt:ready-state-final' } else { $null }
    $stateInputReady = ($state -and (Get-YakuObjectPropertyValue -Object $state -Name 'inputReady' -Default $false) -eq $true)
    if (!$readyOk -or !$state -or -not $stateInputReady) {
        $url = if ($state) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'url' -Default '') } else { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $page -Name 'url' -Default '') }
        $title = if ($state) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'title' -Default '') } else { '' }
        $bodyPreview = if ($state) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'bodyPreview' -Default '') } else { '' }
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $ready -Name 'Reason' -Default '')
        $ctx = if ($state) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'context' -Default '') } else { '' }
        $err = if ($state) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'error' -Default '') } else { '' }
        Write-YakuLog "Copilot input not ready. state=$(Get-YakuCopilotStateSummary -State $state) reason=$reason context=$ctx error=$err" 'WARN'
        throw "Copilot入力欄が見つかりません。Reason=$reason URL=$url Title=$title Context=$ctx Error=$err"
    }

    # V80: survey/feedback dialogs can cover the model switcher or chat controls.
    # Only a verified Cancel/Close control is clicked; submit/send is never used.
    $state = Close-YakuCopilotBlockingDialog -Page $page -State $state -Warnings $Warnings -Stage 'before-model-selection'

    # V58: モデルセレクターを優先度リスト（既定: GPT:latest（最新GPT）→ 自動）で切替。
    #      どのモデルも見つからない場合は変更せず続行。失敗しても翻訳は続行する。
    $copilotModel = ''
    try { $copilotModel = [string]$Settings.copilot_model } catch { $copilotModel = '' }
    $modelPriority = @()
    if (-not [string]::IsNullOrWhiteSpace($copilotModel)) {
        $modelPriority = @($copilotModel -split '[,、\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    if ($modelPriority.Count -gt 0) {
        try {
            $currentModelLabel = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'modelSwitcherLabel' -Default '')
            # 第1候補が選択済みの場合のみスキップ（下位候補の選択中は上位への切替を試みる）
            # 最新GPT指定は、このセッションで解決済みのモデル名が表示されている場合のみスキップ
            if (Test-YakuCopilotModelLabelMatch -Label $currentModelLabel -ModelPriority @($modelPriority[0])) {
                $modelResult = [pscustomobject]@{ ok=$true; changed=$false; reason='already_selected_from_ready_state'; current=$currentModelLabel }
                Write-YakuLog "Copilot model selection skipped from ready state. current=$currentModelLabel" 'DEBUG'
            } else {
                Write-YakuLog "Copilot model selection not skipped from ready state. currentModelLabel=$currentModelLabel targets=$(($modelPriority -join ' | '))" 'DEBUG'
                $modelResult = ConvertTo-YakuCdpResultObject -Value (Set-YakuCopilotModel -Page $page -ModelPriority $modelPriority) -Context 'Set-YakuCopilotModel'
                $pickedIndex = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'priorityIndex' -Default -1) -Default -1
                $pickedLabel = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'picked' -Default '')
                if ($pickedIndex -ge 0 -and $pickedIndex -lt $modelPriority.Count -and (Test-YakuCopilotLatestModelToken -Value $modelPriority[$pickedIndex]) -and -not [string]::IsNullOrWhiteSpace($pickedLabel)) {
                    $script:YakuCopilotResolvedLatestModel = $pickedLabel
                    Write-YakuLog "Copilot latest GPT model resolved. model=$pickedLabel" 'DEBUG'
                }
            }
            Write-YakuLog "Copilot model selection summary. picked=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'picked' -Default '')) before=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'before' -Default $currentModelLabel)) after=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'after' -Default '')) reason=$(ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $modelResult -Name 'reason' -Default ''))" 'DEBUG'
            if ((Get-YakuObjectPropertyValue -Object $modelResult -Name 'changed' -Default $false) -eq $true) {
                # メニュー操作直後は入力欄が一瞬非活性になることがあるため短い再確認を行う
                $ready2 = Wait-YakuCopilotInputReadyState -Page $page -TimeoutSeconds 10 -Label 'Copilot model select ready wait' -Port $port -Url $copilotUrl
                $readyPage2 = Get-YakuObjectPropertyValue -Object $ready2 -Name 'Page' -Default $null
                if ($readyPage2) { $page = $readyPage2 }
                if ($ready2 -and (Get-YakuObjectPropertyValue -Object $ready2 -Name 'Ok' -Default $false) -eq $true) { $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $ready2 -Name 'State' -Default $null) -Context 'Invoke-YakuCopilotPrompt:model-ready-state' }
            }
        } catch {
            Write-YakuLog "Copilot model select step failed: $($_.Exception.Message)" 'WARN'
        }
        try {
            $state = ConvertTo-YakuCdpResultObject -Value (Get-YakuCopilotState -Page $page -TimeoutSeconds 10) -Context 'Invoke-YakuCopilotPrompt:model-final-state'
            $actualModelLabel = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $state -Name 'modelSwitcherLabel' -Default '')
            if (-not (Test-YakuCopilotModelLabelMatch -Label $actualModelLabel -ModelPriority $modelPriority)) {
                $shownModel = if ([string]::IsNullOrWhiteSpace($actualModelLabel)) { '不明' } else { $actualModelLabel }
                $modelWarning = "設定モデルを選択できず『$shownModel』で翻訳しました"
                Write-YakuLog "Copilot configured model was not selected. configured=$(($modelPriority -join ' | ')) actual=$shownModel" 'WARN'
                try {
                    if ($Warnings -and (Get-Command Add-YakuWarning -ErrorAction SilentlyContinue)) {
                        Add-YakuWarning -Warnings $Warnings -Warning $null -Category 'copilot-model' -Location 'Copilot' -Details @{ Configured=($modelPriority -join ' | '); Actual=$shownModel } -Message $modelWarning
                    }
                } catch {}
            }
        } catch {
            Write-YakuLog "Copilot final model label verification failed: $($_.Exception.Message)" 'WARN'
        }
    }

    # Keep the prompt's random contract ID intact and pass it to the watcher so a
    # different request's response can never satisfy this request.
    if ($env:YAKULINGO_VERIFY_TIER -eq 'live') {
        if ($Prompt -match '(?i)(https?://|[\w.%+-]+@[\w.-]+\.[a-z]{2,}|[a-z]:[\\/]|[\w.-]+\.(?:sharepoint|onmicrosoft)\.com)') {
            throw 'VERIFY_LIVE_PAYLOAD_REJECTED'
        }
        # Reserve a send before the browser can interact with the composer.
        # CreateNew also bounds retries across worker runspaces.
        $reserved = $false
        foreach ($slot in 1,2) {
            try {
                $budget = [IO.File]::Open((Join-Path $env:YAKULINGO_VERIFY_ROOT "live-send-$slot"),'CreateNew','Write','None')
                $budget.Dispose()
                $reserved = $true
                break
            } catch [IO.IOException] {
                if (!(Test-Path -LiteralPath (Join-Path $env:YAKULINGO_VERIFY_ROOT "live-send-$slot"))) { throw }
            }
        }
        if (!$reserved) { throw 'VERIFY_LIVE_SEND_BUDGET_EXHAUSTED' }
    }
    $promptWithId = $Prompt
    $state = ConvertTo-YakuCdpResultObject -Value $state -Context 'Invoke-YakuCopilotPrompt:baseline-state'
    Write-YakuLog "Copilot baseline state: $(Get-YakuCopilotStateSummary -State $state)" 'DEBUG'

    Set-YakuCopilotProgressPhase -ProgressState $ProgressState -Phase 'inputting' -Label '入力中' -Detail 'Copilotへ翻訳指示を入力しています' -Progress 25
    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $null = Assert-YakuCopilotPageTrusted -Page $page -Stage 'before-input'
    $state = Close-YakuCopilotBlockingDialog -Page $page -State (Get-YakuCopilotState -Page $page -TimeoutSeconds 10) -Warnings $Warnings -Stage 'before-fill'
    $beforeFillInputLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
    if ($beforeFillInputLength -gt 0) {
        Write-YakuLog "Residual Copilot input detected before fill; clearing. length=$beforeFillInputLength" 'WARN'
        $state = Clear-YakuCopilotInputVerified -Page $page
        $clearedLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $state -Name 'inputTextLength' -Default -1) -Default -1
        if ($clearedLength -ne 0) {
            throw "INPUT_RESIDUAL_CONFLICT: 入力欄に前回の残存テキストがありクリアに失敗しました。Copilotの画面を一度更新して再実行してください。（残存${clearedLength}字）"
        }
    }
    $fillResult = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCopilotFillPrompt -Page $page -Prompt $promptWithId -ReadyState $state) -Context 'Invoke-YakuCopilotFillPrompt'
    $phaseSw.Stop(); Write-YakuLog "Copilot phase fill elapsedMs=$($phaseSw.ElapsedMilliseconds)" 'INFO'
    Write-YakuLog "Copilot fill result: $(Get-YakuCopilotActionSummary -Result $fillResult)" 'INFO'
    $filledExpectedLength = 0; $filledActualLength = 0
    try { $filledExpectedLength = [int](Get-YakuObjectPropertyValue -Object $fillResult -Name 'promptComparableLength' -Default 0) } catch {}
    try { $filledActualLength = [int](Get-YakuObjectPropertyValue -Object $fillResult -Name 'actualInputComparableLength' -Default 0) } catch {}
    $filledExpectedCompact = 0; $filledActualCompact = 0
    try { $filledExpectedCompact = [int](Get-YakuObjectPropertyValue -Object $fillResult -Name 'promptCompactLength' -Default $filledExpectedLength) } catch {}
    try { $filledActualCompact = [int](Get-YakuObjectPropertyValue -Object $fillResult -Name 'actualInputCompactLength' -Default $filledActualLength) } catch {}
    $fillBeforeLength = -1
    try { $fillBeforeLength = [int](Get-YakuObjectPropertyValue -Object $fillResult -Name 'beforeInputTextLength' -Default -1) } catch {}
    $fillOk = (Get-YakuObjectPropertyValue -Object $fillResult -Name 'ok' -Default $false) -eq $true
    $fillCompactMatch = (Get-YakuObjectPropertyValue -Object $fillResult -Name 'compactMatch' -Default $fillOk) -eq $true
    if (-not $fillOk -and -not $fillCompactMatch) {
        if ($filledExpectedCompact -gt 0 -and (($fillBeforeLength -gt 0) -or ($filledActualCompact -gt $filledExpectedCompact))) {
            throw "INPUT_RESIDUAL_CONFLICT: 入力欄に前回の残存テキストがありクリアに失敗しました。Copilotの画面を一度更新して再実行してください。（入力前${fillBeforeLength}字、貼付${filledExpectedLength}字→実${filledActualLength}字）"
        }
        if ($filledExpectedCompact -gt 0 -and $fillBeforeLength -le 0 -and $filledActualCompact -lt $filledExpectedCompact) {
            throw "PROMPT_TRUNCATED_BY_INPUT_LIMIT: Copilot入力欄でプロンプトが切り詰められました（貼付${filledExpectedLength}字→実${filledActualLength}字）。この環境の入力上限を超えています。M365 Copilotライセンスの有無・入力上限をご確認ください。"
        }
    }
    if (-not $fillOk) {
        Invoke-YakuCdpBringToFront -Page $page
        Show-YakuEdgeWindow -Mode foreground
        $logPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'logPath' -Default '')
        $promptPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'promptPath' -Default '')
        $actualInputPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'actualInputPath' -Default '')
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'reason' -Default '')
        $ctx = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'context' -Default 'Invoke-YakuCopilotFillPrompt')
        $err = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'error' -Default '')
        throw "Copilot入力欄への入力に失敗しました。CDP Input.insertText 単一路線の診断ログを出力しました。Log=$logPath Prompt=$promptPath Actual=$actualInputPath Reason=$reason Context=$ctx Error=$err"
    }

    # The final fill snapshot already includes response text, so reuse it as the
    # watcher baseline instead of issuing another full DOM evaluation.
    $sendBaseline = ConvertTo-YakuCdpResultObject -Value (Get-YakuObjectPropertyValue -Object $fillResult -Name 'state' -Default $null) -Context 'Invoke-YakuCopilotPrompt:send-baseline'
    Write-YakuLog "Copilot send baseline state: $(Get-YakuCopilotStateSummary -State $sendBaseline)" 'DEBUG'

    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $null = Assert-YakuCopilotPageTrusted -Page $page -Stage 'before-send'
    $sendBaseline = Close-YakuCopilotBlockingDialog -Page $page -State (Get-YakuCopilotState -Page $page -TimeoutSeconds 10 -IncludeResponseText) -Warnings $Warnings -Stage 'before-send'
    if ((Get-YakuObjectPropertyValue -Object $sendBaseline -Name 'sendButtonReady' -Default $false) -ne $true) {
        $candidateMetadata = @()
        try {
            $candidateBody = @'
return YakuCopilotDom.sendButtonCandidates().map(c => ({
  selector:c.selector || '', className:c.className || '', label:c.label || '', score:c.score || 0,
  inChatScope:!!c.inChatScope, rejected:!!c.rejected, rejectReasons:c.rejectReasons || []
}));
'@
            $candidateMetadata = @(Invoke-YakuCdpEval -Page $page -Expression (New-YakuCopilotDomExpression -Body $candidateBody) -TimeoutSeconds 10)
        } catch {
            Write-YakuLog "Copilot send-button candidate metadata collection failed: $($_.Exception.Message)" 'WARN'
        }
        $candidateCount = @($candidateMetadata).Count
        # 入力直後は React/Lexical の描画切替で送信ボタンが 100〜500ms 遅れて現れることがある。
        # 即時 throw せず診断だけ記録し、Invoke-YakuCopilotSendPrompt の 6 秒待機と Stage 3 Enter 送信へ委ねる。
        Write-YakuLog "Copilot send button missing immediately after fill. 送信ボタン検出: 0件 candidateCount=$candidateCount candidates=$(ConvertTo-YakuCompactJson $candidateMetadata)" 'WARN'
    }
    $sendResult = ConvertTo-YakuCdpResultObject -Value (Invoke-YakuCopilotSendPrompt -Page $page -BaselineState $sendBaseline -Prompt $promptWithId) -Context 'Invoke-YakuCopilotSendPrompt'
    $phaseSw.Stop(); Write-YakuLog "Copilot phase send elapsedMs=$($phaseSw.ElapsedMilliseconds)" 'INFO'
    $sendSummary = [pscustomobject]@{
        ok = ((Get-YakuObjectPropertyValue -Object $sendResult -Name 'ok' -Default $false) -eq $true)
        method = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'method' -Default '')
        reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'reason' -Default '')
        logPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'logPath' -Default '')
        beforeInputTextLength = ConvertTo-YakuSafeInt -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'beforeInputTextLength' -Default 0) -Default 0
        context = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'context' -Default '')
    }
    Write-YakuLog "Copilot send result: $(ConvertTo-YakuCompactJson $sendSummary)" 'INFO'
    if ((Get-YakuObjectPropertyValue -Object $sendResult -Name 'ok' -Default $false) -ne $true) {
        $script:YakuCopilotNeedsSendRecovery = $true
        $logPath = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'logPath' -Default '')
        $reason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'reason' -Default '')
        $sendCandidates = @(Get-YakuObjectPropertyValue -Object $sendResult -Name 'sendButtonCandidates' -Default @())
        $clickedSendButton = Get-YakuObjectPropertyValue -Object $sendResult -Name 'clickedSendButton' -Default $null
        $detectedSendCount = if ($clickedSendButton) { 1 } else { $sendCandidates.Count }
        $sendCandidateDetail = "送信ボタン検出: ${detectedSendCount}件（クリック後候補: $($sendCandidates.Count)件）"
        $ctx = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'context' -Default 'Invoke-YakuCopilotSendPrompt')
        $err = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $sendResult -Name 'error' -Default '')
        throw "COPILOT_SEND_NOT_CONFIRMED: Copilotへの送信を確認できませんでした。$sendCandidateDetail。Copilot画面に表示されているダイアログをキャンセルまたは×で閉じ、「新しいチャット」を開いてから再実行してください。Log=$logPath Reason=$reason Context=$ctx Error=$err"
    }

    Set-YakuCopilotProgressPhase -ProgressState $ProgressState -Phase 'sent' -Label '送信済み' -Detail 'Copilotの応答開始を待っています' -Progress 38

    $phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $null = Assert-YakuCopilotPageTrusted -Page $page -Stage 'before-response-read'
    $firstActivityTimeoutMs = 45000
    try { $firstActivityTimeoutMs = [int]$Settings.copilotFirstActivityTimeoutMs } catch {}
    $waitResult = ConvertTo-YakuCdpResultObject -Value (Wait-YakuCopilotResponse -Page $page -BaselineState $sendBaseline -RequestId $requestId -TimeoutSeconds $timeout -AnswerFormat $AnswerFormat -Port $port -Url $copilotUrl -FirstActivityTimeoutMs $firstActivityTimeoutMs -ProgressState $ProgressState) -Context 'Wait-YakuCopilotResponse'
    $phaseSw.Stop(); Write-YakuLog "Copilot phase response elapsedMs=$($phaseSw.ElapsedMilliseconds) totalElapsedMs=$($requestSw.ElapsedMilliseconds)" 'INFO'
    Set-YakuCopilotProgressPhase -ProgressState $ProgressState -Phase 'validating' -Label '検証中' -Detail '応答形式とリクエストIDを検証しています' -Progress 92
    $script:YakuLastCopilotWaitResult = $waitResult
    Write-YakuLog "Copilot wait result: $(Get-YakuCopilotWaitSummary -Result $waitResult)" 'INFO'
    $answerText = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'text' -Default '')
    $answer = Clean-YakuCopilotAnswer -Text $answerText -RequestId $requestId -PreserveEndMarker:$PreserveEndMarker
    if ($AnswerFormat -eq 'numbered' -and [string]::IsNullOrWhiteSpace($answer)) {
        try {
            $salvageText = Get-YakuNumberedMainTailSalvageText -Tail (ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'mainTail' -Default '')) -RequestId $requestId
            if (-not [string]::IsNullOrWhiteSpace($salvageText)) {
                $answer = Clean-YakuCopilotAnswer -Text $salvageText -RequestId $requestId -PreserveEndMarker:$PreserveEndMarker
                if (-not [string]::IsNullOrWhiteSpace($answer)) {
                    Write-YakuLog "Copilot numbered response salvaged from mainTail. answerLength=$($salvageText.Length)" 'WARN'
                    try {
                        if ($Warnings -and (Get-Command Add-YakuWarning -ErrorAction SilentlyContinue)) {
                            Add-YakuWarning -Warnings $Warnings -Category 'watch-salvage' -Location 'Copilot watcher' -Details @{ AnswerFormat=$AnswerFormat; ResponseLength=$salvageText.Length } -Message 'ウォッチャー候補化に失敗した番号付き応答をmainTailから復旧しました。'
                        }
                    } catch {}
                }
            }
        } catch {
            Write-YakuLog "Copilot numbered salvage failed: $($_.Exception.Message)" 'WARN'
        }
    }
    $waitOk = (Get-YakuObjectPropertyValue -Object $waitResult -Name 'ok' -Default $false) -eq $true
    if (-not $waitOk) {
        Write-YakuLog "Copilot wait failed. $(Get-YakuCopilotWaitSummary -Result $waitResult)" 'WARN'
        $waitReason = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'reason' -Default '')
        $waitErrorCode = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'errorCode' -Default '')
        $waitContext = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'context' -Default 'Wait-YakuCopilotResponse')
        $waitError = ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'error' -Default '')
        $waitStopped = (Get-YakuObjectPropertyValue -Object $waitResult -Name 'stopped' -Default $false) -eq $true
        $waitIssue = Get-YakuObjectPropertyValue -Object $waitResult -Name 'copilotIssue' -Default $null
        $issuePreview = if ($waitIssue) { ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitIssue -Name 'preview' -Default '') } else { '' }
        if ($waitErrorCode -eq 'COPILOT_SECURITY_CHECK' -or $waitReason -eq 'security-check') {
            throw "COPILOT_SECURITY_CHECK: Copilot画面にセキュリティ確認（本人確認・ロボット確認）が表示されています。開いているEdgeで手動確認を完了してから、もう一度翻訳してください。"
        }
        if ($waitErrorCode -eq 'COPILOT_RATE_LIMIT') {
            throw "COPILOT_RATE_LIMIT: Copilotの利用上限またはリクエスト制限に達しました。しばらく時間を置いてから、もう一度翻訳してください。Detail=$issuePreview"
        }
        if ($waitErrorCode -eq 'COPILOT_BUSY') {
            throw "COPILOT_BUSY: Copilotが混み合っているため応答できませんでした。少し待ってから、もう一度翻訳してください。Detail=$issuePreview"
        }
        if ($waitErrorCode -eq 'COPILOT_REPLY_ERROR') {
            throw "COPILOT_REPLY_ERROR: Copilot側でエラー応答（「問題が発生しました」等）が返されました。新しいチャットを開いてから、もう一度翻訳してください。Detail=$issuePreview"
        }
        if ($waitErrorCode -eq 'COPILOT_REFUSAL') {
            throw "COPILOT_REFUSAL: Copilotが翻訳要求に応答しませんでした。内容を確認して再試行してください。Detail=$issuePreview"
        }
        if ($waitErrorCode -eq 'COPILOT_REFUSAL_OR_LOGIN') {
            throw "COPILOT_REFUSAL_OR_LOGIN: Copilotが翻訳要求を拒否したか、サインインを要求しました。開いているEdgeの画面を確認してから、もう一度翻訳してください。Detail=$issuePreview"
        }
        if ($waitErrorCode -eq 'COPILOT_ORIGIN_MISMATCH' -or $waitReason -eq 'origin-mismatch') {
            throw "COPILOT_ORIGIN_MISMATCH: 応答待機中にCopilotの接続先が承認外ページへ変わりました。Detail=$waitError"
        }
        if ($waitReason -in @('silent-start-timeout','silent-start-timeout-but-generating')) {
            $activityTimeoutSeconds = [Math]::Round(([double](Get-YakuObjectPropertyValue -Object $waitResult -Name 'firstActivityTimeoutMs' -Default 45000)) / 1000, 1)
            throw "COPILOT_SILENT_START_TIMEOUT: Copilotから$activityTimeoutSeconds 秒間、思考表示または回答開始を確認できませんでした。生成を中止し、新しいチャットで現在のバッチを再試行します。Reason=$waitReason"
        }
        if ($waitReason -eq 'incomplete-output-stopped') {
            throw "RESPONSE_END_MARKER_MISSING: Copilotの生成が終端マーカーなしで停止しました。Context=$waitContext Error=$waitError Reason=$waitReason"
        }
        if ($waitStopped -or $waitReason -eq 'stopped-no-usable-output') {
            $tailDiagPath = ''
            try {
                $tailDiagPath = Save-YakuCopilotWaitMainTailDiagnostic -MainTail (ConvertTo-YakuSafeString -Value (Get-YakuObjectPropertyValue -Object $waitResult -Name 'mainTail' -Default '')) -Reason $waitReason -AnswerFormat $AnswerFormat
            } catch {}
            $tailDiagSuffix = if ([string]::IsNullOrWhiteSpace($tailDiagPath)) { '' } else { " MainTailLog=$tailDiagPath" }
            throw "Copilotの生成停止は検出しましたが、解析可能な回答を取得できませんでした。Copilot画面の最後の回答を確認してください。AnswerFormat=$AnswerFormat Context=$waitContext Error=$waitError$tailDiagSuffix"
        }
        throw "RESPONSE_END_MARKER_MISSING: Copilotの完全な応答を確認できませんでした。要求ID付き終端マーカーが必要です。Context=$waitContext Error=$waitError Reason=$waitReason"
    }
    if ([string]::IsNullOrWhiteSpace($answer)) {
        Write-YakuLog 'Copilot answer extraction failed after wait result ok/partial.' 'WARN'
        throw 'Copilot の回答テキストを抽出できませんでした。Edge のログイン状態と画面を確認してください。'
    }
    Write-YakuLog "Copilot request completed. answerLength=$($answer.Length)" 'INFO'
    return $answer
}

function Get-YakuLastLogLines {
    param([int]$Count = 8)
    try {
        $path = Join-Path (Get-YakuSubDir 'logs') 'yakulingo.log'
        if (!(Test-Path -LiteralPath $path)) { return '' }
        $lines = Get-Content -LiteralPath $path -Encoding UTF8 -Tail ([Math]::Max(40, $Count * 6))
        $filtered = New-Object System.Collections.Generic.List[string]
        foreach ($line in $lines) {
            $s = [string]$line
            if ([string]::IsNullOrWhiteSpace($s)) { continue }
            if ($s.Length -gt 1500) {
                if ($s -match 'Copilot (fill|send|wait) result|Copilot request completed|Translation error|Route error|WARN|ERROR') {
                    $filtered.Add(($s.Substring(0, 1500) + '...')) | Out-Null
                }
                continue
            }
            if ($s -match '\[(INFO|WARN|ERROR)\]' -or $s -match 'Copilot request completed|UI translation response rendered') {
                $filtered.Add($s) | Out-Null
            }
        }
        $arr = @($filtered.ToArray())
        if ($arr.Count -gt $Count) { $arr = $arr[($arr.Count - $Count)..($arr.Count - 1)] }
        return ($arr -join "`n")
    } catch {}
    return ''
}

function Get-YakuCopilotStatusSummary {
    param(
        [int]$Port = (Get-YakuCdpPort),
        [string]$Url = 'https://m365.cloud.microsoft/chat/'
    )
    if (!(Wait-YakuDevTools -Port $Port -TimeoutSeconds 1)) { return [pscustomobject]@{ Mode='edge-not-started'; Label='Edge not started'; Class='idle'; Detail='' } }
    try {
        $page = Get-YakuCopilotPage -Port $Port -Url $Url
        $state = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
        # Status polling intentionally does not write detailed CDP snapshots; translation diagnostics still do.
        if ($state.generating -eq $true) { return [pscustomobject]@{ Mode='working'; Label='Copilot generating'; Class='warn'; Detail=(ConvertTo-YakuSafeString -Value $state.url) } }
        if ($state.inputReady -eq $true) { return [pscustomobject]@{ Mode='ready'; Label='Copilot ready'; Class='ok'; Detail=(ConvertTo-YakuSafeString -Value $state.url) } }
        if ($state.loginDetected -eq $true) { return [pscustomobject]@{ Mode='login-required'; Label='Copilot login required'; Class='warn'; Detail=(ConvertTo-YakuSafeString -Value $state.url) } }
        return [pscustomobject]@{ Mode='edge-connected'; Label='Edge connected / waiting for Copilot'; Class='warn'; Detail=(ConvertTo-YakuSafeString -Value $state.url) }
    } catch {
        return [pscustomobject]@{ Mode='edge-error'; Label='Edge connected / status check failed'; Class='warn'; Detail=$_.Exception.Message }
    }
}

function Test-YakuCopilotReady {
    param([int]$Port = (Get-YakuCdpPort))
    try { $null = Get-YakuDevToolsVersion -Port $Port -TimeoutSec 1; return $true } catch { return $false }
}

function Get-YakuCopilotDiagnostics {
    param([AllowNull()]$Settings)
    $port = Get-YakuCdpPort -Settings $Settings
    $copilotUrl = Get-YakuCopilotUrl -Settings $Settings
    $diag = [ordered]@{
        Port = $port
        DevToolsReachable = $false
        Browser = ''
        PageUrl = ''
        Title = ''
        LoginDetected = $false
        InputReady = $false
        InputSelector = ''
        InputTextLength = -1
        SendButtonReady = $false
        SendButtonLabel = ''
        ResponseCount = 0
        Message = ''
        LogPath = (Join-Path (Get-YakuSubDir 'logs') 'yakulingo.log')
        LastLog = ''
        LatestInputDiagnosticLog = (Get-YakuLatestCopilotInputDiagnosticLogPath)
        LatestInputDiagnosticLogTail = ''
        LatestSendDiagnosticLog = (Get-YakuLatestCopilotSendDiagnosticLogPath)
        LatestSendDiagnosticLogTail = ''
    }
    try {
        $version = Get-YakuDevToolsVersion -Port $port -TimeoutSec 2
        $diag.DevToolsReachable = $true
        $diag.Browser = [string]$version.Browser
    } catch {
        $diag.Message = 'Edge DevTools はまだ起動していません。'
        $diag.LastLog = Get-YakuLastLogLines
        $diag.LatestInputDiagnosticLogTail = Get-YakuFileTailText -Path $diag.LatestInputDiagnosticLog -Count 8
        $diag.LatestSendDiagnosticLogTail = Get-YakuFileTailText -Path $diag.LatestSendDiagnosticLog -Count 8
        return [pscustomobject]$diag
    }
    try {
        $page = Get-YakuCopilotPage -Port $port -Url $copilotUrl
        $state = Get-YakuCopilotState -Page $page -TimeoutSeconds 10
        $diag.PageUrl = ConvertTo-YakuSafeString -Value $state.url
        $diag.Title = ConvertTo-YakuSafeString -Value $state.title
        $diag.LoginDetected = [bool]$state.loginDetected
        $diag.InputReady = [bool]$state.inputReady
        $diag.InputSelector = if ($state.input) { ConvertTo-YakuSafeString -Value $state.input.selector } else { '' }
        $diag.InputTextLength = ConvertTo-YakuSafeInt -Value $state.inputTextLength -Default -1
        $diag.SendButtonReady = [bool]$state.sendButtonReady
        $diag.SendButtonLabel = if ($state.sendButton) { ConvertTo-YakuSafeString -Value $state.sendButton.label } else { '' }
        $diag.ResponseCount = ConvertTo-YakuSafeInt -Value $state.responseCount -Default 0
        if ($diag.InputReady) {
            if ($diag.SendButtonReady) {
                $diag.Message = 'Copilot入力欄と、現在の入力状態で有効な送信ボタンを検出できました。'
            } else {
                $diag.Message = 'Copilot入力欄を検出できました。送信ボタンは、入力後に表示/有効化される場合があります。'
            }
        } elseif ($diag.LoginDetected) {
            $diag.Message = 'サインインまたは認証画面を検出しました。Edgeでログインを完了してください。'
        } else {
            $diag.Message = 'Copilotページは開いていますが、入力欄を検出できません。ページ読込完了後に再診断してください。'
        }
    } catch {
        $diag.Message = "診断に失敗しました: $($_.Exception.Message)"
    }
    $diag.LastLog = Get-YakuLastLogLines
    $diag.LatestInputDiagnosticLog = (Get-YakuLatestCopilotInputDiagnosticLogPath)
    $diag.LatestInputDiagnosticLogTail = Get-YakuFileTailText -Path $diag.LatestInputDiagnosticLog -Count 8
    $diag.LatestSendDiagnosticLog = (Get-YakuLatestCopilotSendDiagnosticLogPath)
    $diag.LatestSendDiagnosticLogTail = Get-YakuFileTailText -Path $diag.LatestSendDiagnosticLog -Count 8
    return [pscustomobject]$diag
}

function Invoke-YakuCopilotInputDiagnostic {
    param([Parameter(Mandatory=$true)]$Settings)
    $started = Get-Date
    try {
        if ($env:YAKULINGO_MOCK -eq '1') {
            return [pscustomobject]@{
                Ok = $true
                Message = 'Mock mode のためCopilot入力診断は不要です。'
                LogPath = ''
                PromptPath = ''
                ActualInputPath = ''
                Reason = 'mock-mode'
                Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
                Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                Detail = ''
            }
        }
        $port = Get-YakuCdpPort -Settings $Settings
        $copilotUrl = Get-YakuCopilotUrl -Settings $Settings
        $port = Start-YakuCopilotEdge -Port $port -DisplayMode 'foreground' -Url $copilotUrl -WindowSize ([string]$Settings.edge_window_size) -ForceForeground
        $page = Get-YakuCopilotPage -Port $port -Url $copilotUrl
        Invoke-YakuCdpBringToFront -Page $page
        Show-YakuEdgeWindow -Mode foreground

        $ready = Wait-YakuCopilotInputReadyState -Page $page -TimeoutSeconds 120 -Label 'Copilot input diagnosis ready wait' -Port $port -Url $copilotUrl
        $readyPage = Get-YakuObjectPropertyValue -Object $ready -Name 'Page' -Default $null
        if ($readyPage) { $page = $readyPage }
        $state = if ($ready) { $ready.State } else { $null }
        if (!$ready -or $ready.Ok -ne $true -or !$state -or $state.inputReady -ne $true) {
            Write-YakuLog "Copilot input diagnosis aborted; input not ready. ready=$(ConvertTo-YakuCompactJson $ready)" 'WARN'
            return [pscustomobject]@{
                Ok = $false
                Message = 'Copilot入力欄が見つからないため、入力診断を開始できませんでした。'
                LogPath = ''
                PromptPath = ''
                ActualInputPath = ''
                Reason = 'input-not-ready'
                Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
                Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
                Detail = (ConvertTo-YakuCompactJson $ready)
            }
        }

        $diagId = [guid]::NewGuid().ToString('N').Substring(0, 12)
        $diagnosticText = "YAKULINGO_INPUT_DIAGNOSTIC_$diagId"
        $fill = Invoke-YakuCopilotFillPrompt -Page $page -Prompt $diagnosticText
        $ok = ($fill -and $fill.ok -eq $true)
        $message = if ($ok) {
            '入力診断テキストをCopilot入力欄へ入れられました。送信はしていません。'
        } else {
            '入力診断テキストがCopilot入力欄へ入りませんでした。ログファイルを確認してください。'
        }
        return [pscustomobject]@{
            Ok = $ok
            Message = $message
            LogPath = if ($fill) { ConvertTo-YakuSafeString -Value $fill.logPath } else { '' }
            PromptPath = if ($fill) { ConvertTo-YakuSafeString -Value $fill.promptPath } else { '' }
            ActualInputPath = if ($fill) { ConvertTo-YakuSafeString -Value $fill.actualInputPath } else { '' }
            Reason = if ($fill) { ConvertTo-YakuSafeString -Value $fill.reason } else { 'unknown' }
            Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
            Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            Detail = (ConvertTo-YakuCompactJson $fill)
        }
    } catch {
        return [pscustomobject]@{
            Ok = $false
            Message = $_.Exception.Message
            LogPath = (Get-YakuLatestCopilotInputDiagnosticLogPath)
            PromptPath = ''
            ActualInputPath = ''
            Reason = 'exception'
            Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
            Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            Detail = ''
        }
    }
}

function Invoke-YakuCopilotAutomationSelfTest {
    param([Parameter(Mandatory=$true)]$Settings)
    $started = Get-Date
    try {
        $requestId = [guid]::NewGuid().ToString('N')
        $prompt = "Reply in this exact plain-text contract and add nothing else:`nFULL_TEXT:`nYAKULINGO_OK`nBRIEF_TEXT:`nYAKULINGO_OK`nYAKULINGO_END:$requestId"
        $raw = Invoke-YakuCopilotPrompt -Prompt $prompt -Settings $Settings -PreserveEndMarker
        $normalized = ([string]$raw).Replace("`r`n", "`n").Replace("`r", "`n").Trim()
        $expected = "FULL_TEXT:`nYAKULINGO_OK`nBRIEF_TEXT:`nYAKULINGO_OK`nYAKULINGO_END:$requestId"
        $ok = [string]::Equals($normalized, $expected, [System.StringComparison]::Ordinal)
        return [pscustomobject]@{
            Ok = $ok
            Message = if ($ok) { 'Copilot自動送信テストに成功しました。' } else { 'Copilotから応答は返りましたが、期待したテキストと異なります。' }
            Response = [string]$raw
            Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
            Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        }
    } catch {
        return [pscustomobject]@{
            Ok = $false
            Message = $_.Exception.Message
            Response = ''
            Started = $started.ToString('yyyy-MM-dd HH:mm:ss')
            Finished = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        }
    }
}
