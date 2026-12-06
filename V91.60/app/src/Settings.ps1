function ConvertTo-YakuHashtable {
    param([AllowNull()][object]$InputObject)
    if ($null -eq $InputObject) { return @{} }
    if ($InputObject -is [System.Collections.IDictionary]) {
        $hash = [ordered]@{}
        foreach ($key in @($InputObject.Keys)) {
            $value = $InputObject[$key]
            if ($value -is [System.Management.Automation.PSCustomObject] -or
                $value -is [System.Collections.IDictionary]) {
                $hash[$key] = ConvertTo-YakuHashtable $value
            } else {
                $hash[$key] = $value
            }
        }
        return $hash
    }
    $hash = [ordered]@{}
    foreach ($prop in $InputObject.PSObject.Properties) {
        if ($prop.Value -is [System.Management.Automation.PSCustomObject] -or
            $prop.Value -is [System.Collections.IDictionary]) {
            $hash[$prop.Name] = ConvertTo-YakuHashtable $prop.Value
        } else {
            $hash[$prop.Name] = $prop.Value
        }
    }
    return $hash
}

function ConvertTo-YakuSettingsSafeInt {
    param([AllowNull()][object]$Value, [int]$Default)
    try {
        if (Get-Command ConvertTo-YakuSafeInt -ErrorAction SilentlyContinue) {
            return (ConvertTo-YakuSafeInt -Value $Value -Default $Default)
        }
    } catch {}
    try {
        if ($null -eq $Value) { return $Default }
        if ($Value -is [System.Array]) { $Value = @($Value)[0] }
        $s = if ($Value -is [string]) { $Value } else { [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture) }
        if ([string]::IsNullOrWhiteSpace($s)) { return $Default }
        $i = 0
        if ([int]::TryParse($s.Trim(), [ref]$i)) { return $i }
    } catch {}
    return $Default
}

function ConvertTo-YakuBoolSetting {
    param([AllowNull()]$Value, [bool]$Default = $false)
    if ($Value -is [bool]) { return [bool]$Value }
    if ($null -eq $Value) { return $Default }
    $s = ([string]$Value).Trim().ToLowerInvariant()
    if ($s -in @('true','1','yes','on','enabled')) { return $true }
    if ($s -in @('false','0','no','off','disabled','')) { return $false }
    # Privacy-sensitive and other unknown values fail closed.
    return $Default
}

function Get-YakuDiagnosticsLevel {
    param([AllowNull()]$Settings = $null)
    try {
        if ($null -ne $Settings) {
            $source = ConvertTo-YakuHashtable $Settings
            if ($source.Contains('diagnostics_level')) {
                $candidate = ([string]$source['diagnostics_level']).Trim().ToLowerInvariant()
                if ($candidate -in @('minimal','standard','full')) { return $candidate }
            }
            if ($source.Contains('full_text_diagnostics_enabled') -and
                (ConvertTo-YakuBoolSetting -Value $source['full_text_diagnostics_enabled'] -Default $false)) {
                return 'full'
            }
            return 'standard'
        }
        $cached = ''
        try { $cached = ([string]$script:YakuDiagnosticsLevel).Trim().ToLowerInvariant() } catch { $cached = '' }
        if ($cached -in @('minimal','standard','full')) { return $cached }
        try { if ($script:YakuFullTextDiagnosticsEnabled -eq $true) { return 'full' } } catch {}
    } catch {}
    return 'standard'
}

function Get-YakuApprovedCopilotUrls {
    return @(
        'https://m365.cloud.microsoft/chat/',
        'https://m365.cloud.microsoft/home',
        'https://copilot.cloud.microsoft/chat/',
        'https://copilot.cloud.microsoft/home'
    )
}

function Get-YakuSettingsSchema {
    return [ordered]@{
        max_chars_per_batch               = @{ Type='int';  Default=3000; Min=0; Max=20000 }
        max_chars_per_batch_file          = @{ Type='int';  Default=3000; Min=300; Max=20000 }
        file_upload_max_mb                = @{ Type='int';  Default=50; Min=1; Max=200 }
        csv_translate_header              = @{ Type='bool'; Default=$true }
        translate_shapes                  = @{ Type='bool'; Default=$true }
        translate_charts                  = @{ Type='bool'; Default=$true }
        output_font_name                  = @{ Type='string'; Default='Arial'; MaxLength=80 }
        translation_cache_enabled         = @{ Type='bool'; Default=$true }
        request_timeout                   = @{ Type='int';  Default=240; Min=30; Max=1800 }
        extract_timeout_seconds           = @{ Type='int';  Default=300; Min=60; Max=3600 }
        worker_heartbeat_timeout_seconds  = @{ Type='int';  Default=180; Min=30; Max=3600 }
        max_retries                       = @{ Type='int';  Default=3; Min=0; Max=10 }
        use_bundled_glossary              = @{ Type='bool'; Default=$true }
        glossary_prompt_limit             = @{ Type='int';  Default=48; Min=1; Max=200 }
        browser_display_mode              = @{ Type='enum'; Default='foreground'; Values=@('foreground') }
        edge_window_size                  = @{ Type='string'; Default='1280,900'; MaxLength=24 }
        edge_debug_port                   = @{ Type='int';  Default=9433; Min=1024; Max=65535 }
        copilot_url                       = @{ Type='enum'; Default='https://m365.cloud.microsoft/chat/'; Values=(Get-YakuApprovedCopilotUrls) }
        copilot_model                     = @{ Type='string'; Default='GPT:latest,自動'; MaxLength=300 }
        copilot_cdp_socket_cache_enabled  = @{ Type='bool'; Default=$true }
        copilotFirstActivityTimeoutMs     = @{ Type='int';  Default=45000; Min=5000; Max=180000 }
        copilotAnswerRatioText            = @{ Type='double'; Default=4.0; Min=0.1; Max=20.0 }
        copilotAnswerBaseText             = @{ Type='double'; Default=150.0; Min=0.0; Max=10000.0 }
        copilotAnswerRatioFile            = @{ Type='double'; Default=1.7; Min=0.1; Max=10.0 }
        copilotAnswerBaseFile             = @{ Type='double'; Default=0.0; Min=0.0; Max=10000.0 }
        copilotPromptCharLimit            = @{ Type='int'; Default=0; Min=0; Max=200000 }
        diagnostics_level                = @{ Type='enum'; Default='standard'; Values=@('minimal','standard','full') }
        full_text_diagnostics_enabled     = @{ Type='bool'; Default=$false }
        diagnostic_retention_days         = @{ Type='int';  Default=1; Min=1; Max=7 }
        history_retention_days            = @{ Type='int';  Default=30; Min=1; Max=90 }
        log_retention_days                = @{ Type='int';  Default=30; Min=1; Max=90 }
        allow_direct_local_path           = @{ Type='bool'; Default=$true }
        allow_network_paths               = @{ Type='bool'; Default=$false }
    }
}

function ConvertTo-YakuSettingValue {
    param(
        [Parameter(Mandatory=$true)][string]$Name,
        [AllowNull()]$Value,
        [Parameter(Mandatory=$true)]$Rule,
        [switch]$Strict
    )
    $type = [string]$Rule.Type
    if ($type -eq 'bool') {
        if ($Value -is [bool]) { return [bool]$Value }
        $s = ([string]$Value).Trim().ToLowerInvariant()
        if ($s -in @('true','on','1','yes','enabled')) { return $true }
        if ($s -in @('false','off','0','no','disabled','')) { return $false }
        if ($Strict) { throw "設定値 $Name は true/false で指定してください。" }
        return [bool]$Rule.Default
    }
    if ($type -eq 'int') {
        $parsed = 0
        if (-not [int]::TryParse(([string]$Value).Trim(), [ref]$parsed) -or $parsed -lt [int]$Rule.Min -or $parsed -gt [int]$Rule.Max) {
            if ($Strict) { throw "設定値 $Name は $($Rule.Min)～$($Rule.Max) の整数で指定してください。" }
            return [int]$Rule.Default
        }
        return [int]$parsed
    }
    if ($type -eq 'double') {
        $parsed = 0.0
        $styles = [System.Globalization.NumberStyles]::Float
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        if (-not [double]::TryParse(([string]$Value).Trim(), $styles, $culture, [ref]$parsed) -or $parsed -lt [double]$Rule.Min -or $parsed -gt [double]$Rule.Max) {
            if ($Strict) { throw "設定値 $Name は $($Rule.Min)～$($Rule.Max) の数値で指定してください。" }
            return [double]$Rule.Default
        }
        return [double]$parsed
    }
    if ($type -eq 'enum') {
        $s = [string]$Value
        if (@($Rule.Values) -notcontains $s) {
            if ($Strict) { throw "設定値 $Name は承認済みの値から選択してください。" }
            return $Rule.Default
        }
        return $s
    }
    $text = [string]$Value
    if ($Rule.ContainsKey('MaxLength') -and $text.Length -gt [int]$Rule.MaxLength) {
        if ($Strict) { throw "設定値 $Name が長すぎます。" }
        return [string]$Rule.Default
    }
    return $text
}

function Test-YakuSettingsData {
    param(
        # PSCustomObject または IDictionary (Hashtable / OrderedDictionary) を受け入れる。
        [AllowNull()]$Data,
        [switch]$Strict
    )
    $schema = Get-YakuSettingsSchema
    $source = ConvertTo-YakuHashtable $Data
    $validated = [ordered]@{}
    foreach ($name in $schema.Keys) {
        $rule = $schema[$name]
        $value = if ($source.Contains($name)) { $source[$name] } else { $rule.Default }
        $validated[$name] = ConvertTo-YakuSettingValue -Name $name -Value $value -Rule $rule -Strict:$Strict
    }
    return [pscustomobject]$validated
}

function Write-YakuSettingsAtomic {
    param([Parameter(Mandatory=$true)][string]$Path, [Parameter(Mandatory=$true)]$Data)
    if (Get-Command Write-YakuJsonAtomic -ErrorAction SilentlyContinue) {
        Write-YakuJsonAtomic -Path $Path -Value $Data -Depth 10
        return
    }
    $dir = Split-Path -Parent $Path
    $temp = Join-Path $dir ('.user_settings.' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $Data | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $temp -Encoding UTF8
        Move-Item -LiteralPath $temp -Destination $Path -Force
    } finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
}

function Resolve-YakuUserSettingsPath {
    param([Parameter(Mandatory=$true)][string]$Root)
    $path = Get-YakuUserSettingsPath
    if (Test-Path -LiteralPath $path -PathType Leaf) { return $path }
    $legacy = Get-YakuLegacyUserSettingsPath -Root $Root
    if (Test-Path -LiteralPath $legacy -PathType Leaf) {
        # アプリフォルダ内の旧設定を一度だけ引き継ぐ。旧ファイルは削除しない。
        # 共有フォルダが読取専用の場合と、旧版を使い続ける利用者がいる場合の双方を壊さないため。
        try {
            Copy-Item -LiteralPath $legacy -Destination $path -Force
            try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog "Legacy user settings migrated to the user profile. to=$path" 'INFO' } } catch {}
        } catch {
            try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'SETTINGS_MIGRATION_FAILED: 旧設定を引き継げませんでした。既定値で継続します。' 'WARN' } } catch {}
        }
    }
    return $path
}

function Read-YakuSettings {
    param([Parameter(Mandatory=$true)][string]$Root)
    $templatePath = Join-Path $Root 'config\settings.template.json'
    $template = $null
    try { $template = Get-Content -LiteralPath $templatePath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $template = $null }
    $merged = ConvertTo-YakuHashtable (Test-YakuSettingsData -Data $template)

    $userPath = Resolve-YakuUserSettingsPath -Root $Root
    if (Test-Path -LiteralPath $userPath -PathType Leaf) {
        try {
            $user = ConvertTo-YakuHashtable (Get-Content -LiteralPath $userPath -Raw -Encoding UTF8 | ConvertFrom-Json)
            $schema = Get-YakuSettingsSchema
            $invalidKeys = New-Object System.Collections.Generic.List[string]
            foreach ($key in $user.Keys) {
                if (-not $merged.Contains($key)) { continue }
                try { $merged[$key] = ConvertTo-YakuSettingValue -Name $key -Value $user[$key] -Rule $schema[$key] -Strict }
                catch { $invalidKeys.Add([string]$key) | Out-Null }
            }
            $legacyBatchMigrated = $false
            $legacyCdpPortMigrated = $false
            $legacyDiagnosticsMigrated = $false
            $legacyModelMigrated = $false
            $legacyFirstActivityMigrated = $false
            # Backward compatibility: an existing user file with only the old boolean
            # must retain full diagnostics even though the template now has standard.
            if (-not $user.Contains('diagnostics_level') -and $user.Contains('full_text_diagnostics_enabled') -and
                (ConvertTo-YakuBoolSetting -Value $user['full_text_diagnostics_enabled'] -Default $false)) {
                $merged['diagnostics_level'] = 'full'
                $legacyDiagnosticsMigrated = $true
            }
            if ($user.Contains('edge_debug_port') -and [int]$merged['edge_debug_port'] -eq 9333) {
                $merged['edge_debug_port'] = 9433
                $legacyCdpPortMigrated = $true
            }
            if ($user.Contains('max_chars_per_batch') -and [int]$merged['max_chars_per_batch'] -eq 1000) {
                $merged['max_chars_per_batch'] = 3000
                $legacyBatchMigrated = $true
            }
            if ($user.Contains('copilot_model') -and ([string]$merged['copilot_model'] -replace '\s+', ' ').Trim() -eq 'GPT 5.6 Think deeper,Opus,Think Deeper') {
                $merged['copilot_model'] = 'GPT:latest,自動'
                $legacyModelMigrated = $true
            }
            if ($user.Contains('copilotFirstActivityTimeoutMs') -and [int]$merged['copilotFirstActivityTimeoutMs'] -eq 10000) {
                $merged['copilotFirstActivityTimeoutMs'] = 45000
                $legacyFirstActivityMigrated = $true
            }
            if ($invalidKeys.Count -gt 0 -or $legacyBatchMigrated -or $legacyCdpPortMigrated -or $legacyDiagnosticsMigrated -or $legacyModelMigrated -or $legacyFirstActivityMigrated) {
                try {
                    $attrs = [System.IO.File]::GetAttributes($userPath)
                    if (($attrs -band [System.IO.FileAttributes]::ReadOnly) -ne 0) {
                        throw (New-Object System.UnauthorizedAccessException("Settings file is read-only: $userPath"))
                    }
                    if ($invalidKeys.Count -gt 0) {
                        $backup = $userPath + '.invalid-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + '.bak'
                        Copy-Item -LiteralPath $userPath -Destination $backup -Force
                    }
                    Write-YakuSettingsAtomic -Path $userPath -Data $merged
                    if ($invalidKeys.Count -gt 0) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog ("Invalid settings were reset. keys=" + (($invalidKeys.ToArray()) -join ',')) 'WARN' } } catch {}
                    }
                    if ($legacyBatchMigrated) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'Legacy text batch default migrated. max_chars_per_batch=1000 -> 3000' 'INFO' } } catch {}
                    }
                    if ($legacyCdpPortMigrated) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'edge_debug_port migrated 9333 -> 9433 (conflict with yakulingom365copilot)' 'INFO' } } catch {}
                    }
                    if ($legacyModelMigrated) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'Legacy copilot_model default migrated. -> GPT:latest,自動' 'INFO' } } catch {}
                    }
                    if ($legacyDiagnosticsMigrated) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'Legacy full-text diagnostics setting migrated. diagnosticsLevel=full' 'INFO' } } catch {}
                    }
                    if ($legacyFirstActivityMigrated) {
                        try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'Legacy copilotFirstActivityTimeoutMs default migrated. 10000 -> 45000' 'INFO' } } catch {}
                    }
                } catch {
                    # R2-05: 書き戻し失敗（読み取り専用・一時ロック等）時は利用者ファイルを .invalid へ退避せず、合成済みの値で続行する。
                    $writeErr = ([string]$_.Exception.Message) -replace '[\r\n\t]+', ' '
                    try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog "Settings migration write-back failed; continuing with merged settings without modifying user file. error=$writeErr" 'WARN' } } catch {}
                }
            }
        } catch {
            $backup = $userPath + '.invalid-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + '.bak'
            try { Move-Item -LiteralPath $userPath -Destination $backup -Force } catch {}
            try { if (Get-Command Write-YakuLog -ErrorAction SilentlyContinue) { Write-YakuLog 'Invalid settings file was backed up and defaults were restored. errorCode=SETTINGS_INVALID_JSON' 'WARN' } } catch {}
        }
    }
    return (Test-YakuSettingsData -Data $merged)
}

function Read-YakuUserSettingsStrict {
    param([Parameter(Mandatory=$true)][string]$Root)
    $path = Get-YakuUserSettingsPath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw 'SETTINGS_SAVE_READBACK_FAILED: 保存後の設定ファイルが見つかりません。'
    }
    try {
        $raw = Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($raw)) { throw '設定ファイルが空です。' }
        $source = ConvertTo-YakuHashtable ($raw | ConvertFrom-Json -ErrorAction Stop)
        $schema = Get-YakuSettingsSchema
        foreach ($key in $schema.Keys) {
            if (-not $source.Contains($key)) { throw "設定項目 $key がありません。" }
        }
        return (Test-YakuSettingsData -Data $source -Strict)
    } catch {
        $detail = ([string]$_.Exception.Message) -replace '[\r\n\t]+', ' '
        throw "SETTINGS_SAVE_READBACK_FAILED: 保存後の設定ファイルを検証できません。$detail"
    }
}

function Save-YakuUserSettings {
    param(
        [Parameter(Mandatory=$true)][string]$Root,
        [Parameter(Mandatory=$true)][hashtable]$Form
    )
    $schema = Get-YakuSettingsSchema
    $current = ConvertTo-YakuHashtable (Read-YakuSettings -Root $Root)
    foreach ($key in $schema.Keys) {
        if ($Form.ContainsKey($key)) {
            $current[$key] = ConvertTo-YakuSettingValue -Name $key -Value $Form[$key] -Rule $schema[$key] -Strict
        }
    }
    $data = ConvertTo-YakuHashtable (Test-YakuSettingsData -Data $current -Strict)
    $path = Get-YakuUserSettingsPath
    $null = Write-YakuSettingsAtomic -Path $path -Data $data
    try {
        if (Get-Command Clear-YakuTranslationCache -ErrorAction SilentlyContinue) { $null = Clear-YakuTranslationCache }
    } catch {}

    $verifiedItems = @(Read-YakuUserSettingsStrict -Root $Root)
    if ($verifiedItems.Count -ne 1 -or $null -eq $verifiedItems[0]) {
        throw 'SETTINGS_SAVE_RESULT_INVALID: 保存後の設定を単一の設定オブジェクトとして読み込めませんでした。'
    }
    $verified = $verifiedItems[0]
    $verifiedHash = ConvertTo-YakuHashtable $verified
    $safePreview = {
        param([string]$Key, $Value, $Rule)
        $type = [string]$Rule.Type
        if ($type -in @('bool','int')) { return [string]$Value }
        # URLs, model names, and future free-form settings may contain internal
        # information. Only the explicitly harmless display settings are logged.
        if ($Key -notin @('output_font_name','browser_display_mode','edge_window_size')) { return '<masked>' }
        $text = ([string]$Value).Replace("`r", ' ').Replace("`n", ' ').Replace("`t", ' ')
        if ($text.Length -gt 40) { $text = $text.Substring(0, 40) + '...' }
        return $text
    }
    foreach ($key in $schema.Keys) {
        if (-not $Form.ContainsKey($key)) { continue }
        if (-not $verifiedHash.Contains($key)) {
            $expected = ConvertTo-YakuSettingValue -Name $key -Value $Form[$key] -Rule $schema[$key] -Strict
            $expectedPreview = & $safePreview $key $expected $schema[$key]
            throw "SETTINGS_SAVE_VERIFY_FAILED: 保存後の設定に $key がありません。expected=$expectedPreview actual=<missing>"
        }
        $rule = $schema[$key]
        $expected = ConvertTo-YakuSettingValue -Name $key -Value $Form[$key] -Rule $rule -Strict
        $actual = ConvertTo-YakuSettingValue -Name $key -Value $verifiedHash[$key] -Rule $rule -Strict
        $isMatch = if ([string]$rule.Type -in @('string','enum')) {
            [string]::Equals([string]$expected, [string]$actual, [System.StringComparison]::Ordinal)
        } else {
            $expected -eq $actual
        }
        if (-not $isMatch) {
            $expectedPreview = & $safePreview $key $expected $rule
            $actualPreview = & $safePreview $key $actual $rule
            throw "SETTINGS_SAVE_VERIFY_FAILED: 設定 $key の保存後の値が送信値と一致しません。expected=$expectedPreview actual=$actualPreview"
        }
    }
    return $verified
}

function Convert-YakuSettingsFormToHtml {
    param([Parameter(Mandatory=$true)]$Settings)
    $bundled = if ($Settings.use_bundled_glossary) { 'checked' } else { '' }
    $csvHeader = if ($Settings.csv_translate_header) { 'checked' } else { '' }
    $shapes = if ($Settings.translate_shapes) { 'checked' } else { '' }
    $charts = if ($Settings.translate_charts) { 'checked' } else { '' }
    $cache = if ($Settings.translation_cache_enabled) { 'checked' } else { '' }
    $diagnosticsLevel = Get-YakuDiagnosticsLevel -Settings $Settings
    $diagnosticsValue = $diagnosticsLevel
    $diagnosticsLabel = "ログ診断レベル：$diagnosticsLevel（保存済み）"
    $diagnosticsClass = if ($diagnosticsLevel -eq 'full') { 'is-enabled' } else { 'is-disabled' }
    $diagMinimalSelected = if ($diagnosticsLevel -eq 'minimal') { 'selected' } else { '' }
    $diagStandardSelected = if ($diagnosticsLevel -eq 'standard') { 'selected' } else { '' }
    $diagFullSelected = if ($diagnosticsLevel -eq 'full') { 'selected' } else { '' }
    $currentCopilotUrl = [string]$Settings.copilot_url
    $copilotUrlOptions = @(
        @{ Url = 'https://m365.cloud.microsoft/chat/'; Label = 'Microsoft 365 Copilot (m365.cloud.microsoft/chat)' },
        @{ Url = 'https://m365.cloud.microsoft/home'; Label = 'Microsoft 365 Copilot (m365.cloud.microsoft/home)' },
        @{ Url = 'https://copilot.cloud.microsoft/chat/'; Label = 'Microsoft 365 Copilot (copilot.cloud.microsoft/chat)' },
        @{ Url = 'https://copilot.cloud.microsoft/home'; Label = 'Microsoft 365 Copilot (copilot.cloud.microsoft/home)' }
    ) | ForEach-Object {
        $sel = if ([string]::Equals($currentCopilotUrl, [string]$_.Url, [System.StringComparison]::OrdinalIgnoreCase)) { ' selected' } else { '' }
        "<option value='$(ConvertTo-YakuHtml $_.Url)'$sel>$(ConvertTo-YakuHtml $_.Label)</option>"
    }
    $copilotUrlOptionsHtml = ($copilotUrlOptions -join '')
    return @"
<form class='settings-grid' data-yaku-json-post='/api/settings' data-yaku-target='#settings-result' data-yaku-settings-form='true' data-yaku-dirty='false' data-yaku-saved-diagnostics='$diagnosticsValue'>
  <input type='hidden' name='browser_display_mode' value='foreground'>
  <input type='hidden' name='use_bundled_glossary' value='false'>
  <input type='hidden' name='csv_translate_header' value='false'>
  <input type='hidden' name='translate_shapes' value='false'>
  <input type='hidden' name='translate_charts' value='false'>
  <input type='hidden' name='translation_cache_enabled' value='false'>
  <input type='hidden' name='full_text_diagnostics_enabled' value='false'>
  <label class='check'><input type='checkbox' name='translate_shapes' value='true' $shapes> Excel図形・テキストボックスを翻訳</label>
  <label class='check'><input type='checkbox' name='translate_charts' value='true' $charts> グラフタイトル・軸タイトルを翻訳</label>
  <label class='check'><input type='checkbox' name='csv_translate_header' value='true' $csvHeader> CSVヘッダー行も翻訳</label>
  <label class='check'><input type='checkbox' name='translation_cache_enabled' value='true' $cache> 同じ文は前の訳を使い回す（翻訳キャッシュ）</label>
  <label>ログ診断レベル
    <select name='diagnostics_level'>
      <option value='minimal' $diagMinimalSelected>minimal（診断メッセージも秘匿）</option>
      <option value='standard' $diagStandardSelected>standard（既定・例外メッセージを表示）</option>
      <option value='full' $diagFullSelected>full（原文・翻訳文・プロンプトを記録）</option>
    </select>
  </label>
  <div class='settings-save-state $diagnosticsClass' data-yaku-settings-state aria-live='polite'>$diagnosticsLabel</div>
  <label>診断保持日数 <input type='number' min='1' max='7' name='diagnostic_retention_days' value='$(ConvertTo-YakuHtml $Settings.diagnostic_retention_days)'></label>
  <details class='settings-advanced'>
  <summary>詳細設定（通常は変更不要。Edgeのポート・ウィンドウサイズは次回起動から反映）</summary>
  <div class='settings-grid'>
  <label>Copilot接続先 <select name='copilot_url'>$copilotUrlOptionsHtml</select></label>
  <label>Copilotモデル優先度(カンマ区切り・上から順に試行、GPT:latest=最新GPTを自動選択、空欄=変更しない) <input name='copilot_model' value='$(ConvertTo-YakuHtml $Settings.copilot_model)' placeholder='GPT:latest,自動'></label>
  <label>Edgeウィンドウサイズ（幅,高さ／noneで無効） <input name='edge_window_size' value='$(ConvertTo-YakuHtml $Settings.edge_window_size)' placeholder='1280,900'></label>
  <label>Edge CDPポート <input type='number' min='1024' max='65535' name='edge_debug_port' value='$(ConvertTo-YakuHtml $Settings.edge_debug_port)'></label>
  <label>タイムアウト秒 <input type='number' min='30' max='1800' name='request_timeout' value='$(ConvertTo-YakuHtml $Settings.request_timeout)'></label>
  <label>ファイル抽出タイムアウト秒 <input type='number' min='60' max='3600' name='extract_timeout_seconds' value='$(ConvertTo-YakuHtml $Settings.extract_timeout_seconds)'></label>
  <label>テキスト翻訳バッチ文字数 <input type='number' min='0' max='20000' name='max_chars_per_batch' value='$(ConvertTo-YakuHtml $Settings.max_chars_per_batch)'></label>
  <label>ファイル翻訳バッチ文字数 <input type='number' min='300' max='20000' name='max_chars_per_batch_file' value='$(ConvertTo-YakuHtml $Settings.max_chars_per_batch_file)'></label>
  <label>用語集プロンプト上限 <input type='number' min='1' max='200' name='glossary_prompt_limit' value='$(ConvertTo-YakuHtml $Settings.glossary_prompt_limit)'></label>
  <label>ファイルアップロード上限MB <input type='number' min='1' max='200' name='file_upload_max_mb' value='$(ConvertTo-YakuHtml $Settings.file_upload_max_mb)'></label>
  <label>出力フォント名（空欄=変更しない） <input name='output_font_name' value='$(ConvertTo-YakuHtml $Settings.output_font_name)' placeholder='Arial'></label>
  <label>最大リトライ <input type='number' min='0' max='10' name='max_retries' value='$(ConvertTo-YakuHtml $Settings.max_retries)'></label>
  <label class='check'><input type='checkbox' name='use_bundled_glossary' value='true' $bundled> glossary.csv を参照</label>
  </div>
  </details>
  <div class='form-actions'><button type='submit'>保存</button></div>
</form>
<div id='settings-result'></div>
"@
}
