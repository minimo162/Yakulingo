[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$PackagePath)
# V91.60 互換の配布 ZIP 検査に、V92.00 の .cmd/.vbs 純 ASCII 検査と機密ドメイン・認証情報の直書き検査を加えた。
$ErrorActionPreference = 'Stop'
if (!(Test-Path -LiteralPath $PackagePath -PathType Leaf)) { throw "PACKAGE_NOT_FOUND: $PackagePath" }
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $PackagePath).Path)
try {
    $names = @($zip.Entries | ForEach-Object { $_.FullName })
    $escaped = @($names | Where-Object { $_ -match '#U[0-9A-Fa-f]{4}' })
    if ($escaped.Count -gt 0) { throw "PACKAGE_ESCAPED_NAME: $($escaped -join ', ')" }
    $leaked = @($names | Where-Object { $_ -match '(^|[\\/])\.takt([\\/]|$)' -or $_ -match '/user_settings[^/]*$' -or $_ -match '\.(bak|tmp)$' })
    if ($leaked.Count -gt 0) { throw "PACKAGE_FORBIDDEN_FILE: $($leaked -join ', ')" }
    $buildEntry = $zip.Entries | Where-Object { $_.FullName -match '/app/config/build\.txt$' } | Select-Object -First 1
    if (-not $buildEntry) { throw 'PACKAGE_BUILD_MISSING: config/build.txt がありません。' }
    $reader = New-Object IO.StreamReader($buildEntry.Open(), [Text.Encoding]::UTF8, $true)
    try { $build = $reader.ReadToEnd().Trim() } finally { $reader.Dispose() }
    if ([string]::IsNullOrWhiteSpace($build)) { throw 'PACKAGE_BUILD_EMPTY: config/build.txt が空です。' }
    $secretPatterns = @('(?i)[a-z0-9-]+\.sharepoint\.com', '(?i)[a-z0-9-]+-my\.sharepoint\.com', '(?i)password\s*[:=]\s*[''"][^''"]{4,}', '(?i)client_secret', '(?i)Bearer\s+[A-Za-z0-9\-_\.]{20,}', '(?i)AccountKey=', 'C:\\Users\\[A-Za-z0-9._-]+\\')
    foreach ($entry in @($zip.Entries)) {
        $n = $entry.FullName
        if ($n.EndsWith('/')) { continue }
        $check = $n -match '\.ps1$' -or $n -match '/app/prompts/[^/]+\.txt$'
        $bytes = $null
        if ($check -or $n -match '\.(cmd|vbs|ps1|txt|json|js|css|html|cs|csv|tsv|md)$') {
            $s = $entry.Open(); $ms = New-Object IO.MemoryStream
            try { $s.CopyTo($ms) } finally { $s.Dispose() }
            $bytes = $ms.ToArray()
        }
        if ($check) {
            if ($bytes.Length -lt 3 -or $bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) { throw "PACKAGE_UTF8_BOM_MISSING: $n" }
        }
        if ($n -match '\.(cmd|vbs)$' -and $n -notmatch '/app/tools/') {
            foreach ($b in $bytes) { if ($b -gt 0x7F) { throw "PACKAGE_NON_ASCII_LAUNCHER: $n" } }
        }
        if ($null -ne $bytes -and $n -notmatch '/app/tools/Test-YakuPackage\.ps1$' -and $n -notmatch '/app/tools/Invoke-V92Tests\.ps1$') {
            $text = [Text.Encoding]::UTF8.GetString($bytes)
            foreach ($pat in $secretPatterns) { if ([regex]::IsMatch($text, $pat)) { throw "PACKAGE_SECRET_OR_TENANT_URL: $n ($pat)" } }
        }
    }

    $manifestEntry = $zip.Entries | Where-Object { $_.FullName -match '(^|/)manifest\.json$' } | Select-Object -First 1
    if (-not $manifestEntry) { throw 'PACKAGE_MANIFEST_MISSING: manifest.json がありません。New-YakuPackage.ps1 で作成してください。' }
    $reader = New-Object IO.StreamReader($manifestEntry.Open(), [Text.Encoding]::UTF8, $true)
    try { $manifestRaw = $reader.ReadToEnd() } finally { $reader.Dispose() }
    try { $manifest = $manifestRaw | ConvertFrom-Json } catch { throw 'PACKAGE_MANIFEST_INVALID: manifest.json を解析できません。' }
    if ([string]$manifest.build_id -ne $build) { throw "PACKAGE_MANIFEST_BUILD_MISMATCH: manifest=$([string]$manifest.build_id) build.txt=$build" }
    if ([string]$manifest.version -ne $build) { throw "PACKAGE_MANIFEST_VERSION_MISMATCH: manifest=$([string]$manifest.version) build.txt=$build" }

    $prefix = $manifestEntry.FullName.Substring(0, $manifestEntry.FullName.Length - 'manifest.json'.Length)
    $byPath = @{}
    foreach ($entry in @($zip.Entries)) {
        if ($entry.FullName.EndsWith('/')) { continue }
        if ($entry.FullName -eq $manifestEntry.FullName) { continue }
        if (-not $entry.FullName.StartsWith($prefix, [System.StringComparison]::Ordinal)) { throw "PACKAGE_MANIFEST_SCOPE: manifest.json の階層外にファイルがあります: $($entry.FullName)" }
        $byPath[$entry.FullName.Substring($prefix.Length)] = $entry
    }
    . (Join-Path $PSScriptRoot 'YakuBridgePackage.ps1')
    $sourceEntry = $byPath['app/copilot-bridge/SOURCE.txt']
    if (!$sourceEntry) { throw 'PACKAGE_BRIDGE_MISMATCH: SOURCE.txt' }
    $reader = [IO.StreamReader]::new($sourceEntry.Open(), [Text.Encoding]::UTF8, $true)
    try { $sourceText = $reader.ReadToEnd() } finally { $reader.Dispose() }
    Assert-YakuBridgePackage -Files $manifest.files -SourceText $sourceText

    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        foreach ($item in @($manifest.files)) {
            $relative = [string]$item.path
            if (-not $byPath.ContainsKey($relative)) { throw "PACKAGE_MANIFEST_FILE_MISSING: $relative" }
            $entry = $byPath[$relative]
            if ([long]$entry.Length -ne [long]$item.size) { throw "PACKAGE_MANIFEST_SIZE_MISMATCH: $relative manifest=$([long]$item.size) actual=$([long]$entry.Length)" }
            $stream = $entry.Open()
            try { $actual = (($sha.ComputeHash($stream) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $stream.Dispose() }
            if ($actual -ne ([string]$item.sha256).ToLowerInvariant()) { throw "PACKAGE_MANIFEST_HASH_MISMATCH: $relative" }
            $null = $byPath.Remove($relative)
        }
    } finally { $sha.Dispose() }
    if ($byPath.Count -gt 0) { throw "PACKAGE_MANIFEST_UNLISTED: manifest.json に未記載のファイルがあります: $((@($byPath.Keys) | Sort-Object) -join ', ')" }
    if ([int]$manifest.file_count -ne @($manifest.files).Count) { throw "PACKAGE_MANIFEST_COUNT_MISMATCH: file_count=$([int]$manifest.file_count) files=$(@($manifest.files).Count)" }
    Write-Host "PASS: build=$build entries=$($zip.Entries.Count) manifest=$([int]$manifest.file_count) escapedNames=0 UTF8BOM=OK ASCII=OK secrets=0 SHA256=OK" -ForegroundColor Green
} finally { $zip.Dispose() }
