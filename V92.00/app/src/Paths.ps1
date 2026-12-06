# Paths.ps1 — %USERPROFILE%\.yakulingo-ps 配下のパス解決とアトミック書込。

function Get-YakuAppRoot {
    # app フォルダ（Start-YakuLingo.ps1 のあるフォルダ）。
    if ($script:YakuAppRoot) { return $script:YakuAppRoot }
    if ($global:YakuAppRoot) { return $global:YakuAppRoot }
    return (Split-Path -Parent $PSScriptRoot)
}

function Set-YakuAppRoot {
    param([Parameter(Mandatory=$true)][string]$Path)
    $script:YakuAppRoot = [IO.Path]::GetFullPath($Path)
    $global:YakuAppRoot = $script:YakuAppRoot
}

function Get-YakuDataDir {
    # YAKULINGO_DATA_DIR はテストが実データを汚さずに実行するための退避先指定（V91.60 互換）。
    $override = [string]$env:YAKULINGO_DATA_DIR
    if (-not [string]::IsNullOrWhiteSpace($override)) { $dir = [IO.Path]::GetFullPath($override) }
    else { $dir = Join-Path ([Environment]::GetFolderPath('UserProfile')) '.yakulingo-ps' }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    return $dir
}

function Get-YakuSubDir {
    param([Parameter(Mandatory=$true)][string]$Name)
    $dir = Join-Path (Get-YakuDataDir) $Name
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    return $dir
}

function Get-YakuJobsDir { return (Get-YakuSubDir 'jobs') }
function Get-YakuStagingDir { return (Get-YakuSubDir 'staging') }
function Get-YakuRuntimeDir { return (Get-YakuSubDir 'runtime') }
function Get-YakuUserGlossaryDir { return (Join-Path (Get-YakuDataDir) 'glossary') }
# V91.60 も同じデータフォルダの config\user_settings.json を別スキーマで使うため、V92.00 は専用ファイルに分ける（互いの設定を上書きしない）。
function Get-YakuUserSettingsPath { return (Join-Path (Get-YakuSubDir 'config') 'user_settings.v92.json') }
function Get-YakuLogPath { return (Join-Path (Get-YakuSubDir 'logs') ('yakulingo_' + (Get-Date).ToString('yyyyMMdd') + '.log')) }

function Get-YakuDefaultOutputDir {
    $docs = [Environment]::GetFolderPath('MyDocuments')
    if ([string]::IsNullOrWhiteSpace($docs)) { $docs = Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Documents' }
    $override = [string]$env:YAKULINGO_FALLBACK_OUTPUT_DIR
    if (-not [string]::IsNullOrWhiteSpace($override)) { $dir = $override } else { $dir = Join-Path $docs 'Yakulingo' }
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    return $dir
}

function Write-YakuLog {
    param([string]$Message, [string]$Level = 'INFO')
    try {
        $line = '{0} [{1}] [{2}] {3}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss.fff'), $Level, [Threading.Thread]::CurrentThread.ManagedThreadId, $Message
        $path = Get-YakuLogPath
        $fs = New-Object IO.FileStream($path, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
        try { $bytes = [Text.Encoding]::UTF8.GetBytes($line + "`r`n"); $fs.Write($bytes, 0, $bytes.Length) } finally { $fs.Dispose() }
    } catch {}
}

function Write-YakuAtomicText {
    # .tmp に書き出してから置き換える。途中で落ちても既存ファイルは壊れない。
    param([Parameter(Mandatory=$true)][string]$Path, [AllowEmptyString()][string]$Text, [switch]$NoBom)
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $tmp = $Path + '.' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.tmp'
    $enc = New-Object Text.UTF8Encoding(-not $NoBom)
    [IO.File]::WriteAllText($tmp, [string]$Text, $enc)
    $attempt = 0
    while ($true) {
        try {
            if (Test-Path -LiteralPath $Path) { [IO.File]::Replace($tmp, $Path, [NullString]::Value) } else { [IO.File]::Move($tmp, $Path) }
            return
        } catch {
            $attempt++
            if ($attempt -ge 10) { try { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } catch {}; throw }
            Start-Sleep -Milliseconds 50
        }
    }
}

function Write-YakuAtomicJson {
    param([Parameter(Mandatory=$true)][string]$Path, [Parameter(Mandatory=$true)]$Object, [int]$Depth = 20)
    Write-YakuAtomicText -Path $Path -Text (ConvertTo-Json -InputObject $Object -Depth $Depth)
}

function Read-YakuJsonFile {
    param([Parameter(Mandatory=$true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    try { return ([IO.File]::ReadAllText($Path) | ConvertFrom-Json) } catch { return $null }
}

function New-YakuSafeFileName {
    param([Parameter(Mandatory=$true)][string]$FileName)
    $name = [IO.Path]::GetFileName($FileName)
    foreach ($ch in [IO.Path]::GetInvalidFileNameChars()) { $name = $name.Replace([string]$ch, '_') }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = 'file' }
    return $name
}

function Get-YakuFileSha256 {
    param([Parameter(Mandatory=$true)][string]$Path)
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        try { return (($sha.ComputeHash($fs) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $sha.Dispose() }
    } finally { $fs.Dispose() }
}

function Copy-YakuSharedReadFile {
    # 原本を Excel が開いたままでも読めるよう FileShare.ReadWrite|Delete で複製する。
    param([Parameter(Mandatory=$true)][string]$Source, [Parameter(Mandatory=$true)][string]$Destination)
    $in = New-Object IO.FileStream($Source, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    try {
        $out = New-Object IO.FileStream($Destination, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $in.CopyTo($out) } finally { $out.Dispose() }
    } finally { $in.Dispose() }
}

function Test-YakuFileLocked {
    # 書込排他で開けなければロック中（Excel が開いている等）。存在しなければ false。
    param([Parameter(Mandatory=$true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    try {
        $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        $fs.Dispose()
        return $false
    } catch [System.IO.IOException] { return $true } catch { return $true }
}

function Test-YakuDirWritable {
    param([Parameter(Mandatory=$true)][string]$Dir)
    if (-not (Test-Path -LiteralPath $Dir -PathType Container)) { return $false }
    $probe = Join-Path $Dir ('.yaku-probe-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    try { [IO.File]::WriteAllText($probe, 'x'); Remove-Item -LiteralPath $probe -Force; return $true } catch { return $false }
}

function Get-YakuIsoNow { return (Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz') }

function ConvertTo-YakuIso {
    param([datetime]$Time)
    return $Time.ToString('yyyy-MM-ddTHH:mm:sszzz')
}

function Remove-YakuStaleWorkDirs {
    # ジョブ／ステージングは最新 10 件または 14 日間を保持する。
    param([int]$Keep = 10, [int]$Days = 14)
    foreach ($root in @((Get-YakuJobsDir), (Get-YakuStagingDir))) {
        $dirs = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)
        $limit = (Get-Date).ToUniversalTime().AddDays(-$Days)
        for ($i = 0; $i -lt $dirs.Count; $i++) {
            if ($i -lt $Keep -and $dirs[$i].LastWriteTimeUtc -ge $limit) { continue }
            try { Remove-Item -LiteralPath $dirs[$i].FullName -Recurse -Force -ErrorAction Stop } catch {}
        }
    }
}
