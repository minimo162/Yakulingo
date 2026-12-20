#requires -Version 5.1
param([Parameter(Mandatory)][string]$OutputDir)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
. "$root\app\src\InAppUpdate.ps1"
& "$PSScriptRoot\Check-Encoding.ps1"
$dir=[IO.Path]::GetFullPath($OutputDir).TrimEnd('\')
$repository=(Split-Path $root)+'\'
if(("$dir\").StartsWith($repository,[StringComparison]::OrdinalIgnoreCase)){throw 'output_inside_repository'}
Assert-YakuPlainPath $dir
[void][IO.Directory]::CreateDirectory($dir)
$version=[IO.File]::ReadAllText("$root\app\VERSION").Trim()
Assert-YakuVersion $version
$name="YakuLingo-v$version"
$stage=Join-Path $dir ([guid]::NewGuid().ToString('N'))
$tree=Join-Path $stage $name
[void][IO.Directory]::CreateDirectory($tree)
try{
    foreach($entry in 'app','licenses','README.md','YakuLingo.cmd'){Copy-Item -LiteralPath "$root\$entry" -Destination $tree -Recurse -Force}
    . "$PSScriptRoot\PdfAssets.ps1"
    $pdfAssets=Get-VerifiedPdfAssets $tree
    $list=@(Get-YakuFileList $tree | Sort-Object)
    foreach($file in Get-ChildItem -LiteralPath $tree -File -Recurse -Force){
        if($pdfAssets.ContainsKey($file.FullName)){continue}
        if($file.DirectoryName -eq "$tree\app\www\fonts"){continue}
        $text=[IO.File]::ReadAllText($file.FullName)
        if($text -match '[a-z]:[\\/]+Users[\\/]+[^\\/%$<{]|\bgh[pousr]_[a-z0-9]{20,}|Bearer\s+[a-z0-9._-]{20,}|[\w.+-]+@[\w.-]+\.[a-z]{2,}\b|https?://[\w.-]+\.sharepoint\.com/' -or
            $text -match ('\b'+[regex]::Escape($env:USERNAME)+'\b')){throw "sensitive_data $($file.Name)"}
    }
    [IO.File]::WriteAllLines("$stage\update-files.txt",[string[]]$list,[Text.Encoding]::UTF8)
    Copy-Item "$stage\update-files.txt" "$tree\app"
    $zip="$stage\$name.zip"
    $archive=[IO.Compression.ZipFile]::Open($zip,'Create')
    try{
        foreach($file in Get-ChildItem $tree -File -Recurse -Force){
            $relative=$file.FullName.Substring($stage.Length+1).Replace('\','/')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive,$file.FullName,$relative)
        }
    }finally{$archive.Dispose()}
    $meta=[ordered]@{version=$version;asset="$name.zip";size=(Get-Item $zip).Length;sha256=(Get-FileHash $zip).Hash;updateFilesSha256=(Get-FileHash "$stage\update-files.txt").Hash}
    [IO.File]::WriteAllText("$stage\manifest.json",($meta|ConvertTo-Json),[Text.Encoding]::UTF8)
    $assets=@("$name.zip",'manifest.json','update-files.txt')
    $lines=foreach($asset in $assets){(Get-FileHash "$stage\$asset").Hash.ToLowerInvariant()+'  '+$asset}
    [IO.File]::WriteAllLines("$stage\SHA256SUMS.txt",[string[]]$lines,[Text.Encoding]::UTF8)
    $null=Confirm-YakuPackage $stage
    foreach($asset in ($assets+'SHA256SUMS.txt')){Publish-YakuFile "$stage\$asset" "$dir\$asset"}
}finally{[IO.Directory]::Delete($stage,$true)}
