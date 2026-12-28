#requires -Version 5.1
$ErrorActionPreference='Stop'
if($PSVersionTable.PSVersion.ToString(2) -ne '5.1'){throw 'Requires Windows PowerShell 5.1'}
$root=Split-Path $PSScriptRoot
$encoder=[Text.UTF8Encoding]::new($true,$true)
# Static faces from erikdkennedy/figtree @ 032dfa7fe219ef3a02890d6d3add84eacc9aebfe
$fonts=@{
    'Figtree-Bold.ttf'='71a35e2bd92a05427e2dc9897bab41f8a865800e148238007735b5934508198a'
    'Figtree-Medium.woff2'='da1916212ef66e1ed93cd9fa00a1954874daf92f7ae5a99309e77c35d986a588'
    'Figtree-Regular.woff2'='72de3fc98fde5a540d729ddca05c035e0b0e444c4ee5f4e0a8c30220e4406c93'
    'Figtree-SemiBold.woff2'='b1e611e9d3d8ce9e9695a9af5edb7085087f959fe1dd107846ad9d454dbe7c5e'
}
. "$PSScriptRoot\PdfAssets.ps1"
$pdfAssets=Get-VerifiedPdfAssets $root
$count=0
$scripts=0
# Upstream LF and BOM conventions are pinned byte-for-byte.
$bridgeOriginal=@{
    'ArtifactDirectory.cs'='ab056813728a27558c2554b343764b87a99951283a4c435ca99905eb80b7559b'
    'BridgeApi.ps1'='237d6f7d424823551efec6b22091e6dad2bec2abfdd0bce5153ff453110fcdc1'
    'BridgeJson.cs'='343f2a7095c20c0b05461e6618f5d2548640ac6619f7c3679e89f36fe9e277d7'
    'BridgeMessages.ps1'='68eef77db7a0b06164e3d0aa188b6bc50c23fa2e869956d64d89c75315977ed5'
    'Get-CopilotBridgeEndpoint.ps1'='94b2a9c04b6dae513bf334f8b2a6979fa7e61f4fd3ab5cd269c1abba82bfef24'
}
foreach($file in Get-ChildItem $root -Recurse -File -Force){
    $path=$file.FullName
    if($pdfAssets.ContainsKey($path)){$count++;continue}
    if($file.Extension -eq '.ps1'){
        $errors=$null
        [void][Management.Automation.Language.Parser]::ParseFile($path,[ref]$null,[ref]$errors)
        if($errors){throw "$($file.Name) $errors"}
        $scripts++
    }
    if($file.DirectoryName -eq "$root\app\www\fonts"){
        if((Get-FileHash -LiteralPath $path).Hash -ne $fonts[$file.Name]){throw "Invalid font $path"}
        $fonts.Remove($file.Name)
        $count++
        continue
    }
    $bytes=[IO.File]::ReadAllBytes($path)
    if($file.Name -eq 'YakuLingo.cmd'){
        if($bytes -ge 128){throw 'cmd must be ASCII'}
    } elseif($file.DirectoryName -eq "$root\app\copilot-bridge" -and $bridgeOriginal.ContainsKey($file.Name)){
        if((Get-FileHash $path).Hash -ne $bridgeOriginal[$file.Name]){throw "bridge source changed: $($file.Name)"}
        $count++
        continue
    } elseif($bytes.Length -lt 3 -or [BitConverter]::ToString($bytes,0,3) -ne 'EF-BB-BF'){throw "BOM $($file.Name)"}
    if($encoder.GetString($bytes) -match '(?<!\r)\n|\r(?!\n)'){throw "EOL $($file.Name)"}
    $count++
}
if($fonts.Count -or !(Test-Path -LiteralPath "$root\licenses\Figtree-OFL.txt" -PathType Leaf)){throw 'Missing Figtree assets'}
Write-Host "Encoding PASS files=$count scripts=$scripts"
