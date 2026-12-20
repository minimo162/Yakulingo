#requires -Version 5.1
[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)][string]$OutputDir,[string]$GhPath='gh')
$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\app\src\InAppUpdate.ps1"
$manifest=Confirm-YakuPackage $OutputDir
$repo='minimo162/Yakulingo'
$tag="v$($manifest.version)"
$title="YakuLingo $tag"
$paths=@($manifest.asset,'manifest.json','SHA256SUMS.txt','update-files.txt' | ForEach-Object {Join-Path $OutputDir $_})
if($PSCmdlet.ShouldProcess("$repo/$tag",'Publish latest release')){
    $null=& $GhPath release view $tag --repo $repo --json tagName
    if($LASTEXITCODE -eq 0){
        & $GhPath release upload $tag @paths --repo $repo --clobber
        if($LASTEXITCODE){throw 'upload_failed'}
        & $GhPath release edit $tag --repo $repo --title $title --draft=false --prerelease=false --latest
        if($LASTEXITCODE){throw 'edit_failed'}
    }else{
        & $GhPath release create $tag @paths --repo $repo --title $title --notes $tag --latest
        if($LASTEXITCODE){throw 'publish_failed'}
    }
}
