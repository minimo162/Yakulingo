#requires -Version 5.1
[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)][string]$OutputDir,[string]$GhPath='gh')
$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\app\src\InAppUpdate.ps1"
$manifest=Confirm-YakuPackage $OutputDir
$repo='minimo162/vpack'
$tag='yakulingo'
$paths=@($manifest.asset,'manifest.json','SHA256SUMS.txt','update-files.txt' | ForEach-Object {Join-Path $OutputDir $_})
function Get-LatestTag {
    $latest=& $GhPath api "repos/$repo/releases/latest" --jq .tag_name
    if($LASTEXITCODE -or $latest -cnotmatch '\Aallin-[\w.-]+-public\z'){throw 'unexpected_latest'}
    $latest
}
$before=Get-LatestTag
$null=& $GhPath release view $tag --repo $repo --json tagName
$exists=$LASTEXITCODE -eq 0
try{
    if($PSCmdlet.ShouldProcess("$repo/$tag",'Publish prerelease --latest=false')){
        if($exists){
            & $GhPath release edit $tag --repo $repo --latest=false --prerelease
            if($LASTEXITCODE){throw 'edit_failed'}
            & $GhPath release upload $tag @paths --repo $repo --clobber
        }else{
            & $GhPath release create $tag @paths --repo $repo --latest=false --prerelease --notes "v$($manifest.version)"
        }
        if($LASTEXITCODE){throw 'publish_failed'}
    }
}finally{if((Get-LatestTag) -cne $before){throw 'latest_changed'}}
