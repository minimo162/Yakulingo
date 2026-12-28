#requires -Version 5.1
param([switch]$NoBrowser,[ValidateSet('cdp','mock')]$Transport='cdp',[switch]$Selected)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\src\Launcher.ps1"
$context=@{
    Version=[IO.File]::ReadAllText("$PSScriptRoot\VERSION").Trim()
    Root=[IO.Path]::GetDirectoryName($PSScriptRoot)
    AppRoot=$PSScriptRoot
    Transport=$Transport
    UpdateModules=@("$PSScriptRoot\src\InAppUpdate.ps1")
    WorkerModules=@()
}
Start-YakuApp $context -NoBrowser:$NoBrowser -Selected:$Selected
