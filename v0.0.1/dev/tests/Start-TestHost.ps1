#requires -Version 5.1
param([Parameter(Mandatory)]$AppRoot,[switch]$NoBrowser,[int]$UpdatePort,[switch]$EnableUpdate)
$ErrorActionPreference='Stop'
if(!$env:YAKULINGO_V0_DATA_ROOT){throw 'missing sandbox'}
. "$AppRoot\src\Launcher.ps1"
if($EnableUpdate){$env:YAKULINGO_V0_PUBLIC_UPDATE='1'}
$env:YAKU_TEST_PORT=[string]$UpdatePort
$context=@{
    Version=[IO.File]::ReadAllText("$AppRoot\VERSION").Trim()
    Root=Split-Path $AppRoot
    AppRoot=$AppRoot
    Transport='mock'
    UpdateModules=@("$AppRoot\src\InAppUpdate.ps1","$PSScriptRoot\TestUpdateSource.ps1")
    CaptureModules=@("$PSScriptRoot\TestCapture.ps1")
    WorkerModules=@("$PSScriptRoot\TestTranslator.ps1")
}
Start-YakuApp $context -NoBrowser:$NoBrowser
