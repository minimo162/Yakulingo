param($Run)
$doctor = Join-Path $Run.shared 'Test-HomeM365VerifyEnv.ps1'
$Run.free = [Math]::Round([IO.DriveInfo]::new([IO.Path]::GetPathRoot($Run.temp)).AvailableFreeSpace / 1GB,2)
if ($Run.free -lt 15) { exit 10 }
if ($Run.tier -eq 'fast') {
    # The shared offline doctor checks the directory shape even in offline mode.
    $offline = Join-Path $Run.temp 'offline-doctor-profile'
    [void][IO.Directory]::CreateDirectory("$offline\Default")
    [IO.File]::WriteAllText("$offline\Local State",'{}')
    & $doctor -SkipLiveNetwork -MutexName "Local\YakulingoVerifyDoctor_$($Run.token)" -EdgeProfileDir $offline
} else {
    $Run.liveProfile = Join-Path $env:LOCALAPPDATA 'vpack\edge\copilot'
    & $doctor -MutexName 'Global\HomeM365CopilotVerifyLock' -EdgeProfileDir $Run.liveProfile
}
exit $LASTEXITCODE
