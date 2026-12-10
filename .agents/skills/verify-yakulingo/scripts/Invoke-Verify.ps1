#requires -Version 5.1
param([ValidateSet('Fast','Live')][string]$Tier = 'Fast', [string[]]$FeatureIds)
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path "$PSScriptRoot\..\..\..\..").Path
$skill = Split-Path $PSScriptRoot
$key = $Tier.ToLowerInvariant()
$contract = Get-Content -LiteralPath "$skill\contract.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$required = @($contract.requiredFeatures.$key)
if ($FeatureIds -and @(Compare-Object $required @($FeatureIds -split ',')).Count) { exit 60 }
$token = 'verify-run-' + [guid]::NewGuid().ToString('N')
$run = @{
    repo=$repo; skill=$skill; tier=$key; token=$token; start=[datetime]::UtcNow
    version=[IO.File]::ReadAllText("$repo\current.txt").Trim()
    temp=(Join-Path $env:TEMP $token); base=(Join-Path $repo '.verify-evidence')
    shared=(Join-Path $env:USERPROFILE '.agents\skills\assert-evidence\scripts')
    contract=$contract
}
$run.dir = Join-Path $run.base $token
$mutex = $null
$held = $false
$code = 10
try {
    [void][IO.Directory]::CreateDirectory($run.temp)
    [void][IO.Directory]::CreateDirectory($run.dir)
    if ($key -eq 'live') {
        $mutex = [Threading.Mutex]::new($false,'Global\HomeM365CopilotVerifyLock')
        try { $held = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $held = $true }
        if (!$held) { throw 'Live verification already running' }
    }
    & "$PSScriptRoot\steps\02-Doctor.ps1" $run
    if ($LASTEXITCODE -ne 0) { throw 'Doctor blocked verification' }
    $run | Export-Clixml -LiteralPath "$($run.temp)\run.xml"
    $code = 20
    & "$($run.shared)\Invoke-WatchdogProcess.ps1" -FilePath "$PSHOME\powershell.exe" `
        -ArgumentList @('-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',"$PSScriptRoot\Run-Scenario.ps1","$($run.temp)\run.xml") `
        -WorkingDirectory $run.temp -LogDirectory "$($run.temp)\watchdog" -StepName 'scenario' `
        -RunToken $token -StepTimeoutSec $contract.stepTimeoutSec.$key -StallTimeoutSec $contract.stallTimeoutSec.$key
    $code = $LASTEXITCODE
    & "$PSScriptRoot\Collect-Logs.ps1" $run
} catch {
    Write-Output ($_.Exception.GetType().Name + ': verification stopped (code ' + $code + ')')
    if ($code -eq 0) { $code = 60 }
} finally {
    try {
        & "$PSScriptRoot\steps\05-Cleanup.ps1" $run
        if ($code -eq 0) { $code = $LASTEXITCODE }
    } catch {
        if ($code -eq 0) { $code = 50 }
    } finally {
        if ($held) { $mutex.ReleaseMutex() }
        if ($mutex) { $mutex.Dispose() }
    }
}
if ($code -eq 0) {
    try {
        & "$PSScriptRoot\steps\04-Evidence.ps1" $run
        $code = $LASTEXITCODE
    } catch {
        Write-Output $_.Exception.GetType().Name
        $code = 60
    }
}
exit $code
