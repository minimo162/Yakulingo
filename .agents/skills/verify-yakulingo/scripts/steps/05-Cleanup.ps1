param($Run)
$leaks = @(Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like "*$($Run.token)*" })
foreach ($leak in $leaks) {
    $current = Get-CimInstance Win32_Process -Filter "ProcessId=$($leak.ProcessId)"
    if ($current -and $current.CreationDate -eq $leak.CreationDate -and $current.CommandLine -like "*$($Run.token)*") {
        Stop-Process -Id $leak.ProcessId -Force
    }
}
$expected = Join-Path ([IO.Path]::GetFullPath($env:TEMP)) $Run.token
if ([IO.Path]::GetFullPath($Run.temp) -ne $expected -or $Run.token -notmatch '^verify-run-[a-f0-9]{32}$') { throw 'Unexpected cleanup target' }
for ($attempt = 0; $attempt -lt 10 -and [IO.Directory]::Exists($expected); $attempt++) {
    try { [IO.Directory]::Delete($expected, $true) }
    catch [IO.IOException] { if ($attempt -eq 9) { throw }; Start-Sleep -Milliseconds 300 }
}
if ($leaks.Count) { exit 50 }
exit 0
