param($Run)
# Raw process streams stay in the disposable work directory.
foreach ($item in @('app.out.log','app.err.log','watchdog\scenario.out.log','watchdog\scenario.err.log','watchdog\step-timeline.jsonl')) {
    $file = Join-Path $Run.temp $item
    if (!(Test-Path -LiteralPath $file)) { continue }
    $value = Get-Content -LiteralPath $file -Raw -Encoding UTF8
    foreach ($name in 'TEMP','LOCALAPPDATA','USERPROFILE') {
        $path = [Environment]::GetEnvironmentVariable($name)
        foreach ($form in @($path,$path.Replace('\','/'),$path.Replace('\','\\'))) {
            $value = $value -replace [regex]::Escape($form),"%$name%"
        }
    }
    $value = $value -replace '(?i)\b[\w.-]+\.(?:sharepoint|onmicrosoft)\.com\b','<home-tenant>'
    $value = $value -replace '(?i)[\w.%+-]+@[\w.-]+\.[a-z]{2,}','<email>'
    $value = $value -replace 'https?://[^\s"''<>]+','<url>'
    [IO.File]::WriteAllText((Join-Path $Run.dir ($item.Replace('watchdog\',''))),$value,[Text.UTF8Encoding]::new($false))
}
