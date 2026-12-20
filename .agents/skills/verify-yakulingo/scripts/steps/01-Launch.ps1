param($Run)
$distribution = Join-Path $Run.temp '配布 テスト (1)\ECM資料英訳ツール'
& "$($Run.repo)\New-YakuUploadFolder.ps1" -SourceRoot $Run.repo -Destination $distribution -SkipEvidenceGate | Out-Null
$files = @(Get-ChildItem -LiteralPath $distribution -Recurse -File -Force)
if (!$files.Count) { throw 'Empty distribution' }
foreach ($file in $files) {
    Set-Content -LiteralPath $file.FullName -Stream Zone.Identifier -Encoding ASCII -Value "[ZoneTransfer]`r`nZoneId=3"
    if ('ZoneId=3' -notin (Get-Content -LiteralPath $file.FullName -Stream Zone.Identifier)) { throw 'ZoneId verification failed' }
}
$Run.distribution = $distribution
$Run.entry = Join-Path $distribution 'YakuLingo起動.cmd'
$Run.manifest = Join-Path $distribution "$($Run.version)\manifest.json"
if (!(Test-Path -LiteralPath $Run.manifest -PathType Leaf)) { throw 'Distribution manifest missing' }
$env:YAKULINGO_NONINTERACTIVE = '1'
$env:YAKULINGO_VERIFY_ROOT = $Run.temp
$env:YAKULINGO_VERIFY_TIER = $Run.tier
$env:YAKULINGO_VERIFY_PROFILE = $Run.liveProfile
$dataRoot = Join-Path $Run.temp 'data'
$env:TEMP = $Run.temp
$env:TMP = $Run.temp
[void][IO.Directory]::CreateDirectory($dataRoot)
$terms = Import-Csv -LiteralPath "$($Run.skill)\fixtures\glossary.csv" -Encoding UTF8 -Header Source,Target,Scope
$lines = @($terms | ForEach-Object { $_.Source + [char]9 + $_.Target })
[IO.File]::WriteAllLines("$dataRoot\glossary.tsv", [string[]]$lines, [Text.Encoding]::UTF8)
[IO.File]::WriteAllText("$dataRoot\settings.json", '{"onboarding":"done","unitMode":"bn"}', [Text.Encoding]::UTF8)
# Environment expansion keeps Japanese paths independent of the console code page.
$env:YAKULINGO_VERIFY_ENTRY = $Run.entry
$Run.process = Start-Process -FilePath $env:ComSpec -ArgumentList '/d /s /c ""%YAKULINGO_VERIFY_ENTRY%""' `
    -WorkingDirectory $Run.temp -WindowStyle Hidden -PassThru `
    -RedirectStandardOutput "$($Run.temp)\app.out.log" -RedirectStandardError "$($Run.temp)\app.err.log"
$deadline = [datetime]::UtcNow.AddSeconds(35)
while (!(Test-Path -LiteralPath "$dataRoot\runtime\server.json")) {
    if ($Run.process.HasExited -or [datetime]::UtcNow -gt $deadline) { throw 'Distributed launcher did not publish a server' }
    Start-Sleep -Milliseconds 200
}
