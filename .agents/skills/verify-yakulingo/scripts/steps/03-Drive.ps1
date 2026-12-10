param($Run)
$env:PYTHONIOENCODING = 'utf-8'
& python -u "$($Run.skill)\scripts\drive.py" $Run.temp $Run.dir $Run.skill $Run.tier $Run.version
$driveCode = $LASTEXITCODE
if (!$Run.process.WaitForExit(12000)) { throw 'Launcher failed to exit after shutdown' }
if ($driveCode) { throw "Browser drive failed ($driveCode)" }
if ($Run.process.ExitCode) { throw "Launcher exit $($Run.process.ExitCode)" }
