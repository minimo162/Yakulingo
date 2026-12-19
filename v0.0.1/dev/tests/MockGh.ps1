$line = $args -join ' '
[IO.File]::AppendAllText("$env:TEMP\gh.calls",$line + [Environment]::NewLine)
if ($line -match '^api repos/minimo162/vpack/releases/latest(?: |$)') {
    $calls = @([IO.File]::ReadAllLines("$env:TEMP\gh.calls") -match '^api ')
    if ($calls.Count -eq 1) { $beforeTag } else { $afterTag }
} elseif ($line -match '^release view yakulingo\b' -and $line -match ' --repo minimo162/vpack(?: |$)') {
    '{"tagName":"yakulingo"}'
} else { throw 'unexpected gh command' }
exit 0
