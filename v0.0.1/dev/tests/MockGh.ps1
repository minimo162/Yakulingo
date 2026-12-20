$line = $args -join ' '
[IO.File]::AppendAllText("$env:TEMP\gh.calls",$line + [Environment]::NewLine)
if ($args[0] -cne 'release' -or $args[2] -cne 'v0.0.1') { throw 'unexpected gh command' }
if ($args[1] -eq 'view' -and $mode -eq 'create') { exit 1 }
if ($args[1] -eq 'upload' -and $mode -eq 'uploadFailure') { exit 1 }
exit 0
