. "$PSScriptRoot\BridgeCancellation.ps1"
Invoke-Case Bridge 'AttachmentProgressCancelRelease' {
    $attachment="$sandbox\sample.txt"
    [IO.File]::WriteAllText($attachment,'synthetic')
    Test-BridgeCancellation $attachment
}
