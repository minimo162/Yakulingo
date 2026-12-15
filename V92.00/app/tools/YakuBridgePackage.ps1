function Assert-YakuBridgePackage {
    param($Files, [string]$SourceText)
    $lines = $SourceText.TrimEnd() -split '\r?\n'
    if ($lines.Count -ne 20 -or $lines[0] -cne 'copilot-bridge v0.2.7' -or
        $lines[1] -cne 'commit 7502e4a986f1e5d63fc690f2943a59fba576c473') {
        throw 'PACKAGE_BRIDGE_MISMATCH: SOURCE.txt'
    }
    $hashes = @{}
    foreach ($file in $Files) {
        if ($file.path -like 'app/copilot-bridge/*') { $hashes.Add($file.path, $file.sha256) }
    }
    if (!$hashes.ContainsKey('app/copilot-bridge/SOURCE.txt') -or $hashes.Count -ne 18) {
        throw 'PACKAGE_BRIDGE_MISMATCH: file count'
    }
    foreach ($line in $lines[3..19]) {
        if ($line -cnotmatch '^([A-Za-z0-9-]+\.(?:cs|ps1|js))\t([a-f0-9]{64})$') { throw 'PACKAGE_BRIDGE_MISMATCH: source entry' }
        $path = 'app/copilot-bridge/' + $Matches[1]
        if ($hashes[$path] -ne $Matches[2]) { throw "PACKAGE_BRIDGE_MISMATCH: $path" }
        $hashes.Remove($path)
    }
}
