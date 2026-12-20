Invoke-Case Distribution 'ReleaseHashes' {
    $dist = "$sandbox\dist"
    & "$dev\Build-Release.ps1" -OutputDir $dist
    $zip = 'YakuLingo-v0.0.1.zip'
    $list = 'update-files.txt'
    $manifest = [IO.File]::ReadAllText("$dist\manifest.json") | ConvertFrom-Json
    $sums = [IO.File]::ReadAllLines("$dist\SHA256SUMS.txt")
    Assert-Phase ($sums.Count -eq 3) 'checksum count'
    foreach ($name in $zip,'manifest.json',$list,'SHA256SUMS.txt') {
        $hash = (Get-FileHash "$dist\$name").Hash
        Write-Host "$name $hash"
        if ($name -ne 'SHA256SUMS.txt') { Assert-Phase ($sums -contains "$hash  $name") "wrong checksum for $name" }
    }
    Assert-Phase ($manifest.version -ceq '0.0.1' -and $manifest.asset -ceq $zip -and $manifest.size -eq (Get-Item "$dist\$zip").Length) 'manifest metadata'
    Assert-Phase ($manifest.sha256 -eq (Get-FileHash "$dist\$zip").Hash -and $manifest.updateFilesSha256 -eq (Get-FileHash "$dist\$list").Hash) 'manifest digest'
    $extract = "$sandbox\unzipped"
    Set-Content -LiteralPath "$dist\$zip" -Stream Zone.Identifier -Value ("[ZoneTransfer]" + [Environment]::NewLine + 'ZoneId=3')
    Assert-Phase ((Get-Content "$dist\$zip" -Stream Zone.Identifier) -contains 'ZoneId=3') 'MOTW fixture'
    Unblock-File -LiteralPath "$dist\$zip"
    Assert-Phase (!(Get-Item -LiteralPath "$dist\$zip" -Stream * | Where-Object Stream -eq 'Zone.Identifier')) 'MOTW persists'
    [IO.Compression.ZipFile]::ExtractToDirectory("$dist\$zip",$extract)
    $root = "$extract\YakuLingo-v0.0.1"
    Assert-Phase (@(Get-ChildItem $extract -Force).Count -eq 1 -and !(Test-Path "$root\dev")) 'ZIP structure'
    Assert-DistributionContent $root
    foreach ($required in 'YakuLingo.cmd','app\VERSION','app\Start-YakuLingo.ps1','app\www\index.html','licenses\Figtree-OFL.txt',
        'app\www\fonts\Figtree-Bold.ttf','app\www\fonts\Figtree-Medium.woff2','app\www\fonts\Figtree-Regular.woff2','app\www\fonts\Figtree-SemiBold.woff2') {
        Assert-Phase ((Get-FileHash "$root\$required").Hash -ceq (Get-FileHash "$versionRoot\$required").Hash) "launch asset $required"
    }
    Assert-Phase ((Get-FileHash "$root\app\$list").Hash -eq $manifest.updateFilesSha256) 'embedded list'
    $expected = foreach ($file in Get-ChildItem $root -File -Recurse -Force) {
        if ($file.FullName -eq "$root\app\$list") { continue }
        $rel = $file.FullName.Substring($root.Length+1).Replace('\','/')
        $hash = (Get-FileHash $file.FullName).Hash
        Assert-Phase ($hash -eq (Get-FileHash "$versionRoot\$rel").Hash) "package changed $rel"
        "$hash  $rel"
    }
    Assert-Phase (!(Compare-Object $expected ([IO.File]::ReadAllLines("$dist\$list")))) 'update file set'
    $entry="$root\app\Start-YakuLingo.ps1"
    Set-Content -LiteralPath $entry -Stream Zone.Identifier -Value ("[ZoneTransfer]"+[Environment]::NewLine+'ZoneId=3')
    Assert-Phase ((Get-Content $entry -Stream Zone.Identifier) -contains 'ZoneId=3') 'expanded MOTW'
    Get-ChildItem $root -File -Recurse | Unblock-File
    Assert-Phase (!(Get-Item $entry -Stream * | Where-Object Stream -eq 'Zone.Identifier')) 'expanded file blocked'
    Invoke-TestHost $entry {
        $ready=(Send-TestHttp /api/ready GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($ready.version -ceq '0.0.1') 'release not bootable'
    }
}
foreach ($mode in 'whatIf','create','existing','uploadFailure') {
    Invoke-Case Distribution "Publish-$mode" {
        $dist = "$sandbox\dist"
        & "$dev\Build-Release.ps1" -OutputDir $dist
        $publish = Get-Command "$dev\Publish-PublicUpdate.ps1"
        $reason = ''
        $savedPath = $env:PATH
        try {
            $env:PATH = $PSHOME
            & $publish -OutputDir $dist -GhPath "$dev\tests\MockGh.ps1" -WhatIf:($mode -eq 'whatIf')
        } catch { $reason = $_.Exception.Message } finally { $env:PATH = $savedPath }
        $log = "$sandbox\gh.calls"
        if ($mode -eq 'whatIf') {
            Assert-Phase (!$reason -and !(Test-Path $log)) "WhatIf called gh or failed: $reason"
            return
        }
        $calls = [IO.File]::ReadAllLines($log)
        $assets = "$dist\YakuLingo-v0.0.1.zip $dist\manifest.json $dist\SHA256SUMS.txt $dist\update-files.txt"
        $target = '--repo minimo162/Yakulingo'
        $expected = @("release view v0.0.1 $target --json tagName")
        if ($mode -eq 'create') {
            $expected += "release create v0.0.1 $assets $target --title YakuLingo v0.0.1 --notes v0.0.1 --latest"
        } else {
            $expected += "release upload v0.0.1 $assets $target --clobber"
            if ($mode -eq 'existing') {
                $expected += "release edit v0.0.1 $target --title YakuLingo v0.0.1 --draft=false --prerelease=false --latest"
            }
        }
        $expectedReason = if ($mode -eq 'uploadFailure') { 'upload_failed' } else { '' }
        Assert-Phase ($reason -ceq $expectedReason) "publish error: $reason"
        Assert-Phase (($calls -join '|') -ceq ($expected -join '|')) "unexpected gh calls: $calls"
    }
}
Invoke-Case Distribution 'SharedFolder' {
    $dest="$sandbox\verify-run-upload"
    Assert-Phase ([IO.File]::ReadAllText("$repo\current.txt").Trim() -ceq 'v0.0.1') 'shared version'
    & "$PSHOME\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$repo\New-YakuUploadFolder.ps1" -Destination $dest -SkipEvidenceGate | Out-Null
    Assert-Phase ($LASTEXITCODE -eq 0) 'shared folder build'
    $root="$dest\v0.0.1"
    Assert-Phase ([IO.File]::ReadAllText("$dest\current.txt").Trim() -ceq 'v0.0.1') 'distributed current'
    foreach($excluded in "$root\dev","$dest\V91.60","$dest\V92.00"){
        Assert-Phase (!(Test-Path -LiteralPath $excluded)) 'development or retired version included'
    }
    $manifest=[IO.File]::ReadAllText("$root\manifest.json")|ConvertFrom-Json
    $files=@(Get-ChildItem $root -File -Force -Recurse|Where-Object FullName -ne "$root\manifest.json")
    Assert-Phase ($manifest.build_id -ceq 'v0.0.1' -and $manifest.file_count -eq $files.Count -and $manifest.files.Count -eq $files.Count) 'manifest metadata'
    $entries=@{}
    foreach($item in $manifest.files){$entries.Add($item.path.Replace('/','\'),$item)}
    foreach($file in $files){
        $relative=$file.FullName.Substring($root.Length+1)
        $item=$entries[$relative]
        Assert-Phase ($item -and $item.size -eq $file.Length -and $item.sha256 -eq (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash) "manifest mismatch $relative"
    }
    $ordered=[string[]]@($manifest.files.path)
    [array]::Sort($ordered,[StringComparer]::Ordinal)
    Assert-Phase (($ordered -join '|') -ceq ($manifest.files.path -join '|') -and $manifest.total_bytes -eq ($files | Measure-Object Length -Sum).Sum) 'manifest order or bytes'
    Write-Host ($entries['app\VERSION']|ConvertTo-Json -Compress)
    $local="$sandbox\install"
    $installed=& "$dest\bootstrap.ps1" -SharedRoot $dest -LocalRoot $local -NoLaunch 6>$null
    Assert-Phase ($installed.StartsWith("$local\",[StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath "$installed\app\Start-YakuLingo.ps1")) 'bootstrap local installation'
    Write-Host "build=$($manifest.build_id) verified=$($files.Count) bootstrap=installed"
}
Invoke-Case Distribution 'MissingManifest' {
    $dest="$sandbox\verify-run-missing"
    & "$PSHOME\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$repo\New-YakuUploadFolder.ps1" -Destination $dest -SkipEvidenceGate | Out-Null
    Assert-Phase ($LASTEXITCODE -eq 0) 'shared folder build'
    $manifest="$dest\v0.0.1\manifest.json"
    Assert-Phase (Test-Path -LiteralPath $manifest -PathType Leaf) 'generated manifest missing'
    Remove-Item -LiteralPath $manifest

    $local="$sandbox\install-missing"
    $reason=''
    $out=$null
    try {
        & "$dest\bootstrap.ps1" -SharedRoot $dest -LocalRoot $local -NoLaunch 6>$null | ForEach-Object { $out=$_ }
    } catch { $reason=$_.Exception.Message }
    Assert-Phase ($reason -cmatch 'MANIFEST_MISSING') "unexpected bootstrap error: $reason"
    Assert-Phase ($null -eq $out) 'bootstrap returned a path without a manifest'
    $versions=@(Get-ChildItem -LiteralPath "$local\versions" -Directory -Force)
    Assert-Phase ($versions.Count -eq 0) 'version installed without a manifest'
}
Invoke-Case Distribution 'SkipGateRestricted' {
    $reason=''
    $dest="$sandbox\ordinary"
    try{& "$repo\New-YakuUploadFolder.ps1" -Destination $dest -SkipEvidenceGate}catch{$reason=$_.Exception.Message}
    Assert-Phase ($reason -match 'SKIP_GATE_FORBIDDEN' -and !(Test-Path $dest)) "restricted destination $reason"
}
