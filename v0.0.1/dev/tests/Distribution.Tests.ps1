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
foreach ($mode in 'stable','unexpected','changed') {
    Invoke-Case Distribution "PublishWhatIf-$mode" {
        $dist = "$sandbox\dist"
        & "$dev\Build-Release.ps1" -OutputDir $dist
        $publish = Get-Command "$dev\Publish-PublicUpdate.ps1"
        foreach ($parameter in 'WhatIf','GhPath','OutputDir') {
            Assert-Phase ($publish.Parameters.ContainsKey($parameter)) "missing $parameter"
        }
        $beforeTag = if ($mode -eq 'unexpected') { 'other' } else { 'allin-one-public' }
        $afterTag = if ($mode -eq 'changed') { 'allin-two-public' } else { $beforeTag }
        $rejected = $false
        $savedPath = $env:PATH
        try {
            $env:PATH = $PSHOME
            & $publish -OutputDir $dist -GhPath "$dev\tests\MockGh.ps1" -WhatIf
        } catch { $rejected = $true } finally { $env:PATH = $savedPath }
        $calls = [IO.File]::ReadAllLines("$sandbox\gh.calls")
        $reads = @($calls -match '^api repos/minimo162/vpack/releases/latest(?: |$)')
        $views = @($calls -match '^release view yakulingo(?: |$)')
        Assert-Phase ($calls.Count -eq ($reads.Count + $views.Count)) 'unexpected gh operation'
        if ($mode -eq 'unexpected') {
            Assert-Phase ($reads.Count -eq 1 -and !$views.Count) 'unexpected latest not blocked'
        } else {
            Assert-Phase ($reads.Count -eq 2 -and $views.Count -eq 1 -and $calls[1] -eq $views[0]) 'latest read order'
        }
        Assert-Phase ($rejected -eq ($mode -ne 'stable')) 'latest protection'
    }
}
