Invoke-Case OcrDistribution 'PackagedAssets' {
    $dist="$sandbox\release"
    & "$dev\Build-Release.ps1" -OutputDir $dist
    $manifest=[IO.File]::ReadAllText("$dist\manifest.json")|ConvertFrom-Json
    $zip="$dist\YakuLingo-v0.0.1.zip"
    $list="$dist\update-files.txt"
    $sums=[IO.File]::ReadAllLines("$dist\SHA256SUMS.txt")
    foreach($name in 'YakuLingo-v0.0.1.zip','manifest.json','update-files.txt'){
        Assert-Phase ($sums -contains "$((Get-FileHash "$dist\$name").Hash)  $name") "digest $name"
    }
    Assert-Phase ($manifest.sha256 -eq (Get-FileHash $zip).Hash -and $manifest.updateFilesSha256 -eq (Get-FileHash $list).Hash) 'manifest'
    [IO.Compression.ZipFile]::ExtractToDirectory($zip,"$sandbox\unzip")
    $tree="$sandbox\unzip\YakuLingo-v0.0.1"
    Assert-DistributionContent $tree
    Assert-Phase ((Get-FileHash "$tree\app\update-files.txt").Hash -eq $manifest.updateFilesSha256) 'embedded list'
    $entries=[IO.File]::ReadAllLines($list)
    foreach($asset in 'src/ScreenCapture.cs','src/ScreenCapture.ps1','src/OcrPipeline.ps1','prompts/ocr_translate.txt','www/ocr-ui.js'){
        $path="$tree\app\$asset"
        Assert-Phase ([IO.File]::Exists($path)) "missing $asset"
        $hash=(Get-FileHash $path).Hash
        Assert-Phase ((Get-Item $path).Length -gt 3 -and $hash -eq (Get-FileHash "$app\$asset").Hash -and $entries -contains "$hash  app/$asset") "package mismatch $asset"
    }
}
