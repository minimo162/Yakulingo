. "$app\src\InAppUpdate.ps1"
Invoke-Case Update 'ManifestAndEmbeddedList' {
    $dist="$sandbox\dist"
    & "$dev\Build-Release.ps1" -OutputDir $dist
    $json="$dist\manifest.json"
    $manifest=[IO.File]::ReadAllText($json)|ConvertFrom-Json
    $list="$dist\update-files.txt"
    $sums="$dist\SHA256SUMS.txt"
    $lines=[IO.File]::ReadAllLines($sums)
    foreach($change in 'size','sha256','version','list'){
        $candidate=$manifest.PSObject.Copy()
        switch($change){
            'size' {$candidate.size++}
            'sha256' {$candidate.sha256='0'*64}
            'version' {$candidate.version='0.1.0'}
            'list' {
                [IO.File]::AppendAllText($list,('a'*64)+'  extra.txt')
                $candidate.updateFilesSha256=(Get-FileHash $list).Hash
            }
        }
        [IO.File]::WriteAllText($json,($candidate|ConvertTo-Json),[Text.Encoding]::UTF8)
        $newLines=foreach($line in $lines){
            $asset=$line.Substring(66)
            (Get-FileHash "$dist\$asset").Hash+'  '+$asset
        }
        [IO.File]::WriteAllLines($sums,[string[]]$newLines,[Text.Encoding]::UTF8)
        $reason=''
        try{
            $m=Confirm-YakuPackage $dist
            $null=Expand-YakuUpdateZip "$dist\$($m.asset)" $sandbox $m.version $m.updateFilesSha256
        }catch{$reason=$_.Exception.Message}
        $expected=@{size='zip_mismatch';sha256='zip_mismatch';version='invalid_manifest';list='invalid_tree'}
        Assert-Phase ($reason -eq $expected[$change]) "manifest $change $reason"
        Assert-Phase (!(Test-Path "$sandbox\YakuLingo-v0.0.1") -and !(Get-ChildItem $sandbox -Filter '.yaku-upd-*')) 'invalid package installed'
    }
}
Invoke-Case Update 'StaleStage' {
    . "$app\src\Launcher.ps1"
    Set-YakuAppRoot "$sandbox\other\resources\app"
    $leaf='.yaku-upd-'+[guid]::NewGuid().ToString('N')
    $null=[IO.Directory]::CreateDirectory("$sandbox\$leaf")
    $null=[IO.Directory]::CreateDirectory("$sandbox\.yaku-upd-unrelated")
    Save-YakuData update-stage.txt $leaf
    try{Clear-YakuTemporaryFiles -Root "$sandbox\installed"}finally{Set-YakuAppRoot $app}
    Assert-Phase (!(Test-Path "$sandbox\$leaf") -and (Test-Path "$sandbox\.yaku-upd-unrelated")) 'stage ownership'
}
Invoke-Case Update 'Junction' {
    $target=[IO.Directory]::CreateDirectory("$sandbox\target")
    $junction=New-Item -ItemType Junction -Path "$sandbox\link" -Target $target.FullName
    try{
        $reason=''
        try{Assert-YakuPlainPath $junction.FullName}catch{$reason=$_.Exception.Message}
        Assert-Phase ($reason -eq 'reparse_path') 'junction not blocked'
    }finally{[IO.Directory]::Delete($junction.FullName)}
}
Invoke-Case Update 'UpdateMutex' {
    $env:YAKULINGO_V0_PUBLIC_UPDATE='1'
    $lock=[Threading.Mutex]::new($false,'Local\YakuLingo_v0_Update')
    $ps=[powershell]::Create()
    $held=$false
    try{
        $held=$lock.WaitOne(0)
        Assert-Phase $held 'mutex unavailable'
        $null=$ps.AddScript({
            param($module)
            . $module
            function Receive-YakuAsset {throw 'download_attempted'}
            try{Invoke-YakuUpdateApply '0.0.2' -CurrentVersion '0.0.1' -Root (Split-Path $module)}catch{$_.Exception.Message}
        }).AddArgument("$app\src\InAppUpdate.ps1")
        $blocked=$ps.Invoke()
        Assert-Phase ($blocked.Count -eq 1 -and $blocked[0] -eq 'update_busy') 'mutex bypass'
    }finally{if($held){$lock.ReleaseMutex()};$lock.Dispose();$ps.Dispose()}
}
Invoke-Case Guards 'RejectRepoOutput' {
    $reason=''
    try{& "$dev\Build-Release.ps1" -OutputDir $versionRoot}catch{$reason=$_.Exception.Message}
    Assert-Phase ($reason -eq 'output_inside_repository') 'bad output destination'
}
Invoke-Case Text 'BackCheckAndIds' {
    . "$app\src\MaskAndUnits.ps1"
    . "$app\src\Audit.ps1"
    . "$app\src\TextTsvPipeline.ps1"
    $issues=@(Get-YakuBackIssues '出荷しない場合' '出荷する' ja_to_en)
    Assert-Phase ($issues -contains 'negation' -and $issues -contains 'condition') 'lost logic'
    foreach($reply in 'missing','[[ID:1]] one [[ID:1]] two','[[ID:2]] wrong'){
        $reason=''
        try{Read-YakuTranslation $reply}catch{$reason=$_.Exception.Message}
        Assert-Phase ($reason -eq 'invalid_item_ids') 'item frame'
    }
}
