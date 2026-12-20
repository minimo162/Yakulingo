. "$app\src\InAppUpdate.ps1"
function New-UpdateFixture([string]$Variant) {
    $prefix = 'YakuLingo-v0.0.2'
    $path = "$sandbox\update.zip"
    if($Variant -eq 'valid'){
        $root="$sandbox\fixture\$prefix"
        $null=[IO.Directory]::CreateDirectory("$root\app\src")
        [IO.File]::WriteAllText("$root\app\VERSION",'0.0.2',[Text.Encoding]::UTF8)
        [IO.File]::WriteAllText("$root\app\src\Paths.ps1",'# fixture',[Text.Encoding]::UTF8)
        foreach($file in 'YakuLingo.cmd','app\Start-YakuLingo.ps1'){Copy-Item "$versionRoot\$file" "$root\$file"}
        $list="$root\app\update-files.txt"
        [IO.File]::WriteAllLines($list,[string[]]@(Get-YakuFileList $root),[Text.Encoding]::UTF8)
        $archive=[IO.Compression.ZipFile]::Open($path,'Create')
        try{
            foreach($file in Get-ChildItem $root -Recurse -File){
                $entryName=$prefix+'/'+$file.FullName.Substring($root.Length+1).Replace('\','/')
                $null=[IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive,$file.FullName,$entryName)
            }
        }finally{$archive.Dispose()}
        return @{ZipPath=$path;Digest=(Get-FileHash $list).Hash}
    }
    $entries = @("$prefix/app/VERSION","$prefix/app/src/Paths.ps1")
    $entries += @(switch ($Variant) {
        'parent' { "$prefix/../evil.ps1" }
        'absolute' { '/abs.ps1' }
        'drive' { 'C:/abs.ps1' }
        'stream' { "$prefix/app/a.txt:stream" }
        'duplicate' { "$prefix/app/A.txt"; "$prefix/app/a.txt" }
        'backslash' { "$prefix\app\x" }
        'symlink' { "$prefix/app/link" }
        'reparse' { "$prefix/app/junction" }
        'ratio' { "$prefix/app/compressed" }
        'count' { foreach ($i in 1..1999) { "$prefix/app/$i.txt" } }
        default { throw 'unknown ZIP fixture' }
    })
    $archive = [IO.Compression.ZipFile]::Open($path,'Create')
    try {
        foreach ($name in $entries) {
            $entry = $archive.CreateEntry($name)
            if ($name -eq "$prefix/app/link") { $entry.ExternalAttributes = 0xA0000000 }
            if ($name -eq "$prefix/app/junction") { $entry.ExternalAttributes = 0x400 }
            $value = switch ($name) {
                "$prefix/app/VERSION" { '0.0.2' }
                "$prefix/app/src/Paths.ps1" { '# fixture' }
                "$prefix/app/compressed" { 'a' * 65536 }
                default { 'x' }
            }
            $writer = [IO.StreamWriter]::new($entry.Open(),[Text.Encoding]::UTF8)
            try { $writer.WriteLine($value) } finally { $writer.Dispose() }
        }
    } finally { $archive.Dispose() }
    $check = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $last = $check.Entries[-1]
        Assert-Phase ($check.Entries.Count -eq $entries.Count -and $last.FullName -ceq $entries[-1]) "wrong fixture $Variant"
        if ($Variant -eq 'ratio') { Assert-Phase (($last.Length / $last.CompressedLength) -gt 100) 'compression ratio fixture' }
        if ($Variant -eq 'reparse') { Assert-Phase (($last.ExternalAttributes -band 0x400) -ne 0) 'reparse fixture' }
        if ($Variant -eq 'symlink') { Assert-Phase (($last.ExternalAttributes -shr 16 -band 0xF000) -eq 0xA000) 'link fixture' }
        Write-Host "ZIP $Variant entries=$($check.Entries.Count) attributes=$($last.ExternalAttributes) size=$($last.Length)/$($last.CompressedLength)"
    } finally { $check.Dispose() }
    return @{ZipPath=$path;Digest=('0'*64)}
}
Invoke-Case Update 'ValidZip' {
    $zip = New-UpdateFixture valid
    $installed=Expand-YakuUpdateZip @zip -Parent $sandbox -Version '0.0.2'
    Assert-Phase ($installed.status -ceq 'installed') 'valid ZIP was not installed'
    $folder = "$sandbox\YakuLingo-v0.0.2\app"
    Assert-Phase ([IO.File]::ReadAllText("$folder\VERSION").Trim() -ceq '0.0.2') 'wrong sibling version'
    Assert-Phase ([IO.File]::ReadAllText("$folder\src\Paths.ps1").Trim() -ceq '# fixture') 'wrong entry bytes'
}
foreach ($variant in 'parent','absolute','drive','stream','duplicate','backslash','symlink','reparse','ratio','count') {
    Invoke-Case Update "RejectZip-$variant" {
        $zip = New-UpdateFixture $variant
        $expand = Get-Command Expand-YakuUpdateZip -CommandType Function
        $rejected = $false
        try { & $expand @zip -Parent $sandbox -Version '0.0.2' }
        catch [Management.Automation.ParameterBindingException] { throw }
        catch [Management.Automation.CommandNotFoundException] { throw }
        catch [IO.InvalidDataException] { $rejected = $_.Exception.Message -eq 'invalid_zip' }
        Assert-Phase $rejected "accepted $variant"
        $left = @(Get-ChildItem $sandbox -Force | Where-Object { $_.Name -notin 'Local','update.zip' })
        Assert-Phase ($left.Count -eq 0) 'stage, sibling or escaped file left behind'
    }
}
Invoke-Case Update 'RequiredDigest' {
    $zip=New-UpdateFixture valid
    $reason=''
    try{Expand-YakuUpdateZip $zip.ZipPath $sandbox '0.0.2' ('0'*64)}catch{$reason=$_.Exception.Message}
    Assert-Phase ($reason -ceq 'invalid_tree') 'wrong digest accepted'
    $rejected=$false
    try{Expand-YakuUpdateZip $zip.ZipPath $sandbox '0.0.2' -Digest ''}catch [Management.Automation.ParameterBindingException]{$rejected=$true}
    Assert-Phase $rejected 'empty digest'
    $shell=[powershell]::Create()
    try{
        $null=$shell.AddScript({
            param($module,$archive,$parent)
            . $module
            try{Expand-YakuUpdateZip $archive $parent '0.0.2'}
            catch [Management.Automation.ParameterBindingException]{$_.FullyQualifiedErrorId}
        }).AddArgument("$app\src\InAppUpdate.ps1").AddArgument($zip.ZipPath).AddArgument($sandbox)
        $errorIds=$shell.Invoke()
        Assert-Phase ($errorIds.Count -eq 1 -and $errorIds[0] -eq 'MissingMandatoryParameter,Expand-YakuUpdateZip') 'digest optional'
    }finally{$shell.Dispose()}
    Assert-Phase (!(Test-Path "$sandbox\YakuLingo-v0.0.2") -and !(Get-ChildItem $sandbox -Filter '.yaku-upd-*')) 'digest failure left files'
}
Invoke-Case Update 'ExistingSibling' {
    $zip = New-UpdateFixture valid
    $existing = [IO.Directory]::CreateDirectory("$sandbox\YakuLingo-v0.0.2").FullName
    [IO.File]::WriteAllText("$existing\keep.txt",'keep')
    $pointer = "$env:YAKULINGO_V0_DATA_ROOT\active-version.json"
    $result = Expand-YakuUpdateZip @zip -Parent $sandbox -Version '0.0.2'
    Assert-Phase ($result.status -eq 'collision') 'collision not reported'
    Assert-Phase (!(Test-Path $pointer)) 'pointer written'
    Assert-Phase (@(Get-ChildItem $existing -Force).Count -eq 1 -and [IO.File]::ReadAllText("$existing\keep.txt") -ceq 'keep') 'existing folder changed'
}
foreach ($url in 'https://github.com/','https://objects.githubusercontent.com/','https://release-assets.githubusercontent.com/','http://github.com/','https://github.com:8443/','https://evil.example/','https://github.com.example/',('https://test' + '@github.com/'),'http://127.0.0.1/') {
    Invoke-Case Update "Url-$url" {
        $allowed = Test-YakuUpdateUri -Uri ([uri]$url)
        $expected = $url -in 'https://github.com/','https://objects.githubusercontent.com/','https://release-assets.githubusercontent.com/'
        Assert-Phase ($allowed -is [bool] -and $allowed -eq $expected) 'URL policy'
    }
}
Invoke-Case Update 'Disabled-0' {
    . "$app\src\Paths.ps1"
    . "$app\src\InAppUpdate.ps1"
    $env:YAKULINGO_V0_PUBLIC_UPDATE='0'
    $attempts=[Collections.Generic.List[string]]::new()
    function Receive-YakuAsset($Directory,$Name,$Limit){$attempts.Add($Name);throw 'unexpected download'}
    $errorsSeen=@(foreach($operation in 'check','apply'){
        try{
            if($operation -eq 'check'){Invoke-YakuUpdateCheck -CurrentVersion '0.0.1'}
            else{Invoke-YakuUpdateApply '0.0.2' -CurrentVersion '0.0.1' -Root $sandbox}
        }catch{$_.Exception.GetBaseException().Message}
    })
    Assert-Phase (!$attempts.Count -and ($errorsSeen -join ',') -ceq 'update_disabled,update_disabled') "downloads=$($attempts.Count) errors=$errorsSeen"
}
Invoke-Case Update 'DefaultEnabled' {
    . "$app\src\InAppUpdate.ps1"
    Assert-Phase (Test-YakuUpdateEnabled) 'default update disabled'
    foreach($mode in '1','true','false','00'){
        $env:YAKULINGO_V0_PUBLIC_UPDATE=$mode
        Assert-Phase (Test-YakuUpdateEnabled) "unexpected opt-out: $mode"
    }
}
