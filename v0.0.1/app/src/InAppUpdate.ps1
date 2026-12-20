. "$PSScriptRoot\Paths.ps1"
if(!('YakuV0.UpdateHttp' -as [type])){
    Add-Type -Path "$PSScriptRoot\UpdateHttp.cs" -ReferencedAssemblies System,System.Core,System.IO.Compression,System.IO.Compression.FileSystem
}
function Test-YakuUpdateUri([uri]$Uri){[YakuV0.UpdateHttp]::Allowed($Uri)}
function Get-YakuFileList([string]$Root){
    $stack=[Collections.Generic.Stack[string]]::new()
    $stack.Push($Root)
    while($stack.Count){
        foreach($item in Get-ChildItem -LiteralPath $stack.Pop() -Force){
            if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'reparse_entry'}
            if($item.PSIsContainer){$stack.Push($item.FullName);continue}
            $relative=$item.FullName.Substring($Root.Length+1).Replace('\','/')
            if($relative -ceq 'app/update-files.txt'){continue}
            if($item.Extension -eq '.exe'){throw 'unexpected_executable'}
            (Get-FileHash -LiteralPath $item.FullName).Hash.ToLowerInvariant()+'  '+$relative
        }
    }
}
function Assert-YakuVersion([string]$Version){
    if($Version -cnotmatch '\A(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\z'){throw 'invalid_version'}
    [void][version]$Version
}
function Assert-YakuTree($Root,$Version,$Digest){
    Assert-YakuPlainPath $Root
    $actual=@(Get-YakuFileList $Root)
    $list="$Root\app\update-files.txt"
    if((Get-FileHash -LiteralPath $list).Hash -ne $Digest -or
       [IO.File]::ReadAllText("$Root\app\VERSION").Trim() -cne $Version -or
       ![IO.File]::Exists("$Root\app\Start-YakuLingo.ps1") -or
       ![IO.File]::Exists("$Root\YakuLingo.cmd") -or
       (Compare-Object $actual ([IO.File]::ReadAllLines($list)) -CaseSensitive)){throw 'invalid_tree'}
}
function Expand-YakuUpdateZip($ZipPath,$Parent,$Version,[Parameter(Mandatory)][ValidatePattern('\A[A-Fa-f0-9]{64}\z')][string]$Digest){
    Assert-YakuVersion $Version
    Assert-YakuPlainPath $Parent
    $name="YakuLingo-v$Version"
    $dest=Join-Path $Parent $name
    Assert-YakuPlainPath $dest
    if(Test-Path -LiteralPath $dest){return @{status='collision'}}
    $stageName='.yaku-upd-'+[guid]::NewGuid().ToString('N')
    $stage=Join-Path $Parent $stageName
    $record=Join-Path (Get-YakuDataDir) 'update-stage.txt'
    Save-YakuData update-stage.txt $stageName
    [void][IO.Directory]::CreateDirectory($stage)
    try{
        Assert-YakuPlainPath $stage
        try{[YakuV0.UpdateHttp]::Extract($ZipPath,$stage,$name)}
        catch{throw [IO.InvalidDataException]::new('invalid_zip',$_.Exception)}
        Assert-YakuTree $stage $Version $Digest
        Get-ChildItem -LiteralPath $stage -Recurse -Force -File | Unblock-File -ErrorAction Stop
        [IO.Directory]::Move($stage,$dest)
        @{status='installed';folder=$dest}
    }finally{
        if([IO.Directory]::Exists($stage)){[IO.Directory]::Delete($stage,$true)}
        [IO.File]::Delete($record)
    }
}
function Read-YakuManifest($File){
    $json=[IO.File]::ReadAllText($File)
    try{
        $m=$json|ConvertFrom-Json -ErrorAction Stop
        Assert-YakuVersion $m.version
    }catch{throw 'invalid_manifest'}
    if($m.asset -cne "YakuLingo-v$($m.version).zip" -or $m.sha256 -notmatch '\A[a-f0-9]{64}\z' -or
       $m.updateFilesSha256 -notmatch '\A[a-f0-9]{64}\z' -or $m.size -isnot [int] -or $m.size -le 0 -or $m.size -gt 100MB){throw 'invalid_manifest'}
    $m
}
function Confirm-YakuPackage($Directory){
    $manifest=Read-YakuManifest "$Directory\manifest.json"
    $sums=[IO.File]::ReadAllLines("$Directory\SHA256SUMS.txt")
    if($sums.Count -ne 3){throw 'invalid_checksums'}
    foreach($file in $manifest.asset,'manifest.json','update-files.txt'){
        $hash=(Get-FileHash -LiteralPath "$Directory\$file").Hash
        if($sums -notcontains "$hash  $file"){throw 'checksum_mismatch'}
        if($file -eq $manifest.asset -and ($manifest.sha256 -ne $hash -or (Get-Item -LiteralPath "$Directory\$file").Length -ne $manifest.size)){throw 'zip_mismatch'}
        if($file -eq 'update-files.txt' -and $manifest.updateFilesSha256 -ne $hash){throw 'list_mismatch'}
    }
    $manifest
}
function Invoke-YakuUpdateDownloadCore([uri]$Uri,$Destination,[long]$Limit,[scriptblock]$Policy){
    for($hop=0;$hop -le 5;$hop++){
        $request=& $Policy $Uri
        $response=$request.GetResponse()
        try{
            if([int]$response.StatusCode -in 301,302,303,307,308){
                $location=$response.Headers['Location']
                if(!$location){throw 'redirect_missing'}
                $Uri=[uri]::new($Uri,$location)
                continue
            }
            if([int]$response.StatusCode -ne 200){throw 'update_http'}
            $file=[IO.File]::Open($Destination,'CreateNew')
            try{[YakuV0.UpdateHttp]::CopyBounded($response.GetResponseStream(),$file,$Limit)}
            finally{$file.Dispose()}
            return
        }finally{$response.Dispose()}
    }
    throw 'redirect_limit'
}
function ConvertTo-YakuUpdateFailure([Exception]$Exception){
    $cause=$Exception.GetBaseException()
    for($inner=$Exception;$inner;$inner=$inner.InnerException){
        if($inner -is [Net.WebException] -or $inner -is [Net.Sockets.SocketException]){
            return 'update_network'
        }
        if($inner.Message -eq 'invalid_zip'){return 'update_package_mismatch'}
    }
    switch($cause.Message){
        'update_disabled' {return 'update_disabled'}
        'update_http' {return 'update_network'}
        'downgrade' {return 'update_downgrade'}
        'invalid_manifest' {return 'update_invalid_manifest'}
        {$_ -in 'update_url','redirect_limit','redirect_missing'} {return 'update_url_rejected'}
        'update_busy' {return 'update_busy'}
        {$_ -in 'invalid_checksums','checksum_mismatch','zip_mismatch','list_mismatch','invalid_tree','size_limit'} {
            return 'update_package_mismatch'
        }
        'version_changed' {return 'update_version_changed'}
        'collision' {return 'update_collision'}
        default {return 'update_failed'}
    }
}
function Get-YakuUpdateBaseUri {
    [uri]'https://github.com/minimo162/Yakulingo/releases/latest/download/'
}
function New-YakuUpdateRequest([uri]$Address){
    [YakuV0.UpdateHttp]::Request($Address)
}
function Receive-YakuAsset($Directory,$Name,$Limit){
    $url=[uri]::new((Get-YakuUpdateBaseUri),$Name)
    Invoke-YakuUpdateDownloadCore $url "$Directory\$Name" $Limit {param($address) New-YakuUpdateRequest $address}
}
function Compare-YakuUpdate($Version,$Current){
    Assert-YakuVersion $Version
    Assert-YakuVersion $Current
    if([version]$Version -lt [version]$Current){throw 'downgrade'}
    if($Version -ceq $Current){return 'current'}
    'available'
}
function Test-YakuUpdateEnabled {
    $env:YAKULINGO_V0_PUBLIC_UPDATE -cne '0'
}
function Invoke-YakuUpdateCheck([Parameter(Mandatory)]$CurrentVersion){
    if(!(Test-YakuUpdateEnabled)){throw 'update_disabled'}
    $dir=[IO.Directory]::CreateDirectory((Join-Path (Get-YakuDataDir) ('tmp\'+[guid]::NewGuid()))).FullName
    try{
        Receive-YakuAsset $dir manifest.json 64KB
        $m=Read-YakuManifest "$dir\manifest.json"
        $status=Compare-YakuUpdate $m.version $CurrentVersion
        @{status=$status;version=$m.version}
    }finally{[IO.Directory]::Delete($dir,$true)}
}
function Install-YakuPackage($Directory,$Root,$ConfirmedVersion,[Parameter(Mandatory)]$CurrentVersion){
    $m=Confirm-YakuPackage $Directory
    if($m.version -cne $ConfirmedVersion -or (Compare-YakuUpdate $m.version $CurrentVersion) -ne 'available'){throw 'version_changed'}
    $result=Expand-YakuUpdateZip "$Directory\$($m.asset)" (Split-Path $Root) $m.version $m.updateFilesSha256
    if($result.status -eq 'collision'){throw 'collision'}
    $oldList="$Root\app\update-files.txt"
    $oldDigest=if([IO.File]::Exists($oldList)){(Get-FileHash $oldList).Hash}else{''}
    $pointer=@{pending=$m.version;attempts=0;digest=$m.updateFilesSha256;previous=$CurrentVersion;previousDigest=$oldDigest}
    Save-YakuData active-version.json ($pointer|ConvertTo-Json -Compress)
    @{status='pending';version=$m.version}
}
function Invoke-YakuUpdateApply($Version,[Parameter(Mandatory)]$CurrentVersion,[Parameter(Mandatory)]$Root){
    if(!(Test-YakuUpdateEnabled)){throw 'update_disabled'}
    $mutex=[Threading.Mutex]::new($false,'Local\YakuLingo_v0_Update')
    $held=$false
    try{
        $held=$mutex.WaitOne(0)
        if(!$held){throw 'update_busy'}
        $dir=[IO.Directory]::CreateDirectory((Join-Path (Get-YakuDataDir) ('tmp\'+[guid]::NewGuid()))).FullName
        try{
            Receive-YakuAsset $dir manifest.json 64KB
            $m=Read-YakuManifest "$dir\manifest.json"
            if($m.version -cne $Version){throw 'version_changed'}
            Receive-YakuAsset $dir SHA256SUMS.txt 4KB
            Receive-YakuAsset $dir update-files.txt 2MB
            Receive-YakuAsset $dir $m.asset 100MB
            Install-YakuPackage $dir $Root $Version -CurrentVersion $CurrentVersion
        }finally{[IO.Directory]::Delete($dir,$true)}
    }finally{
        if($held){$mutex.ReleaseMutex()}
        $mutex.Dispose()
    }
}
