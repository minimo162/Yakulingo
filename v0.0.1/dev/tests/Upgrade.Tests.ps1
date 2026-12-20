. "$app\src\InAppUpdate.ps1"
Add-Type -Path "$dev\tests\RedirectServer.cs"
Add-Type -Path "$dev\tests\AssetServer.cs"
Invoke-Case Update 'ProductionSource' {
    Assert-Phase ((Get-YakuUpdateBaseUri).AbsoluteUri -ceq 'https://github.com/minimo162/Yakulingo/releases/latest/download/') 'wrong release source'
}
foreach($mode in 'two','three','five','six','external'){
    Invoke-Case Update "Redirect-$mode" {
        $hops=@{two=2;three=3;five=5;six=6;external=6}[$mode]
        $http=[RedirectServer]::new($hops,($mode -eq 'external'))
        $dest="$sandbox\body"
        $reason=''
        $savedPort=$env:YAKU_TEST_PORT
        try{
            $env:YAKU_TEST_PORT=([uri]$http.Origin).Port
            . "$dev\tests\TestUpdateSource.ps1"
            Invoke-YakuUpdateDownloadCore ($http.Origin+'/') $dest 1024 {param($address) New-YakuUpdateRequest $address}
        }catch{$reason=$_.Exception.GetBaseException().Message}
        finally{$env:YAKU_TEST_PORT=$savedPort;$http.Dispose()}
        if($hops -le 5){Assert-Phase (!$reason -and [IO.File]::ReadAllText($dest) -ceq 'OK') "$hops hops"}
        else{
            $expected=if($mode -eq 'six'){'redirect_limit'}else{'update_url'}
            Assert-Phase ($reason -eq $expected -and !(Test-Path $dest)) "redirect $reason"
        }
    }
}
Invoke-Case Update 'ProductionRequest' {
    foreach($address in 'http://github.com/','https://github.com:8443/','https://github.com.example/'){
        $reason=''
        try{$null=[YakuV0.UpdateHttp]::Request($address)}catch{$reason=$_.Exception.GetBaseException().Message}
        Assert-Phase ($reason -ceq 'update_url') "request allowed $address"
    }
}
Invoke-Case Update 'ProxyOnly' {
    $req=[YakuV0.UpdateHttp]::Request('https://github.com/')
    Assert-Phase (!$req.AllowAutoRedirect -and !$req.UseDefaultCredentials -and !$req.Credentials -and $req.Proxy.Credentials -eq [Net.CredentialCache]::DefaultNetworkCredentials) 'request credentials'
}
Invoke-Case Update 'VersionsAndSizes' {
    $blocked=$false
    try{Compare-YakuUpdate '0.0.0' '0.0.1'}catch{$blocked=$_.Exception.Message -eq 'downgrade'}
    Assert-Phase ($blocked -and (Compare-YakuUpdate '0.0.1' '0.0.1') -eq 'current' -and (Compare-YakuUpdate '0.0.10' '0.0.9') -eq 'available') 'version order'
    [YakuV0.UpdateHttp]::CheckSize(64MB,64MB,256MB)
    foreach($size in @(@((64MB+1),64MB,65MB),@(1,1,(256MB+1)))){
        $blocked=$false
        try{[YakuV0.UpdateHttp]::CheckSize($size[0],$size[1],$size[2])}catch{$blocked=$_.Exception.GetBaseException() -is [IO.InvalidDataException]}
        Assert-Phase $blocked 'zip bounds'
    }
}
function Assert-UpdateError($Reply,$Status,$Code){
    $value=$Reply.body|ConvertFrom-Json
    Assert-Phase ($Reply.status -eq $Status -and $value.code -ceq $Code -and @($value.PSObject.Properties).Count -eq 1) "expected $Status $Code got $($Reply.status) $($Reply.body)"
    Write-Host "$Status $Code"
}
Invoke-Case Update 'FailureCodes' {
    foreach($item in @(
        @([Net.WebException]::new('offline'),'update_network'),
        @([Exception]::new('redirect_limit'),'update_url_rejected'),
        @([Exception]::new('invalid_tree'),'update_package_mismatch'),
        @([Exception]::new('UPDATE_BLOCKED_JOB'),'update_failed'),
        @([Exception]::new('confirmation_required'),'update_failed'),
        @([Exception]::new('unknown'),'update_failed')
    )){
        $code=ConvertTo-YakuUpdateFailure $item[0]
        Assert-Phase ($code -is [string] -and $code -ceq $item[1]) "expected classification $($item[1])"
    }
}
Invoke-Case Update 'FailureHttpStatus' {
    . "$app\src\UiHost.ps1"
    Assert-Phase ((ConvertTo-YakuUpdateHttpStatus 'update_failed') -eq 500) 'unexpected failure status'
    Assert-Phase ((ConvertTo-YakuUpdateHttpStatus 'update_network') -eq 503) 'network failure status'
}
foreach($mode in 'install','crash','corrupt','errors'){
    Invoke-Case Update "Upgrade-$mode" {
        $old="$sandbox\install\YakuLingo-v0.0.1"
        $next="$sandbox\build\v0.0.2"
        $dist="$sandbox\release"
        foreach($tree in $old,$next){
            [void][IO.Directory]::CreateDirectory($tree)
            foreach($part in 'app','licenses','YakuLingo.cmd','README.md'){Copy-Item "$versionRoot\$part" $tree -Recurse}
        }
        Copy-Item $dev $next -Recurse
        [IO.File]::WriteAllText("$next\app\VERSION",'0.0.2',[Text.Encoding]::UTF8)
        if($mode -eq 'crash'){[IO.File]::WriteAllText("$next\app\Start-YakuLingo.ps1",'[IO.File]::WriteAllText("$env:TEMP\crashed","failed"); exit 7',[Text.Encoding]::UTF8)}
        & "$next\dev\Build-Release.ps1" -OutputDir $dist
        $previous=@(Get-YakuFileList $old)
        Save-YakuData settings.json '{"unitMode":"bn"}'
        Save-YakuData glossary.tsv ('試験'+[char]9+'Example')
        $files=@("$env:YAKULINGO_V0_DATA_ROOT\settings.json","$env:YAKULINGO_V0_DATA_ROOT\glossary.tsv")
        $original=@((Get-FileHash $files).Hash)
        $pointer="$env:YAKULINGO_V0_DATA_ROOT\active-version.json"
        if($mode -eq 'errors'){
            $http=[AssetServer]::new($dist)
            try{
                Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp "$old\app" -UpdatePort $http.Port -EnableUpdate -Check {
                    $json="$dist\manifest.json"
                    $good=[IO.File]::ReadAllText($json)
                    $checkRoute='/api/update/check'
                    $applyRoute='/api/update/apply'
                    $confirm=@{version='0.0.2';confirm=$true}
                    $http.Redirect=$true
                    Assert-UpdateError (Send-TestHttp $checkRoute POST @{} $headers) 502 update_url_rejected
                    $http.Redirect=$false
                    [IO.File]::WriteAllText($json,'{broken')
                    Assert-UpdateError (Send-TestHttp $checkRoute POST @{} $headers) 502 update_invalid_manifest
                    [IO.File]::WriteAllText($json,$good.Replace('0.0.2','0.0.0'))
                    Assert-UpdateError (Send-TestHttp $checkRoute POST @{} $headers) 409 update_downgrade
                    [IO.File]::WriteAllText($json,$good)
                    $candidate=(Send-TestHttp $checkRoute POST @{} $headers).body|ConvertFrom-Json
                    Assert-Phase ($candidate.status -ceq 'available') 'check recovery'
                    Assert-UpdateError (Send-TestHttp $applyRoute POST @{version='0.0.2';confirm=$false} $headers) 400 confirmation_required
                    $lock=[Threading.Mutex]::new($false,'Local\YakuLingo_v0_Update')
                    $held=$lock.WaitOne(0)
                    try{
                        Assert-Phase $held 'cannot acquire update lock'
                        Assert-UpdateError (Send-TestHttp $applyRoute POST $confirm $headers) 409 update_busy
                    }finally{if($held){$lock.ReleaseMutex()};$lock.Dispose()}
                    [IO.File]::WriteAllText($json,$good.Replace('0.0.2','0.0.3'))
                    Assert-UpdateError (Send-TestHttp $applyRoute POST $confirm $headers) 409 update_version_changed
                    [IO.File]::WriteAllText($json,$good,[Text.Encoding]::UTF8)
                    $null=[IO.Directory]::CreateDirectory("$sandbox\install\YakuLingo-v0.0.2")
                    Assert-UpdateError (Send-TestHttp $applyRoute POST $confirm $headers) 409 update_collision
                    [IO.File]::AppendAllText("$dist\YakuLingo-v0.0.2.zip",'corrupt')
                    Assert-UpdateError (Send-TestHttp $applyRoute POST $confirm $headers) 502 update_package_mismatch
                    $http.Dispose()
                    Assert-UpdateError (Send-TestHttp $applyRoute POST $confirm $headers) 503 update_network
                    Assert-UpdateError (Send-TestHttp $checkRoute POST @{} $headers) 503 update_network
                    Assert-Phase (!(Test-Path $pointer) -and !(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -Force)) 'failed update left state'
                }
            }finally{$http.Dispose()}
            return
        }
        if($mode -eq 'corrupt'){
            [IO.File]::AppendAllText("$dist\YakuLingo-v0.0.2.zip",'invalid')
            $reason=''
            try{Install-YakuPackage $dist $old '0.0.2' -CurrentVersion '0.0.1'}catch{$reason=$_.Exception.Message}
            Assert-Phase ($reason -eq 'checksum_mismatch' -and !(Test-Path $pointer)) 'corrupt package'
        }else{
            $http=[AssetServer]::new($dist)
            try{
                Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp "$old\app" -UpdatePort $http.Port -EnableUpdate -Check {
                    $check=Send-TestHttp /api/update/check POST @{} $headers
                    $candidate=$check.body|ConvertFrom-Json
                    Assert-Phase ($check.status -eq 200 -and $candidate.status -ceq 'available' -and $candidate.version -ceq '0.0.2') "check $($check.body)"
                    $confirm=@{version=$candidate.version;confirm=$true}
                    $apply=Send-TestHttp /api/update/apply POST $confirm $headers
                    Assert-Phase ($apply.status -eq 200 -and ($apply.body|ConvertFrom-Json).status -ceq 'pending') "apply $($apply.body)"
                    $state=[IO.File]::ReadAllText($pointer)|ConvertFrom-Json
                    Assert-Phase ($state.pending -ceq '0.0.2' -and $state.attempts -eq 0 -and $state.previous -ceq '0.0.1') 'pending'
                    Assert-Phase (!(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -Force)) 'download remains'
                    Assert-Phase (Test-Path "$sandbox\install\YakuLingo-v0.0.2\app\VERSION") 'missing sibling'
                    Write-Host "HTTP check=$($candidate.status) pending=$($state.pending) attempts=$($state.attempts) tmp=0"
                }
            }finally{$http.Dispose()}
            $zone=@(Get-ChildItem "$sandbox\install\YakuLingo-v0.0.2" -Recurse -File | Get-Item -Stream * | Where-Object Stream -eq 'Zone.Identifier')
            Assert-Phase (!$zone.Count) 'MOTW'
        }
        $entry="$old\app\Start-YakuLingo.ps1"
        if($mode -eq 'crash'){
            $failed=Start-TestHost $entry
            try{Assert-Phase ($failed.WaitForExit(15000) -and ([IO.File]::ReadAllText($pointer)|ConvertFrom-Json).attempts -eq 1) 'launch attempt'}
            finally{if(!$failed.HasExited){$failed.Kill();$failed.WaitForExit()};$failed.Dispose()}
            $timer=[Diagnostics.Stopwatch]::StartNew()
            while(![IO.File]::Exists("$sandbox\crashed")){
                if($timer.Elapsed.TotalSeconds -gt 10){throw 'new version did not run'}
                Start-Sleep -Milliseconds 50
            }
        }
        Invoke-TestHost $entry -Handoff:($mode -eq 'install') -Check {
            $ready=(Send-TestHttp /api/ready GET $null $headers).body|ConvertFrom-Json
            $expected=if($mode -eq 'install'){'0.0.2'}else{'0.0.1'}
            Assert-Phase ($ready.version -ceq $expected) 'wrong version launched'
            if($mode -ne 'corrupt'){
                $savedState=[IO.File]::ReadAllText($pointer)|ConvertFrom-Json
                Assert-Phase ($savedState.active -ceq $expected) 'not confirmed'
                if($mode -eq 'crash'){Assert-Phase ($savedState.failed -ceq '0.0.2') 'not marked failed'}
            }
            Write-Host "launch $mode -> $expected"
        }
        Assert-Phase (!(Compare-Object $previous @(Get-YakuFileList $old))) 'old version changed'
        Assert-Phase (!(Compare-Object $original @((Get-FileHash $files).Hash))) 'settings changed'
    }
}
