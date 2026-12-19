Invoke-Case Server 'MissingEdge' {
    . "$app\src\Launcher.ps1"
    $message=''
    try{Get-YakuEdge -InstallRoots @($sandbox)}catch{$message=$_.Exception.Message}
    Assert-Phase ($message -match 'Edge' -and $message -match 'インストール|管理者') 'missing browser guidance'
}
Invoke-Case Server 'LoopbackSession' {
    $tmp=[IO.Directory]::CreateDirectory("$env:YAKULINGO_V0_DATA_ROOT\tmp").FullName
    [IO.File]::WriteAllText("$tmp\stale.bin",'old')
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $listeners=@([Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners()|Where-Object Port -eq $port)
        Assert-Phase ($listeners.Count -eq 1 -and $listeners[0].Address.ToString() -eq '127.0.0.1') 'listener'
        Assert-Phase (!(Test-Path "$tmp\stale.bin")) 'stale file'
        $other=Start-TestHost $Entry
        try{Assert-Phase ($other.WaitForExit(8000) -and $other.ExitCode -eq 0) 'second instance'}
        finally{if(!$other.HasExited){$other.Kill();$other.WaitForExit()};$other.Dispose()}
        foreach($test in @(@('/',401,@{}),@('/?token=bad',403,@{}),@("/?token=$($info.token)",200,@{}),@('/api/ready',401,@{}),@('/api/ready',403,@{'X-Yaku-Session'='wrong'}),@('/api/ready',200,$headers))){
            $reply=Send-TestHttp $test[0] GET $null $test[2]
            Assert-Phase ($reply.status -eq $test[1] -and $reply.cache -match 'no-store') "expected $($test[1]) got $($reply.status)"
        }
        foreach($key in 'Host','Origin','Referer'){
            $bad=$headers.Clone()
            $bad[$key]=if($key -eq 'Host'){"localhost:$port"}else{'http://invalid.example/'}
            Assert-Phase ((Send-TestHttp /api/shutdown POST @{} $bad).status -eq 403) "invalid $key"
        }
        foreach($key in 'Origin','Referer'){
            $missing=$headers.Clone()
            $missing.Remove($key)
            Assert-Phase ((Send-TestHttp /api/shutdown POST @{} $missing).status -eq 403) "missing $key"
        }
        Write-Host '127.0.0.1 root/api=401,403,200 Host,Origin,Referer=403'
        Assert-Phase ((Send-TestHttp /api/update/apply POST @{} $headers).status -eq 400) 'unconfirmed update'
    }
}
Invoke-Case Server 'SettingsRestart' {
    $state=@{}
    $file="$env:YAKULINGO_V0_DATA_ROOT\settings.json"
    [IO.File]::WriteAllText($file,'{"unitMode":"bn"}',[Text.Encoding]::UTF8)
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $state.port=$port
        $initial=(Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($initial.unitMode -ceq 'bn' -and $initial.theme -ceq 'system' -and $initial.preset -ceq 'space' -and $initial.motion -ceq 'on' -and $initial.sidebar -ceq 'wide') 'legacy settings'
        foreach($change in @{theme='dark';preset='iris';motion='off'},@{sidebar='compact'},@{unitMode='oku'}){
            Assert-Phase ((Send-TestHttp /api/settings POST $change $headers).status -eq 200) 'partial settings'
        }
        $before=(Get-FileHash $file).Hash
        foreach($bad in @{theme='neon'},@{text='canary'},@{preset='bad'},@{motion=$true},@{sidebar='invalid'},@{unitMode='wrong'},@{theme='light';result='canary'}){
            Assert-Phase ((Send-TestHttp /api/settings POST $bad $headers).status -eq 400 -and (Get-FileHash $file).Hash -eq $before) 'invalid settings persisted'
        }
        $saved=[IO.File]::ReadAllText($file)|ConvertFrom-Json
        Assert-Phase (!(Compare-Object @('theme','preset','motion','sidebar','unitMode') @($saved.PSObject.Properties.Name))) 'settings fields'
    }
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        Assert-Phase ($state.port -ne $port) 'expected port change'
        $saved=(Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($saved.unitMode -ceq 'oku' -and $saved.theme -ceq 'dark' -and $saved.preset -ceq 'iris' -and $saved.motion -ceq 'off' -and $saved.sidebar -ceq 'compact') 'restart settings'
        Write-Host "settings restart port changed: $($saved.theme) $($saved.preset) $($saved.motion) $($saved.sidebar) $($saved.unitMode)"
    }
}
Invoke-Case Server 'GlossaryAndText' {
    $bundle="$app\data\glossary_merged.tsv"
    $before=(Get-FileHash $bundle).Hash
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $term=@{source='合成語';target='First'}
        $user="$env:YAKULINGO_V0_DATA_ROOT\glossary.tsv"
        foreach($method in 'POST','PUT'){
            if($method -eq 'PUT'){$term.target='Second'}
            Assert-Phase ((Send-TestHttp /api/glossary $method $term $headers).status -eq 200) "glossary $method"
            $list=(Send-TestHttp /api/glossary GET $null $headers).body|ConvertFrom-Json
            Assert-Phase ($list.terms.Count -eq 1 -and $list.terms[0].Target -ceq $term.target -and [IO.File]::ReadAllText($user).Contains($term.target)) 'user glossary'
        }
        $query=@{text='合成語';direction='ja_to_en';style='full';unitMode='oku';back_check=$false}
        $result=(Send-TestHttp /api/translate/text POST $query $headers).body|ConvertFrom-Json
        Assert-Phase ($result.displayText -ceq 'Second') 'glossary not applied'
        $list=(Send-TestHttp /api/glossary DELETE $term $headers).body|ConvertFrom-Json
        Assert-Phase ($list.terms.Count -eq 0 -and (Get-FileHash $bundle).Hash -eq $before) 'glossary delete'
        $deleted=(Send-TestHttp /api/translate/text POST $query $headers).body|ConvertFrom-Json
        Assert-Phase ($deleted.displayText -ceq 'Result') 'removed term still used'
        $null=Send-TestHttp /api/settings POST @{unitMode='bn'} $headers
        Assert-Phase (((Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json).unitMode -eq 'bn') 'settings'
        $request=@{name='synthetic.csv';direction='ja_to_en';unitMode='bn';data=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('営業利益は15億円を超えない,00123'))}
        $start=(Send-TestHttp /api/jobs/file POST $request $headers).body|ConvertFrom-Json
        $watch=[Diagnostics.Stopwatch]::StartNew()
        do{
            $output=(Send-TestHttp "/api/jobs/$($start.id)" GET $null $headers).body|ConvertFrom-Json
            if($watch.Elapsed.TotalSeconds -gt 20){throw 'CSV timeout'}
            if($output.status -eq 'running'){Start-Sleep -Milliseconds 200}
        }while($output.status -eq 'running')
        Assert-Phase ($output.status -eq 'succeeded') "file result $($output.status)"
        $csv=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($output.data))
        Assert-Phase ($csv -ceq 'Operating Profit does not exceed 1.5bn,00123') "file output $csv"
        Assert-Phase (!(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -File -Recurse)) 'temporary output'
        Write-Host "HTTP output $csv"
    }
}
