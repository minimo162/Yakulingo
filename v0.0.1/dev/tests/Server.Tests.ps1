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
        $stdout="$sandbox\second.txt"
        $other=Start-TestHost $Entry -Stdout $stdout
        try{Assert-Phase ($other.WaitForExit(8000) -and $other.ExitCode -eq 0) 'second instance'}
        finally{if(!$other.HasExited){$other.Kill();$other.WaitForExit()};$other.Dispose()}
        $notice=[IO.File]::ReadAllText($stdout)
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
        Assert-Phase ($notice.Trim().Length -gt 0 -and !$notice.Contains($info.token)) 'second instance guidance'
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
        foreach($bad in @{theme='neon'},@{text='canary'},@{preset='bad'},@{motion=$true},@{sidebar='invalid'},@{unitMode='wrong'},@{theme='light';result='canary'},@{onboarding='maybe'}){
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
function Start-TestTextJob($Query){
    $reply=Send-TestHttp /api/jobs/text POST $Query $headers
    Assert-Phase ($reply.status -eq 200) "text start HTTP $($reply.status)"
    $id=($reply.body|ConvertFrom-Json).id
    Assert-Phase ($id -cmatch '^[a-f0-9]{32}$') 'text job id'
    "/api/jobs/$id"
}
function Wait-TestTranslationJob($Route,$Expected){
    $timer=[Diagnostics.Stopwatch]::StartNew()
    do{
        $result=(Send-TestHttp $Route GET $null $headers).body|ConvertFrom-Json
        if($timer.Elapsed.TotalSeconds -gt 20){throw 'translation timeout'}
        if($result.status -eq 'running'){Start-Sleep -Milliseconds 50}
    }while($result.status -eq 'running')
    Assert-Phase ($result.status -in $Expected) "translation terminal $($result.status)"
    $result
}
Invoke-Case Server 'TextCancellation' {
    $env:YAKU_TEXT_SCENARIO='delay'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $query=@{text='売上 CANCELCANARY';direction='ja_to_en';style='full';unitMode='oku';back_check=$false}
        $route=Start-TestTextJob $query
        Assert-Phase ((Send-TestHttp /api/jobs/text POST $query $headers).status -eq 409) 'concurrent text'
        Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel route'
        $null=Wait-TestTranslationJob $route cancelled
        $query.text='Sales'
        $retry=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
        Assert-Phase ($retry.displayText -ceq 'Sales') 'retry after cancel'
    }
}
Invoke-Case Server 'TextValidation' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $query=@{text='売上';direction='ja_to_en';style='full';unitMode='oku';back_check=$false}
        Assert-Phase ((Send-TestHttp /api/translate/text POST $query $headers).status -eq 404) 'retired text route'
        foreach($entry in (@{text=' ';direction='bad';style='bad';unitMode='bad';back_check='false'}).GetEnumerator()){
            $bad=$query.Clone()
            $bad[$entry.Key]=$entry.Value
            Assert-Phase ((Send-TestHttp /api/jobs/text POST $bad $headers).status -eq 400) "text validation $($entry.Key)"
        }
        $query.review='true'
        Assert-Phase ((Send-TestHttp /api/jobs/text POST $query $headers).status -eq 400) 'review type'
        $query.review=$true
        $query.back_check=$true
        Assert-Phase ((Send-TestHttp /api/jobs/text POST $query $headers).status -eq 400) 'conflicting checks'
    }
}
Invoke-Case Server 'InitialTheme' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        foreach($choice in 'dark','system','light'){
            $reply=Send-TestHttp /api/settings POST @{theme=$choice;preset='iris'} $headers
            Assert-Phase ($reply.status -eq 200) 'save theme'
            $html=(Send-TestHttp "/?token=$($info.token)" GET $null @{}).body
            $tag=[regex]::Match($html,'<html\b[^>]*>').Value
            Assert-Phase ($tag.Contains('data-theme="'+$choice+'"') -and $tag.Contains('data-preset="iris"')) "first paint $choice iris"
        }
    }
}
Invoke-Case Server 'GlossaryErrors' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $term=@{source='合成語';target='First'}
        Assert-Phase ((Send-TestHttp /api/glossary POST $term $headers).status -eq 200) 'seed term'
        foreach($code in 'term_conflict','invalid_term','invalid_glossary'){
            if($code -eq 'invalid_term'){$term.source=' '}
            if($code -eq 'invalid_glossary'){
                [IO.File]::WriteAllText("$env:YAKULINGO_V0_DATA_ROOT\glossary.tsv",'broken',[Text.Encoding]::UTF8)
                $reply=Send-TestHttp /api/glossary GET $null $headers
            }else{$reply=Send-TestHttp /api/glossary POST $term $headers}
            Assert-Phase ($reply.status -eq 400 -and ($reply.body|ConvertFrom-Json).code -ceq $code) "glossary $code HTTP $($reply.status)"
        }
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
        $result=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
        Assert-Phase ($result.displayText -ceq 'Second') 'glossary not applied'
        $list=(Send-TestHttp /api/glossary DELETE $term $headers).body|ConvertFrom-Json
        Assert-Phase ($list.terms.Count -eq 0 -and (Get-FileHash $bundle).Hash -eq $before) 'glossary delete'
        $deleted=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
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
        $request.style='invalid'
        Assert-Phase ((Send-TestHttp /api/jobs/file POST $request $headers).status -eq 400) 'invalid file style'
        $request.style='brief'
        $start=(Send-TestHttp /api/jobs/file POST $request $headers).body|ConvertFrom-Json
        $brief=Wait-TestTranslationJob "/api/jobs/$($start.id)" succeeded
        $short=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($brief.data))
        Assert-Phase ($short -ceq 'OP does not exceed 1.5bn,00123') "brief file $short"
        Write-Host "HTTP brief $short"
    }
}
Invoke-Case Server 'UpdatesDisabled' {
    $env:YAKULINGO_V0_PUBLIC_UPDATE='0'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $failed=@(foreach($action in 'check','apply'){
            $response=Send-TestHttp "/api/update/$action" POST @{confirm=$true;version='0.0.2'} $headers
            Write-Host "$action HTTP $($response.status) $($response.body)"
            if($response.status -ne 403 -or ($response.body|ConvertFrom-Json).code -cne 'update_disabled'){$action}
        })
        Assert-Phase (!$failed.Count) "update routes: $failed"
        Assert-Phase ($false -eq ((Send-TestHttp /api/ready GET $null $headers).body|ConvertFrom-Json).updateEnabled) 'ready update flag'
    }
}
Invoke-Case Server 'UpdateConfirmation' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        Assert-Phase ($true -eq ((Send-TestHttp /api/ready GET $null $headers).body|ConvertFrom-Json).updateEnabled) 'default ready update flag'
        Assert-Phase ((Send-TestHttp /api/update/apply POST @{} $headers).status -eq 400) 'unconfirmed update'
    }
}
Invoke-Case Server 'WorkerFailureCodes' {
    . "$app\src\UiHost.ps1"
    $wrong=@(foreach($reason in 'limit_reached','model_limit','security_check','service_busy','timeout','stall_timeout',
        'cdp_disconnected','model_unavailable','upload_failed','truncated','translation_audit','invalid_item_ids',
        'pass2_issues','signin_required','cancelled','invalid_ocr_output','refused','incomplete','cdp_error','chat_not_ready',
        'profile_in_use','edge_missing','input_failed','send_failed','shorten_logic','shorten_audit','ERR_NUMERIC_MASK_LEAK:pass1','unknown'){
        $shell=[powershell]::Create()
        $null=$shell.AddScript({param($failure) throw $failure}).AddArgument($reason)
        $result=Complete-YakuWorker @{shell=$shell;task=$shell.BeginInvoke();state=@{}}
        $expected=switch($reason){unknown{'translation_failed'} 'ERR_NUMERIC_MASK_LEAK:pass1'{'numeric_mask_leak'} default{$reason}}
        if($result.code -cne $expected -or $result.status -cne $expected){$reason}
    })
    Assert-Phase (!$wrong.Count) "misclassified: $wrong"
}
foreach($sample in @(
    @('Syntax','{bad'),@('Array','[]'),@('Singleton','[{"unitMode":"bn"}]'),@('String','"x"'),@('Null','null'),
    @('Unknown','{"foo":"x"}'),@('Invalid','{"theme":"pink"}'),@('Mixed','{"unitMode":"bn","foo":"x","theme":"pink"}'),
    @('Locked','{bad')
)){
    Invoke-Case Server "Recover-$($sample[0])" {
        $folder=$env:YAKULINGO_V0_DATA_ROOT
        $file="$folder\settings.json"
        [IO.File]::WriteAllText($file,$sample[1],[Text.Encoding]::UTF8)
        $hash=(Get-FileHash $file).Hash
        $locked=$sample[0] -eq 'Locked'
        $mixed=$sample[0] -eq 'Mixed'
        Invoke-TestHost "$app\Start-YakuLingo.ps1" {
            if($locked){
                $original=Get-Acl -LiteralPath $folder
                $acl=Get-Acl -LiteralPath $folder
                $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new(
                    [Security.Principal.WindowsIdentity]::GetCurrent().User,'CreateFiles','Deny'))
                $stream=[IO.File]::Open($file,'Open','Read','Read')
            }
            try{
                if($locked){Set-Acl -LiteralPath $folder -AclObject $acl}
                $page=Send-TestHttp "/?token=$($info.token)" GET $null @{}
                $get=Send-TestHttp /api/settings GET $null $headers
                Write-Host "root=$($page.status) settings=$($get.status) $($get.body)"
                Assert-Phase ($page.status -eq 200 -and $page.body -match '<html' -and $get.status -eq 200) 'startup recovery'
                $settings=$get.body|ConvertFrom-Json
                $unit=if($mixed){'bn'}else{'oku'}
                Assert-Phase ($settings.theme -ceq 'system' -and $settings.unitMode -ceq $unit -and $settings.ocrConfirm -ceq 'on') 'recovered values'
                if($locked){
                    $ready=(Send-TestHttp /api/ready GET $null $headers).body|ConvertFrom-Json
                    $post=Send-TestHttp /api/settings POST @{theme='dark'} $headers
                    Assert-Phase ($ready.settingsNotice -ceq 'settings_recovery_failed' -and $post.status -eq 409 -and ($post.body|ConvertFrom-Json).code -ceq 'settings_locked') 'missing recovery notice or lock'
                    Assert-Phase ((Get-FileHash $file).Hash -eq $hash) 'original overwritten'
                    Write-Host "locked notice=$($ready.settingsNotice) POST=$($post.status) $($post.body) original unchanged"
                }else{
                    $copies=@(Get-ChildItem $folder -Filter 'settings.json.corrupt-*')
                    Assert-Phase ($copies.Count -eq 1 -and $copies[0].Name -match '^settings\.json\.corrupt-\d{8}-\d{6}(-\d+)?$' -and (Get-FileHash $copies[0].FullName).Hash -eq $hash) 'quarantine bytes'
                    Write-Host "quarantine=$($copies[0].Name) original=$([IO.File]::ReadAllText($copies[0].FullName))"
                    if($mixed){
                        $saved=[IO.File]::ReadAllText($file)|ConvertFrom-Json
                        Assert-Phase ($saved.unitMode -ceq 'bn' -and @($saved.PSObject.Properties).Count -eq 1) 'invalid keys persisted'
                    }
                }
            }finally{
                if($locked){$stream.Dispose();Set-Acl -LiteralPath $folder -AclObject $original}
            }
        }
        if($locked){
            Assert-Phase ([bool](Get-ChildItem $sandbox -Filter '*.err'|Select-String -SimpleMatch 'settings_recovery_failed')) 'recovery warning'
        }
    }
}
Invoke-Case Server 'CsvWorkerBatch' {
    $env:YAKU_TEXT_SCENARIO='csv-batch'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $request=@{name='batch.csv';direction='ja_to_en';unitMode='oku';data=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('甲試験,乙試験'))}
        $start=(Send-TestHttp /api/jobs/file POST $request $headers).body|ConvertFrom-Json
        $output=Wait-TestTranslationJob "/api/jobs/$($start.id)" succeeded
        Assert-Phase ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($output.data)) -ceq 'First,Second') 'worker batch mapping'
    }
}
Invoke-Case Server 'QuarantineCollision' {
    . "$app\src\Paths.ps1"
    . "$app\src\UiHost.ps1"
    $file="$env:YAKULINGO_V0_DATA_ROOT\settings.json"
    [IO.File]::WriteAllText($file,'{bad')
    $start=Get-Date
    $existing=0..30|ForEach-Object {
        $path=$file+'.corrupt-'+$start.AddSeconds($_).ToString('yyyyMMdd-HHmmss')
        [IO.File]::WriteAllText($path,'preserved')
        $path
    }
    $settings=Get-YakuSettings $app $null
    $copies=@(Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -Filter 'settings.json.corrupt-*-2')
    Assert-Phase ($settings.theme -ceq 'system' -and $copies.Count -eq 1 -and [IO.File]::ReadAllText($copies[0].FullName) -ceq '{bad') 'missing collision suffix'
    foreach($path in $existing){Assert-Phase ([IO.File]::ReadAllText($path) -ceq 'preserved') 'quarantine overwritten'}
}
Invoke-Case Server 'StoredSettingsUnlock' {
    . "$app\src\Paths.ps1"
    . "$app\src\UiHost.ps1"
    $file="$env:YAKULINGO_V0_DATA_ROOT\settings.json"
    [IO.File]::WriteAllText($file,'{bad')
    $lock=[IO.File]::Open($file,'Open','Read','None')
    try{
        $stored=Read-YakuStoredSettings
        Assert-Phase ($script:YakuSettingsNotice -eq 'settings_recovery_failed' -and !@($stored.PSObject.Properties).Count) 'read lock'
    }finally{$lock.Dispose()}
    $settings=Get-YakuSettings $app ([pscustomobject]@{onboarding='done';ocrConfirm='off'})
    $saved=Read-YakuStoredSettings
    Assert-Phase ($saved.onboarding -eq 'done' -and $settings.ocrConfirm -eq 'off' -and $script:YakuSettingsNotice -eq 'settings_recovered') 'recovery after unlock'
}

function Wait-TestBridge($Expected,$Seconds){
    $null=Send-TestHttp /api/ready GET $null $headers
    $timer=[Diagnostics.Stopwatch]::StartNew()
    do{
        $bridge=(Send-TestHttp /api/bridge GET $null $headers).body | ConvertFrom-Json
        if($bridge.state -eq $Expected){return}
        Start-Sleep -Milliseconds 100
    }while($timer.Elapsed.TotalSeconds -lt $Seconds)
    throw "bridge $($bridge.state) $($bridge.code)"
}
Invoke-Case Server 'PrewarmLifecycle' {
    $env:COPILOT_BRIDGE_MOCK_SCENARIO='echo-input'
    $dir="$env:YAKULINGO_V0_DATA_ROOT\bridge\state"
    $ids=@{}
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        Wait-TestBridge ready 20
        $info=[IO.File]::ReadAllText("$dir\bridge.json") | ConvertFrom-Json
        Assert-Phase ($info.version -ceq '0.4.1' -and $info.clientName -ceq 'YakuLingo' -and $info.resident -eq $false) 'bridge metadata'
        $ids.hostId=$info.pid
        Register-TestProcess $ids.hostId
        $ids.child=(Get-Content "$dir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json | Where-Object op -eq child).childPid
        Register-TestProcess $ids.child
        foreach($i in 1,2){
            $route=Start-TestTextJob @{text='売上';direction='ja_to_en';style='full';unitMode='oku';back_check=$false}
            $null=Wait-TestTranslationJob $route @('succeeded','translation_failed','incomplete','invalid_item_ids')
            Assert-Phase (([IO.File]::ReadAllText("$dir\bridge.json") | ConvertFrom-Json).pid -eq $ids.hostId) 'bridge restarted'
        }
        Assert-Phase (@(Get-Content "$dir\mock-events.jsonl" -Encoding UTF8 | ConvertFrom-Json | Where-Object op -eq child).Count -eq 1) 'child count'
    }
    Assert-Phase (!(Get-Process -Id $ids.hostId,$ids.child -ErrorAction SilentlyContinue) -and !(Test-Path "$dir\bridge.json") -and !(Test-Path "$dir\bridge.token")) 'prewarm cleanup'
}
Invoke-Case Server 'BridgeStatus' {
    $env:YAKU_BRIDGE_SCENARIO='signin_required'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        Assert-Phase ((Send-TestHttp /api/bridge GET $null @{}).status -eq 401) 'bridge authentication'
        Wait-TestBridge signin_required 10
        $query=@{text='売上';direction='ja_to_en';style='full';unitMode='oku';back_check=$false}
        $null=Wait-TestTranslationJob (Start-TestTextJob $query) signin_required
        Assert-Phase ((Send-TestHttp /api/signin POST @{} $headers).status -eq 200) 'sign in'
        Assert-Phase (((Send-TestHttp /api/bridge GET $null $headers).body | ConvertFrom-Json).state -eq 'ready') 'signed in'
        $null=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
    }
}
Invoke-Case Server 'TextPreview' {
    $env:YAKU_TEXT_SCENARIO='back-delay'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $query=@{text='売上';direction='ja_to_en';style='full';unitMode='oku';back_check=$true}
        foreach($cancel in $false,$true){
            $route=Start-TestTextJob $query
            $timer=[Diagnostics.Stopwatch]::StartNew()
            do{
                Start-Sleep -Milliseconds 50
                $tick=(Send-TestHttp $route GET $null $headers).body | ConvertFrom-Json
                Assert-Phase ($tick.status -eq 'running' -and $timer.Elapsed.TotalSeconds -lt 10) 'preview timeout'
            }while(!$tick.PSObject.Properties['preview'])
            Assert-Phase ($tick.step -eq 'back_check' -and $tick.preview.displayText -ceq 'Revenue') "preview content $($tick.step) $($tick.preview.displayText)"
            if($cancel){
                $null=Send-TestHttp "$route/cancel" POST @{} $headers
                $null=Wait-TestTranslationJob $route cancelled
                $route=Start-TestTextJob $query
            }
            [IO.File]::WriteAllText("$env:TEMP\release",'')
            $done=Wait-TestTranslationJob $route succeeded
            Assert-Phase ($done.displayText -ceq $tick.preview.displayText) 'preview mismatch'
            if(!$cancel){[IO.File]::Move("$env:TEMP\release","$env:TEMP\released")}
        }
    }
}
Invoke-Case Server 'BackCheckOnDemand' {
    $env:YAKU_TEXT_SCENARIO='back-delay'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        function Start-TestBackJob($ReviewId){
            $response=Send-TestHttp /api/jobs/backcheck POST @{id=$ReviewId} $headers
            Assert-Phase ($response.status -eq 200) "back HTTP $($response.status)"
            $jobId=($response.body|ConvertFrom-Json).id
            Assert-Phase ($jobId -cmatch '^[a-f0-9]{32}$' -and $jobId -ne $ReviewId) 'back job id'
            "/api/jobs/$jobId"
        }
        function Assert-TestExpired($ReviewId){
            $response=Send-TestHttp /api/jobs/backcheck POST @{id=$ReviewId} $headers
            Assert-Phase ($response.status -eq 409 -and ($response.body|ConvertFrom-Json).code -eq 'review_expired') 'expired review'
        }
        $marker=[guid]::NewGuid().ToString('N')
        $query=@{text="営業利益は15億円を超えない YAKU-CANARY-$marker";direction='ja_to_en';style='full';unitMode='oku';back_check=$false;review=$true}
        $route=Start-TestTextJob $query
        $timer=[Diagnostics.Stopwatch]::StartNew()
        do{
            Start-Sleep -Milliseconds 50
            $raw=(Send-TestHttp $route GET $null $headers).body
            $r=$raw|ConvertFrom-Json
            Assert-Phase ($timer.Elapsed.TotalSeconds -lt 10) 'automatic back turn'
        }while($r.status -eq 'running')
        $id=$r.reviewId
        Assert-Phase ($r.status -eq 'succeeded' -and $route -ceq "/api/jobs/$id" -and $r.displayText -match 'Operating Profit.*not.*15 oku' -and $r.displayText.Contains($marker)) 'review translation'
        Assert-Phase ($r.backCheck.text -ceq '' -and $r.logicCheck.issues.Count -eq 0) 'initial review'
        Assert-Phase ($raw -notmatch '⟦#|reviewContext|"map"|"masked"') 'context in JSON'
        $route=Start-TestBackJob $id
        $timer.Restart()
        do{
            Start-Sleep -Milliseconds 50
            $tick=(Send-TestHttp $route GET $null $headers).body|ConvertFrom-Json
            Assert-Phase ($tick.status -eq 'running' -and $timer.Elapsed.TotalSeconds -lt 10) 'back step timeout'
        }while(!$tick.PSObject.Properties['step'] -or $tick.step -ne 'back_check')
        Assert-Phase ((Send-TestHttp /api/jobs/text POST $query $headers).status -eq 409) 'busy back'
        $null=Send-TestHttp "$route/cancel" POST @{} $headers
        $null=Wait-TestTranslationJob $route cancelled
        $route=Start-TestBackJob $id
        [IO.File]::WriteAllText("$env:TEMP\release",'')
        $check=(Wait-TestTranslationJob $route succeeded).backCheck
        Assert-Phase ($check.text -match '営業利益' -and $check.text -match '15' -and $check.text -match '超えない' -and !$check.issues.Count) 'retry content'
        $query.Remove('review')
        $query.text='売上'
        $r=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
        Assert-Phase (!$r.PSObject.Properties['logicCheck'] -and !$r.PSObject.Properties['reviewId']) 'legacy text response'
        $null=Wait-TestTranslationJob (Start-TestBackJob $id) succeeded
        foreach($bad in @{id='x'},@{id=123},@{}){
            Assert-Phase ((Send-TestHttp /api/jobs/backcheck POST $bad $headers).status -eq 400) 'bad review id'
        }
        Assert-TestExpired ([guid]::NewGuid().ToString('N'))
        $query.review=$true
        $query.text='Sales'
        $r=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
        Assert-Phase ($r.PSObject.Properties['reviewId'] -and $null -eq $r.reviewId) 'pass id'
        Assert-TestExpired $id
        $query.text='在庫がない場合は出荷しない'
        $r=Wait-TestTranslationJob (Start-TestTextJob $query) succeeded
        Assert-Phase (($r.logicCheck.issues -join ',') -ceq 'negation,condition') 'direct issues'
        $check=(Wait-TestTranslationJob (Start-TestBackJob $r.reviewId) succeeded).backCheck
        Assert-Phase (($check.issues -join ',') -ceq 'negation,condition') 'back issues'
        foreach($file in Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -Recurse -File -Force){
            $bytes=[IO.File]::ReadAllBytes($file.FullName)
            foreach($encoding in [Text.Encoding]::UTF8,[Text.Encoding]::Unicode,[Text.Encoding]::BigEndianUnicode){
                Assert-Phase (($encoding.GetString($bytes) -replace '[\s-]','') -notmatch $marker) 'review persisted'
            }
        }
    }
}

Invoke-Case Server 'CustomThemes' {
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $defaults=(Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($defaults.uiLang -ceq 'ja' -and $defaults.trayResident -ceq 'off') 'language/tray defaults'
        foreach($bad in @{uiLang='fr'},@{trayResident=$true},@{preset='custom:123456789abc"'}){
            Assert-Phase ((Send-TestHttp /api/settings POST $bad $headers).status -eq 400) 'unsafe setting'
        }
        $badHeaders=$headers.Clone()
        $badHeaders.Remove('X-Yaku-Session')
        foreach($route in '/api/window/open','/api/themes'){
            Assert-Phase ((Send-TestHttp $route POST @{} $badHeaders).status -eq 401) 'unauthenticated operation'
        }
        $theme=@{name='Ocean';hue=360;accentHue=0;surface='vivid';extra='ignored'}
        $made=(Send-TestHttp /api/themes POST $theme $headers).body|ConvertFrom-Json
        Assert-Phase ($made.id -cmatch '^custom:[a-f0-9]{12}$' -and $made.themes.Count -eq 1) 'theme not created'
        $file="$env:YAKULINGO_V0_DATA_ROOT\custom_themes.json"
        $stored=[IO.File]::ReadAllText($file)|ConvertFrom-Json
        Assert-Phase (!(Compare-Object @('id','name','hue','accentHue','surface') @($stored.themes[0].PSObject.Properties.Name))) 'theme persistence fields'
        $theme.id=$made.id
        $theme.surface='neutral'
        Assert-Phase (((Send-TestHttp /api/themes PUT $theme $headers).body|ConvertFrom-Json).themes[0].surface -ceq 'neutral') 'theme update'
        $theme.hue=361
        Assert-Phase ((Send-TestHttp /api/themes PUT $theme $headers).status -eq 400) 'invalid hue'
        $saved=(Send-TestHttp /api/settings POST @{uiLang='en';trayResident='on';preset=$made.id} $headers).body|ConvertFrom-Json
        Assert-Phase ($saved.uiLang -ceq 'en' -and $saved.trayResident -ceq 'on' -and (Send-TestHttp "/?token=$($info.token)" GET $null @{}).body.Contains('data-preset="'+$made.id+'"')) 'custom first paint'
        Assert-Phase ((Send-TestHttp /api/themes DELETE @{id=$made.id} $headers).status -eq 200 -and ((Send-TestHttp /api/themes GET $null $headers).body|ConvertFrom-Json).themes.Count -eq 0 -and ((Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json).preset -ceq 'space') 'theme deletion'
    }
}
