function Send-YakuJson($Socket,$Value,[int]$Code=200){
    [YakuV0.UiHttp]::Reply($Socket,$Code,'application/json',(ConvertTo-Json -InputObject $Value -Depth 8 -Compress))
}
function ConvertTo-YakuUpdateHttpStatus([string]$Code){
    switch($Code){
        'update_disabled' {return 403}
        'update_network' {return 503}
        'update_downgrade' {return 409}
        'update_invalid_manifest' {return 502}
        'update_url_rejected' {return 502}
        'update_busy' {return 409}
        'update_package_mismatch' {return 502}
        'update_version_changed' {return 409}
        'update_collision' {return 409}
        'update_failed' {return 500}
    }
}
function Send-YakuUpdateFailure($Socket,[Exception]$Exception){
    $code=ConvertTo-YakuUpdateFailure $Exception
    Send-YakuJson $Socket @{code=$code} (ConvertTo-YakuUpdateHttpStatus $code)
}
function New-YakuBridgeAnchor([string]$Transport,[string]$StateDir,[int]$PoolSize=2){
    [hashtable]::Synchronized(@{
        Transport=$Transport;StateDir=$StateDir;PoolSize=$PoolSize
        Connection=$null;Phase='idle';Code=$null;Gate=[object]::new();Closing=$false
    })
}
function Start-YakuBridgeTask($Context,$Bridge,[switch]$Close){
    $ps=[powershell]::Create()
    $null=$ps.AddScript({
        param($Source,$Modules,$Anchor,$Closing)
        $ErrorActionPreference='Stop'
        . "$Source\Paths.ps1"
        . "$Source\CopilotClient.ps1"
        foreach($module in $Modules){. $module}
        if($Closing){Close-YakuBridgeAnchor $Anchor}
        else{Start-YakuBridgeWarmup $Anchor}
    }).AddArgument($PSScriptRoot).AddArgument($Context.WorkerModules).AddArgument($Bridge).AddArgument($Close.IsPresent)
    @{shell=$ps;task=$ps.BeginInvoke()}
}
function Complete-YakuBridgeTask($Work){
    try{$null=$Work.shell.EndInvoke($Work.task)}catch{}
    finally{$Work.shell.Dispose()}
}
function Start-YakuWorker($Body,$Context,$Kind,$Socket,$Bridge){
    $state=[hashtable]::Synchronized(@{id=[guid]::NewGuid().ToString('N');client=$null;cancel=$false})
    $ps=[powershell]::Create()
    [void]$ps.AddCommand("$PSScriptRoot\TranslationWorker.ps1").AddArgument($state).AddArgument($Body).AddArgument($Context.Transport).AddArgument($Kind).AddArgument($Context.WorkerModules).AddArgument($Bridge)
    @{state=$state;task=$ps.BeginInvoke();shell=$ps;socket=$Socket}
}
function Stop-YakuWorker($Job){
    $Job.state.cancel=$true
    $client=$Job.state.client
    if($client){$client.Cancel=$true}
}
function Complete-YakuWorker($Job){
    try{
        $answer=$Job.shell.EndInvoke($Job.task)
        if($answer.Count -ne 1){throw 'invalid_output'}
        $answer[0]
    }catch{
        $code=$_.Exception.GetBaseException().Message
        if($code -clike 'ERR_NUMERIC_MASK_LEAK:*'){$code='numeric_mask_leak'}
        elseif($code -cnotin 'model_limit','cancelled','signin_required','pass2_issues','translation_audit','invalid_item_ids',
            'security_check','service_busy','truncated','invalid_ocr_output','timeout','stall_timeout','limit_reached',
            'cdp_disconnected','model_unavailable','upload_failed','refused','incomplete','cdp_error','chat_not_ready',
            'profile_in_use','edge_missing','input_failed','send_failed','shorten_logic','shorten_audit'){$code='translation_failed'}
        $failure=@{status=$code;code=$code}
        if($Job.state.ContainsKey('pdfPages') -and $Job.state.pdfPages.Count){
            $failure.partial=$Job.state.pdfPages.ToArray()
        }
        $failure
    }finally{$Job.shell.Dispose()}
}
$script:YakuSettingsNotice=''
function Read-YakuStoredSettings {
    $file=Join-Path (Get-YakuDataDir) settings.json
    $valid=[pscustomobject]@{}
    try{
        try{$raw=[IO.File]::ReadAllText($file)}
        catch [IO.FileNotFoundException]{
            if($script:YakuSettingsNotice -eq 'settings_recovery_failed'){$script:YakuSettingsNotice=''}
            return $valid
        }

        # PS 5.1 は単一要素の配列を展開するため、変換前にルートを確認する。
        $record=$null
        if($raw.TrimStart().StartsWith('{')){
            try{$record=ConvertFrom-Json -InputObject $raw -ErrorAction Stop}
            catch{$record=$null}
        }
        $partial=$record -is [pscustomobject]
        if($partial){
            Merge-YakuSettings $valid $record -Recover
            if(@($valid.PSObject.Properties).Count -eq @($record.PSObject.Properties).Count){
                if($script:YakuSettingsNotice -eq 'settings_recovery_failed'){$script:YakuSettingsNotice=''}
                return $valid
            }
        }
        $prefix=$file+'.corrupt-'+(Get-Date).ToString('yyyyMMdd-HHmmss')
        $copy=$prefix
        $suffix=2
        while([IO.File]::Exists($copy) -or [IO.Directory]::Exists($copy)){
            $copy="$prefix-$suffix"
            $suffix++
        }
        if($partial){
            [IO.File]::Copy($file,$copy)
            Save-YakuData settings.json ($valid|ConvertTo-Json -Compress)
        }else{[IO.File]::Move($file,$copy)}
        $script:YakuSettingsNotice='settings_recovered'
        return $valid
    }catch [IO.IOException],[UnauthorizedAccessException]{
        if($script:YakuSettingsNotice -ne 'settings_recovery_failed'){
            Write-Warning '設定ファイルを復旧できません。原本を保護します。'
            [Console]::Error.WriteLine('settings_recovery_failed')
        }
        $script:YakuSettingsNotice='settings_recovery_failed'
        return [pscustomobject]@{}
    }
}
function Get-YakuSettings($AppRoot,$Changes){
    $settings=[IO.File]::ReadAllText("$AppRoot\config\settings.default.json")|ConvertFrom-Json
    $stored=Read-YakuStoredSettings
    if($null -ne $Changes){
        Merge-YakuSettings $stored $Changes
        if($script:YakuSettingsNotice -eq 'settings_recovery_failed'){throw 'settings_locked'}
    }
    Merge-YakuSettings $settings $stored
    if($null -ne $Changes){Save-YakuData settings.json ($stored|ConvertTo-Json -Compress)}
    $settings
}
function Merge-YakuSettings($Settings,$Changes,[switch]$Recover){
    $allowed=@{
        unitMode=@('oku','bn')
        theme=@('system','light','dark')
        preset=@('space','washi','grove','ocean','ember','iris')
        motion=@('on','off')
        sidebar=@('wide','compact')
        ocrConfirm=@('on','off')
        onboarding=@('pending','done')
    }
    if($Changes -isnot [pscustomobject]){throw 'invalid_settings'}
    foreach($entry in $Changes.PSObject.Properties){
        $key=$entry.Name
        if($key -cnotin $allowed.Keys -or $entry.Value -isnot [string] -or $entry.Value -cnotin $allowed[$key]){
            if($Recover){continue}
            throw 'invalid_settings'
        }
        $Settings | Add-Member -MemberType NoteProperty -Name $key -Value $entry.Value -Force
    }
}
function Invoke-YakuUiHost($Server,$Context,$Edge){
    $job=$null
    $review=$null
    $completed=$null
    $checked=$null
    $checkJob=$null
    $capture=$null
    $bridge=New-YakuBridgeAnchor $Context.Transport (Join-Path (Get-YakuDataDir) 'bridge')
    $warm=$null
    $started=$false
    $run=$true
    try{
    while($run -and (!$Edge -or !$Edge.HasExited)){
        if($warm -and $warm.task.IsCompleted){
            Complete-YakuBridgeTask $warm
            $warm=$null
        }
        if($capture -and ($capture.process.HasExited -or [datetime]::UtcNow -ge $capture.deadline)){
            try{
                Send-YakuJson $capture.socket (Complete-YakuScreenCapture $capture)
            }catch [IO.IOException]{
                Write-Warning '画像の確認画面が閉じられました。'
            }finally{
                $capture.socket.Dispose()
                $capture=$null
            }
        }
        if($job -and $job.task.IsCompleted){
            $result=Complete-YakuWorker $job
            if($job.state.ContainsKey('reviewContext')){
                $review=if($job.state.reviewContext -and $result.status -eq 'succeeded'){@{id=$job.state.id;context=$job.state.reviewContext}}
                $job.state.Remove('reviewContext')
            }
            if($job.socket){
                try{Send-YakuJson $job.socket $result}
                catch [IO.IOException]{Write-Warning '応答先が閉じられました。'}
                finally{$job.socket.Dispose()}
            }else{$completed=@{id=$job.state.id;result=$result}}
            $result=$null
            $job=$null
        }
        if($checkJob -and $checkJob.task.IsCompleted){
            try{
                try{
                    $reply=$checkJob.shell.EndInvoke($checkJob.task)
                    if($reply.Count -ne 1){throw 'update_unavailable'}
                    $checked=$reply[0]
                }catch{
                    $checked=$null
                    Send-YakuUpdateFailure $checkJob.socket $_.Exception
                    continue
                }
                Send-YakuJson $checkJob.socket $checked
            }catch [IO.IOException]{
                Write-Warning '更新の確認画面が閉じられました。'
            }finally{
                $checkJob.socket.Dispose()
                $checkJob.shell.Dispose()
                $checkJob=$null
            }
        }
        $socket=$Server.Next()
        if(!$socket){Start-Sleep -Milliseconds 10;continue}
        try{
            $request=$Server.Read($socket)
            if(!$request){continue}
            $path=$request.Path
            $method=$request.Method
            if($method -eq 'POST' -and $path -in '/api/update/check','/api/update/apply' -and !(Test-YakuUpdateEnabled)){
                throw 'update_disabled'
            }
            $body=if($request.Body){$request.Body|ConvertFrom-Json}
            $assetType=[YakuV0.UiHttp]::AssetType($path)
            if($method -eq 'GET' -and $assetType){
                $root=[IO.Path]::GetFullPath("$PSScriptRoot\..\www\")
                $file=[IO.Path]::GetFullPath($root+$path.Substring(1))
                if(!$file.StartsWith($root,[StringComparison]::OrdinalIgnoreCase)){throw 'invalid_path'}
                Assert-YakuPlainPath ([IO.Path]::GetDirectoryName($file))
                if([IO.File]::GetAttributes($file) -band [IO.FileAttributes]::ReparsePoint){throw 'reparse_path'}
                [YakuV0.UiHttp]::ReplyBytes($socket,200,$assetType,[IO.File]::ReadAllBytes($file))
            }elseif($method -eq 'GET' -and $path -cin '/','/styles.css','/app.js'){
                $asset=switch($path){'/'{'index.html'} default{$path.Substring(1)}}
                $type=@{'index.html'='text/html';'app.js'='application/javascript';'styles.css'='text/css'}[$asset]
                $content=[IO.File]::ReadAllText("$PSScriptRoot\..\www\$asset")
                if($path -eq '/'){
                    $settings=Get-YakuSettings $Context.AppRoot $null
                    $content=$content.Replace('{{SESSION}}',$Server.Token)
                    $content=$content.Replace('data-theme="system"','data-theme="'+$settings.theme+'"')
                    $content=$content.Replace('data-preset="space"','data-preset="'+$settings.preset+'"')
                }
                [YakuV0.UiHttp]::Reply($socket,200,$type,$content)
            }elseif($method -eq 'GET' -and $path -eq '/api/bridge'){
                $state=switch($bridge.Phase){
                    'ready' {'ready'}
                    'signin_required' {'signin_required'}
                    'error' {'unavailable'}
                    'closed' {'unavailable'}
                    default {'preparing'}
                }
                Send-YakuJson $socket @{state=$state;code=$bridge.Code}
            }elseif($method -eq 'GET' -and $path -eq '/api/ready'){
                Confirm-YakuLaunch $Context.Root $Context.Version
                Send-YakuJson $socket @{version=$Context.Version;updateEnabled=(Test-YakuUpdateEnabled);settingsNotice=$script:YakuSettingsNotice}
                if(!$started){
                    $started=$true
                    $warm=Start-YakuBridgeTask $Context $bridge
                }
            }elseif($method -eq 'POST' -and $path -eq '/api/shutdown'){
                $run=$false
                Send-YakuJson $socket @{ok=$true}
            }elseif($path -eq '/api/glossary' -and $method -in 'GET','POST','PUT','DELETE'){
                try{
                    if($method -ne 'GET'){Set-YakuUserTerm $method $body.source $body.target}
                    $terms=@(Get-YakuUserTerms | Select-Object Source,Target)
                }catch{
                    $code=$_.Exception.GetBaseException().Message
                    if($code -notin 'invalid_term','term_conflict','invalid_glossary'){throw}
                    Send-YakuJson $socket @{code=$code} 400
                    continue
                }
                Send-YakuJson $socket @{terms=$terms}
            }elseif($path -eq '/api/settings' -and $method -in 'GET','POST'){
                $changes=if($method -eq 'POST'){
                    if(!$request.Body -or $request.Body.TrimStart()[0] -ne '{'){throw 'invalid_settings'}
                    $body
                }
                $settings=Get-YakuSettings $Context.AppRoot $changes
                Send-YakuJson $socket $settings
            }elseif($method -eq 'POST' -and $path -eq '/api/ocr/capture'){
                if($job -or $capture){Send-YakuJson $socket @{code='busy'} 409;continue}
                if(!$request.Body -or $request.Body -notmatch '^\s*\{\s*\}\s*$'){throw 'invalid_input'}
                try{$capture=Start-YakuScreenCapture}
                catch{Send-YakuJson $socket @{code='capture_failed'} 500;continue}
                $capture.socket=$socket
            }elseif($method -eq 'POST' -and $path -eq '/api/signin'){
                if($job -or $capture){Send-YakuJson $socket @{code='busy'} 409;continue}
                $job=Start-YakuWorker $body $Context signin $socket $bridge
            }elseif($method -eq 'POST' -and $path -eq '/api/jobs/backcheck'){
                if($job -or $capture){Send-YakuJson $socket @{code='busy'} 409;continue}
                if($body -isnot [pscustomobject] -or $body.id -isnot [string] -or $body.id -cnotmatch '\A[a-f0-9]{32}\z'){throw 'invalid_input'}
                if(!$review -or $review.id -cne $body.id){Send-YakuJson $socket @{code='review_expired'} 409;continue}
                $job=Start-YakuWorker $review.context $Context backcheck $null $bridge
                $completed=$null
                Send-YakuJson $socket @{id=$job.state.id}
            }elseif($method -eq 'POST' -and $path -in '/api/jobs/text','/api/jobs/file','/api/jobs/pdf','/api/jobs/ocr'){
                if($job -or $capture){Send-YakuJson $socket @{code='busy'} 409;continue}
                if($path -ne '/api/jobs/ocr' -and ($body.direction -notin 'ja_to_en','en_to_ja' -or $body.unitMode -notin 'oku','bn')){throw 'invalid_options'}
                $kind=if($path -eq '/api/jobs/text'){
                    if($body.text -isnot [string] -or !$body.text.Trim() -or $body.style -isnot [string] -or
                        $body.style -notin 'full','brief' -or $body.back_check -isnot [bool] -or
                        ($body.PSObject.Properties['review'] -and ($body.review -isnot [bool] -or ($body.review -and $body.back_check)))){throw 'invalid_input'}
                    'text'
                }elseif($path -eq '/api/jobs/pdf'){
                    Assert-YakuPdfJob $body
                    'pdf'
                }elseif($path -eq '/api/jobs/ocr'){
                    if($request.Body.TrimStart()[0] -ne '{'){throw 'invalid_input'}
                    Assert-YakuOcrJob $body
                    'ocr'
                }else{
                    if($body.PSObject.Properties['style'] -and ($body.style -isnot [string] -or $body.style -notin 'full','brief')){throw 'invalid_options'}
                    'file'
                }
                $job=Start-YakuWorker $body $Context $kind $null $bridge
                $completed=$null
                Send-YakuJson $socket @{id=$job.state.id}
            }elseif($path -match '^/api/jobs/([a-f0-9]{32})(/cancel)?$'){
                $id=$Matches[1]
                if($job -and $id -eq $job.state.id){
                    if($method -eq 'POST' -and $Matches[2]){Stop-YakuWorker $job}
                    $client=$job.state.client
                    $running=@{status='running';progress=$null}
                    if($client){
                        $running.progress=$client.Progress
                        if($client['Step']){$running.step=$client['Step']}
                        if($client['Preview']){$running.preview=$client['Preview']}
                    }
                    if($job.state.ContainsKey('pdf')){$running.pdf=$job.state.pdf}
                    Send-YakuJson $socket $running
                }elseif($completed -and $completed.id -eq $id -and $method -eq 'GET'){
                    Send-YakuJson $socket $completed.result
                    $completed=$null
                }else{Send-YakuJson $socket @{} 404}
            }elseif($method -eq 'POST' -and $path -eq '/api/update/check'){
                if($checkJob){throw 'update_busy'}
                $checked=$null
                $ps=[powershell]::Create()
                $null=$ps.AddScript({
                    param($Modules,$CurrentVersion)
                    $ErrorActionPreference='Stop'
                    foreach($module in $Modules){. $module}
                    Invoke-YakuUpdateCheck -CurrentVersion $CurrentVersion
                }).AddArgument($Context.UpdateModules).AddArgument($Context.Version)
                $checkJob=@{shell=$ps;task=$ps.BeginInvoke();socket=$socket}
            }elseif($method -eq 'POST' -and $path -eq '/api/update/apply'){
                if($job){Send-YakuJson $socket @{code='UPDATE_BLOCKED_JOB'} 409;continue}
                if(!$checked -or $checked.status -ne 'available' -or $body.confirm -isnot [bool] -or !$body.confirm -or $body.version -cne $checked.version){
                    Send-YakuJson $socket @{code='confirmation_required'} 400
                    continue
                }
                Send-YakuJson $socket (Invoke-YakuUpdateApply -Version $checked.version -CurrentVersion $Context.Version -Root $Context.Root)
                $checked=$null
            }else{Send-YakuJson $socket @{} 404}
        }catch{
            try{
                if($request -and $request.Path -in '/api/update/check','/api/update/apply'){
                    Send-YakuUpdateFailure $socket $_.Exception
                }elseif($request -and $request.Path -eq '/api/settings' -and $_.Exception.GetBaseException().Message -eq 'settings_locked'){
                    Send-YakuJson $socket @{code='settings_locked'} 409
                }else{Send-YakuJson $socket @{code='request_failed'} 400}
            }
            catch{Write-Warning '接続が閉じられました。'}
        }finally{
            if((!$capture -or $capture.socket -ne $socket) -and (!$job -or $job.socket -ne $socket) -and (!$checkJob -or $checkJob.socket -ne $socket)){$socket.Dispose()}
            $body=$null
            $request=$null
        }
    }
    }finally{
        if($capture){$capture.socket.Dispose();Stop-YakuScreenCapture $capture}
        if($checkJob){$checkJob.socket.Dispose();$checkJob.shell.Dispose()}
        $bridge.Closing=$true
        if($job){
            Stop-YakuWorker $job
            $null=$job.task.AsyncWaitHandle.WaitOne(5000)
        }
        $close=Start-YakuBridgeTask $Context $bridge -Close
        if($close.task.AsyncWaitHandle.WaitOne(7000)){Complete-YakuBridgeTask $close}
        if($job){
            if($job.task.IsCompleted){$null=Complete-YakuWorker $job}
            if($job.socket){$job.socket.Dispose()}
        }
        if($warm){$warm.shell.Dispose()}
    }
}
