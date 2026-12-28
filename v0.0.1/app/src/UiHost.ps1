. "$PSScriptRoot\CopilotClient.ps1"
function Send-YakuJson($Socket,$Value,[int]$Code=200){
    [YakuV0.UiHttp]::Reply($Socket,$Code,'application/json',(ConvertTo-Json -InputObject $Value -Depth 8 -Compress))
}
function Send-YakuResult($Socket,$Result){
    # 方眼紙の結果は、できあがった JSON をそのまま返す。
    if($Result -is [hashtable] -and $Result.ContainsKey('json')){[YakuV0.UiHttp]::Reply($Socket,200,'application/json',$Result.json)}
    else{Send-YakuJson $Socket $Result}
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
        $code=Get-YakuFailureCode $_
        if($code -clike 'ERR_NUMERIC_MASK_LEAK:*'){$code='numeric_mask_leak'}
        elseif($code -cnotin 'model_limit','cancelled','signin_required','pass2_issues','translation_audit','invalid_item_ids',
            'security_check','service_busy','truncated','invalid_ocr_output','timeout','stall_timeout','limit_reached',
            'cdp_disconnected','model_unavailable','upload_failed','refused','incomplete','cdp_error','chat_not_ready',
            'profile_in_use','edge_missing','input_failed','send_failed','shorten_logic','shorten_audit','invalid_mode_output',
            'text_too_long','style_not_found','invalid_input','empty_translation','invalid_workbook','workbook_integrity',
            'workbook_interrupted','invalid_text_file','text_file_integrity','invalid_csv'){$code='translation_failed'}
        $failure=@{status=$code;code=$code}
        if($Job.state.ContainsKey('pdfPages') -and $Job.state.pdfPages.Count){
            $failure.partial=$Job.state.pdfPages.ToArray()
        }
        $failure
    }finally{$Job.shell.Dispose()}
}
function Add-YakuHeld([hashtable]$Store,[string]$Id,$Value,[int]$Limit){
    # 戻し訳や再編集のための控え。新しい順に Limit 件だけをメモリに置き、ディスクには書かない。
    $newest=0
    foreach($entry in $Store.Values){$newest=[Math]::Max($newest,$entry.order)}
    $Store[$Id]=@{value=$Value;order=$newest+1}
    while($Store.Count -gt $Limit){
        $oldest=$Store.Keys | Sort-Object {$Store[$_].order} | Select-Object -First 1
        $Store.Remove($oldest)
    }
}
function Start-YakuSideTask($Socket,[string]$Module,[string]$Command,$Request){
    # 読み上げと PDF の書き出し。翻訳と並べて動かし、終わりしだい Socket へ返す。
    $ps=[powershell]::Create()
    [void]$ps.AddScript({
        param($File,$Command,$Request)
        $ErrorActionPreference='Stop'
        . $File
        & $Command $Request
    }).AddArgument("$PSScriptRoot\$Module.ps1").AddArgument($Command).AddArgument($Request)
    @{shell=$ps;task=$ps.BeginInvoke();socket=$Socket}
}
function Complete-YakuSideTask($Task){
    $status=200
    try{
        $answer=$Task.shell.EndInvoke($Task.task)
        if($answer.Count -ne 1){throw 'invalid_output'}
        $reply=$answer[0]
    }catch{
        $reply=@{code='export_failed'}
        $status=500
        if((Get-YakuFailureCode $_) -ceq 'invalid_image'){$reply.code='invalid_image';$status=400}
    }finally{$Task.shell.Dispose()}
    try{Send-YakuJson $Task.socket $reply $status}
    catch [IO.IOException]{Write-Warning '応答先が閉じられました。'}
    finally{$Task.socket.Dispose()}
}
function Start-YakuHotkey {[YakuV0.GlobalHotkey]::new()}
function Update-YakuHotkey($Hotkey,[bool]$Wanted){
    # 設定に合わせて Ctrl+Alt+T を登録・解除する。ほかのアプリが使っているときは、登録せずに続ける。
    if($Wanted -eq ($null -ne $Hotkey)){return $Hotkey}
    if($Hotkey){$Hotkey.Dispose();return}
    $new=Start-YakuHotkey
    if($new.Registered){return $new}
    $new.Dispose()
}
function Show-YakuAppWindow($Edge){
    # 切り取りが終わったら、結果の出る画面を手前に出す。出せなくても切り取りは生かす。
    try{
        $Edge.Refresh()
        [YakuV0.GlobalHotkey]::Raise($Edge.MainWindowHandle)
    }catch{Write-Verbose '画面を手前に出せませんでした。'}
}
# 依頼の形の誤りと、期限切れ・競合。ほかの失敗は request_failed にまとめる。
$script:YakuRequestFailures=@{
    invalid_input=400;invalid_options=400;text_too_long=400;file_type=400;style_not_found=400
    invalid_theme=400;theme_limit=400;theme_not_found=400;theme_locked=409
    invalid_style=400;style_conflict=400;style_limit=400;style_locked=409
    settings_locked=409;review_expired=409;workbench_expired=409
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
        uiLang=@('ja','en')
        trayResident=@('off','on')
        preset=@('space','washi','grove','ocean','ember','iris')
        motion=@('on','off')
        sidebar=@('wide','compact')
        ocrConfirm=@('on','off')
        onboarding=@('pending','done')
        sendKey=@('enter','ctrl_enter')
        autoCopy=@('off','on')
        writingStyle=@('auto','formal','business','customer','casual','social','academic','technical','plain','brief')
        manner=@('natural','literal')
        notesLevel=@('off','concise','standard','detailed')
        autoBackCheck=@('off','on')
        useGlossary=@('on','off')
        ttsRate=@('slow','normal','fast')
        globalHotkey=@('on','off')
        xlsxLayoutMode=@('grid_pdf_fit','preserve')
        xlsxVisionCheck=@('on','off')
    }
    if($Changes -isnot [pscustomobject]){throw 'invalid_settings'}
    foreach($entry in $Changes.PSObject.Properties){
        $key=$entry.Name
        if($key -cnotin $allowed.Keys -or $entry.Value -isnot [string] -or ($entry.Value -cnotin $allowed[$key] -and
            !($key -cin 'writingStyle','preset' -and $entry.Value -cmatch '\Acustom:[a-f0-9]{12}\z'))){
            if($Recover){continue}
            throw 'invalid_settings'
        }
        $Settings | Add-Member -MemberType NoteProperty -Name $key -Value $entry.Value -Force
    }
}
function Open-YakuHostWindow($Edge,$Info){
    if(!$Edge.HasExited){Show-YakuAppWindow $Edge;return $Edge}
    $next=Open-YakuAppWindow $Info (Get-YakuDataDir)
    try{
        $Info.edgePid=$next.Id
        $Info.edgeStartTicks=$next.StartTime.Ticks
        Save-YakuData 'runtime\server.json' ($Info|ConvertTo-Json -Compress)
    }catch{
        Stop-YakuUiWindow $next
        throw
    }
    $Edge.Dispose()
    $next
}
function Close-YakuHeadlessWindow($Edge,$Profile){
    # Only an explicitly instrumented browser can have this file. Validate the
    # loopback listener against the actual browser process before using the path.
    $file=[IO.Path]::Combine($Profile,'DevToolsActivePort')
    if(![IO.File]::Exists($file)){return}
    $lines=[IO.File]::ReadAllLines($file)
    if($lines.Length -ne 2 -or $lines[0] -notmatch '^\d{1,5}$' -or $lines[1] -cnotmatch '^/devtools/browser/[a-f0-9-]{36}$'){return}
    if(!(Test-YakuLocalListener ([int]$lines[0]) $Edge.Id) -or $Edge.HasExited){return}
    $client=[Net.WebSockets.ClientWebSocket]::new()
    $timeout=[Threading.CancellationTokenSource]::new(3000)
    try{
        $client.Options.Proxy=$null
        $url=[uri]("ws://127.0.0.1:"+$lines[0]+$lines[1])
        $null=$client.ConnectAsync($url,$timeout.Token).GetAwaiter().GetResult()
        $data=[ArraySegment[byte]]::new([Text.Encoding]::UTF8.GetBytes('{"id":1,"method":"Browser.close"}'))
        $null=$client.SendAsync($data,'Text',$true,$timeout.Token).GetAwaiter().GetResult()
        $reply=[ArraySegment[byte]]::new([byte[]]::new(1024))
        $null=$client.ReceiveAsync($reply,$timeout.Token).GetAwaiter().GetResult()
        [void]$Edge.WaitForExit(3000)
    }finally{$timeout.Dispose();$client.Dispose()}
}
function Stop-YakuUiWindow($Edge){
    $profile=Join-Path (Get-YakuDataDir) 'tmp\ui'
    $quoted=[regex]::Escape($profile)
    $pattern='(?:^|\s)(?:"--user-data-dir='+$quoted+'"|--user-data-dir=(?:"'+$quoted+'"|'+$quoted+'))(?=\s|$)'
    $owned=[Collections.Generic.List[Diagnostics.Process]]::new()
    $owned.Add($Edge)
    try{
        if(!$Edge.HasExited -and $Edge.ProcessName -eq 'msedge'){
            try{
                $sent=$Edge.CloseMainWindow()
                if(!$sent -and [IO.File]::Exists("$profile\DevToolsActivePort")){
                    Close-YakuHeadlessWindow $Edge $profile
                }elseif($sent -or [YakuV0.GlobalHotkey]::CloseBrowserWindows($Edge.Id)){
                    [void]$Edge.WaitForExit(3000)
                }
            }catch{Write-Verbose '通常の終了要求に応答がありません。'}
        }
        # Stop the whole dedicated profile before waiting. The browser and its
        # subprocesses can otherwise wait for each other during shutdown.
        foreach($process in Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -Property ProcessId,CreationDate,CommandLine){
            if($process.ProcessId -eq $Edge.Id -or $process.CommandLine -notmatch $pattern){continue}
            try{
                $child=[Diagnostics.Process]::GetProcessById($process.ProcessId)
                $owned.Add($child)
                $null=$child.Handle
                if($child.ProcessName -ne 'msedge' -or [Math]::Abs(($child.StartTime-$process.CreationDate).TotalMilliseconds) -ge 1){
                    $owned.RemoveAt($owned.Count-1)
                    $child.Dispose()
                    continue
                }
                $child.Kill()
            }catch [ArgumentException]{}catch [InvalidOperationException]{}catch [ComponentModel.Win32Exception]{}
        }
        try{if(!$Edge.HasExited -and $Edge.ProcessName -eq 'msedge'){$Edge.Kill()}}
        catch [InvalidOperationException]{}catch [ComponentModel.Win32Exception]{}
        # Windows can keep a terminated headless process pending until profile I/O is drained.
        $drain=if([IO.File]::Exists("$profile\DevToolsActivePort")){75000}else{3000}
        $limit=[Diagnostics.Stopwatch]::StartNew()
        foreach($child in $owned){
            if(!$child.WaitForExit([Math]::Max(0,$drain-[int]$limit.ElapsedMilliseconds))){Write-Warning 'Edge の終了を確認できませんでした。'}
        }
    }finally{
        foreach($child in $owned){$child.Dispose()}
    }
}
function Invoke-YakuUiHost($Server,$Context,$Edge,$Info=$null){
    $job=$null
    $review=$null
    $completed=$null
    $checked=$null
    $checkJob=$null
    $capture=$null
    $hotkey=$null
    $tray=$null
    $resident=$false
    $shots=[Collections.Generic.Queue[object]]::new()
    $side=[Collections.Generic.List[object]]::new()
    # 会社の文書を含むため、控えはメモリだけに置き、終わるときに捨てる。
    $Context.Reviews=[hashtable]::Synchronized(@{})
    $Context.Workbenches=[hashtable]::Synchronized(@{})
    foreach($module in $Context.WorkerModules){. $module}
    $bridge=New-YakuBridgeAnchor -Transport $Context.Transport
    $started=$false
    $run=$true
    try{
    if($Edge){
        $settings=Get-YakuSettings $Context.AppRoot $null
        $hotkey=Update-YakuHotkey $null ($settings.globalHotkey -ceq 'on')
        if($Info -and !$env:YAKULINGO_NONINTERACTIVE){
            try{
                Add-Type -Path "$($Context.AppRoot)\src\TrayHost.cs" -ReferencedAssemblies System,System.Core,System.Drawing,System.Windows.Forms
                $tray=[YakuV0.TrayHost]::new($settings.uiLang)
                $resident=$settings.trayResident -ceq 'on'
            }catch{Write-Warning 'タスクトレイを利用できません。'}
        }
    }
    while($run -and (!$Edge -or $resident -or !$Edge.HasExited)){
        $action=if($tray){$tray.Take()}
        if($action -eq 'quit'){break}
        if($action -eq 'open'){
            try{$Edge=Open-YakuHostWindow $Edge $Info}catch{Write-Warning '画面を開けませんでした。'}
        }
        if((($hotkey -and $hotkey.Take()) -or $action -eq 'snapshot') -and !$capture){
            # 応答先の無い切り取り。結果は次の /api/hotkey/poll で渡す。
            try{
                $capture=Start-YakuScreenCapture
                $capture.socket=$null
            }catch{Write-Warning '範囲の切り取りを始められませんでした。'}
        }
        if($capture -and ($capture.process.HasExited -or [datetime]::UtcNow -ge $capture.deadline)){
            try{
                $shot=Complete-YakuScreenCapture $capture
                if($capture.socket){Send-YakuJson $capture.socket $shot}
                elseif(!$shot.ContainsKey('code')){
                    $shot.triggered=$true
                    while($shots.Count -ge 3){$null=$shots.Dequeue()}
                    $shots.Enqueue($shot)
                    try{$Edge=Open-YakuHostWindow $Edge $Info}catch{Write-Warning '画面を開けませんでした。'}
                }
            }catch [IO.IOException]{
                Write-Warning '画像の確認画面が閉じられました。'
            }finally{
                if($capture.socket){$capture.socket.Dispose()}
                $capture=$null
                $shot=$null
            }
        }
        if($job -and $job.task.IsCompleted){
            $result=Complete-YakuWorker $job
            if($job.state.ContainsKey('reviewContext')){
                $review=if($job.state.reviewContext -and $result.status -eq 'succeeded'){@{id=$job.state.id;context=$job.state.reviewContext}}
                $job.state.Remove('reviewContext')
            }
            if($result.status -eq 'completed'){
                if($job.state.ContainsKey('modeReview')){Add-YakuHeld $Context.Reviews $job.state.id $job.state.modeReview 30}
                if($job.state.ContainsKey('workbench')){Add-YakuHeld $Context.Workbenches $job.state.workbench.id $job.state.workbench 5}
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
        for($i=$side.Count-1;$i -ge 0;$i--){
            if($side[$i].task.IsCompleted){
                Complete-YakuSideTask $side[$i]
                $side.RemoveAt($i)
            }
        }
        $socket=$Server.Next()
        if(!$socket){Start-Sleep -Milliseconds 10;continue}
        $request=$null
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
                if(![IO.File]::Exists($file)){Send-YakuJson $socket @{} 404;continue}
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
                Send-YakuJson $socket (Get-YakuBridgeStatus $bridge)
            }elseif($method -eq 'GET' -and $path -eq '/api/ready'){
                Confirm-YakuLaunch $Context.Root $Context.Version
                Send-YakuJson $socket @{version=$Context.Version;updateEnabled=(Test-YakuUpdateEnabled);settingsNotice=$script:YakuSettingsNotice;hotkey=($null -ne $hotkey)}
                if(!$started){
                    $started=$true
                    Start-YakuBridgeWarmup $bridge -Async
                }
            }elseif($method -eq 'POST' -and $path -eq '/api/window/open'){
                if($Edge){
                    $Edge=Open-YakuHostWindow $Edge $Info
                    Send-YakuJson $socket @{ok=$true}
                }else{Send-YakuJson $socket @{external=$true}}
            }elseif($method -eq 'POST' -and $path -eq '/api/shutdown'){
                $run=$false
                Send-YakuJson $socket @{ok=$true}
            }elseif($path -eq '/api/glossary' -and $method -in 'GET','POST','PUT','DELETE'){
                try{
                    if($method -ne 'GET'){
                        if($body -isnot [pscustomobject] -or !$body.PSObject.Properties['source'] -or !$body.PSObject.Properties['target']){throw 'invalid_term'}
                        Set-YakuUserTerm $method $body.source $body.target
                    }
                    $terms=@(Get-YakuUserTerms | Select-Object Source,Target)
                }catch{
                    $code=$_.Exception.GetBaseException().Message
                    if($code -notin 'invalid_term','term_conflict','invalid_glossary'){throw}
                    Send-YakuJson $socket @{code=$code} 400
                    continue
                }
                Send-YakuJson $socket @{terms=$terms}
            }elseif($path -eq '/api/themes' -and $method -in 'GET','POST','PUT','DELETE'){
                Send-YakuJson $socket (Invoke-YakuThemes $method $body $Context.AppRoot)
            }elseif($path -eq '/api/styles' -and $method -in 'GET','POST','PUT','DELETE'){
                $id=if($method -ne 'GET'){
                    # 使っている文体を消すときは、先に設定を標準の文体へ戻す。
                    if($method -eq 'DELETE' -and $body -is [pscustomobject] -and $body.PSObject.Properties['id'] -and
                        (Get-YakuSettings $Context.AppRoot $null).writingStyle -ceq $body.id){
                        $null=Get-YakuSettings $Context.AppRoot ([pscustomobject]@{writingStyle='business'})
                    }
                    Set-YakuCustomStyle $method $body
                }
                $catalog=Get-YakuStyleCatalog
                if($id){$catalog.id=$id}
                Send-YakuJson $socket $catalog
            }elseif($path -eq '/api/settings' -and $method -in 'GET','POST'){
                $changes=if($method -eq 'POST'){
                    if(!$request.Body -or $request.Body.TrimStart()[0] -ne '{'){throw 'invalid_settings'}
                    $body
                }
                $settings=Get-YakuSettings $Context.AppRoot $changes
                if($Edge -and $method -eq 'POST'){
                    $hotkey=Update-YakuHotkey $hotkey ($settings.globalHotkey -ceq 'on')
                    if($tray){$tray.SetLanguage($settings.uiLang);$resident=$settings.trayResident -ceq 'on'}
                }
                Send-YakuJson $socket $settings
            }elseif($method -eq 'GET' -and $path -eq '/api/hotkey/poll'){
                # 送り終えてから控えを外す。途中で切れたときは、次の問い合わせで同じものを渡す。
                if($shots.Count){
                    Send-YakuJson $socket $shots.Peek()
                    $null=$shots.Dequeue()
                }else{Send-YakuJson $socket @{triggered=$false}}
            }elseif($method -eq 'POST' -and $path -in '/api/tts','/api/pdf/export'){
                if($side.Count -ge 4){Send-YakuJson $socket @{code='busy'} 409;continue}
                $side.Add($(if($path -eq '/api/tts'){Start-YakuSideTask $socket TtsHelper Invoke-YakuSpeech (Read-YakuSpeechRequest $body)}
                    else{Start-YakuSideTask $socket PdfExport Invoke-YakuPdfExport (Read-YakuPdfExportRequest $body)}))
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
                if($body -is [pscustomobject] -and $body.PSObject.Properties['quotedTranslation']){
                    # 画面で直した訳文の戻し訳。
                    $job=Start-YakuWorker (Read-YakuReviewRequest $body) $Context mode_backcheck $null $bridge
                }else{
                    if($body -isnot [pscustomobject] -or $body.id -isnot [string] -or $body.id -cnotmatch '\A[a-f0-9]{32}\z'){throw 'invalid_input'}
                    if($Context.Reviews.ContainsKey($body.id)){
                        $job=Start-YakuWorker ([pscustomobject]@{context=$Context.Reviews[$body.id].value}) $Context mode_backcheck $null $bridge
                    }elseif($review -and $review.id -ceq $body.id){
                        $job=Start-YakuWorker $review.context $Context backcheck $null $bridge
                    }else{throw 'review_expired'}
                }
                $completed=$null
                Send-YakuJson $socket @{id=$job.state.id}
            }elseif($method -eq 'POST' -and $path -in '/api/jobs/text','/api/jobs/file','/api/jobs/pdf','/api/jobs/ocr','/api/jobs/chat','/api/jobs/learn','/api/jobs/xlsx-apply'){
                if($job -or $capture){Send-YakuJson $socket @{code='busy'} 409;continue}
                $kind=if($path -eq '/api/jobs/text'){
                    if(Test-YakuExtendedText $body){
                        $body=Read-YakuTextRequest $body
                        'mode_text'
                    }else{
                        # 新しい項目の無い依頼は、これまでの形で受けて返す。
                        if($body.direction -notin 'ja_to_en','en_to_ja' -or $body.unitMode -notin 'oku','bn'){throw 'invalid_options'}
                        if($body.text -isnot [string] -or !$body.text.Trim() -or $body.style -isnot [string] -or
                            $body.style -notin 'full','brief' -or $body.back_check -isnot [bool] -or
                            ($body.PSObject.Properties['review'] -and ($body.review -isnot [bool] -or ($body.review -and $body.back_check)))){throw 'invalid_input'}
                        'text'
                    }
                }elseif($path -eq '/api/jobs/pdf'){
                    if($body.direction -notin 'ja_to_en','en_to_ja' -or $body.unitMode -notin 'oku','bn'){throw 'invalid_options'}
                    Assert-YakuPdfJob $body
                    'pdf'
                }elseif($path -eq '/api/jobs/ocr'){
                    if($request.Body.TrimStart()[0] -ne '{'){throw 'invalid_input'}
                    Assert-YakuOcrJob $body
                    'ocr'
                }elseif($path -eq '/api/jobs/chat'){
                    $body=Read-YakuChatRequest $body
                    'chat'
                }elseif($path -eq '/api/jobs/learn'){
                    $body=Read-YakuLearnRequest $body
                    'learn'
                }elseif($path -eq '/api/jobs/xlsx-apply'){
                    Assert-YakuApplyRequest $body
                    if(!$Context.Workbenches.ContainsKey($body.workbenchId)){throw 'workbench_expired'}
                    $body=@{
                        bench=$Context.Workbenches[$body.workbenchId].value
                        edits=$(if($body.PSObject.Properties['edits']){$body.edits})
                        aiAction=$(if($body.PSObject.Properties['aiAction']){$body.aiAction})
                    }
                    'xlsx_apply'
                }else{
                    $body=Read-YakuFileRequest $body ((Get-YakuSettings $Context.AppRoot $null).xlsxVisionCheck -ceq 'on')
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
                        if($client['Batch']){$running.batch=$client['Batch']}
                    }
                    if($job.state.ContainsKey('pdf')){$running.pdf=$job.state.pdf}
                    Send-YakuJson $socket $running
                }elseif($completed -and $completed.id -eq $id -and $method -eq 'GET'){
                    Send-YakuResult $socket $completed.result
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
                if(!$checked -or $checked.status -ne 'available' -or $body -isnot [pscustomobject] -or !$body.PSObject.Properties['confirm'] -or $body.confirm -isnot [bool] -or !$body.confirm -or !$body.PSObject.Properties['version'] -or $body.version -cne $checked.version){
                    Send-YakuJson $socket @{code='confirmation_required'} 400
                    continue
                }
                Send-YakuJson $socket (Invoke-YakuUpdateApply -Version $checked.version -CurrentVersion $Context.Version -Root $Context.Root)
                $checked=$null
            }else{Send-YakuJson $socket @{} 404}
        }catch{
            try{
                $code=$_.Exception.GetBaseException().Message
                if($request -and $request.Path -in '/api/update/check','/api/update/apply'){
                    Send-YakuUpdateFailure $socket $_.Exception
                }elseif($script:YakuRequestFailures.ContainsKey($code)){
                    Send-YakuJson $socket @{code=$code} $script:YakuRequestFailures[$code]
                }else{Send-YakuJson $socket @{code='request_failed'} 400}
            }
            catch{Write-Warning '接続が閉じられました。'}
        }finally{
            if((!$capture -or $capture.socket -ne $socket) -and (!$job -or $job.socket -ne $socket) -and (!$checkJob -or $checkJob.socket -ne $socket) -and
                !($side.Count -and $side[$side.Count-1].socket -eq $socket)){$socket.Dispose()}
            $body=$null
            $request=$null
        }
    }
    }finally{
        if($tray){$tray.Dispose()}
        if($hotkey){$hotkey.Dispose()}
        if($Edge -and $Info){
            try{Stop-YakuUiWindow $Edge}catch{Write-Warning 'Edge の終了を確認できませんでした。'}
        }
        if($capture){
            if($capture.socket){$capture.socket.Dispose()}
            Stop-YakuScreenCapture $capture
        }
        # 読み上げと PDF の書き出しは途中で止められないので、終わりを待たずに手放す。
        foreach($task in $side){$task.socket.Dispose();$null=$task.shell.BeginStop($null,$null)}
        $Context.Reviews.Clear()
        $Context.Workbenches.Clear()
        $shots.Clear()
        if($checkJob){$checkJob.socket.Dispose();$checkJob.shell.Dispose()}
        if($job){
            Stop-YakuWorker $job
            $null=$job.task.AsyncWaitHandle.WaitOne(5000)
        }
        Close-YakuBridgeAnchor $bridge -TimeoutMs 7000
        if($job){
            if($job.task.IsCompleted){$null=Complete-YakuWorker $job}
            if($job.socket){$job.socket.Dispose()}
        }
    }
}
