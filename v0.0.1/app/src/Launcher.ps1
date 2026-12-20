function Get-YakuEdge {
    param([string[]]$InstallRoots=@([Environment]::GetFolderPath('ProgramFilesX86'),[Environment]::GetFolderPath('ProgramFiles'),$env:LOCALAPPDATA))
    foreach($base in $InstallRoots){
        $path="$base\Microsoft\Edge\Application\msedge.exe"
        if([IO.File]::Exists($path)){return $path}
    }
    throw 'Microsoft Edge が見つかりません。インストールするか管理者にご相談ください。'
}
function Resolve-YakuLaunch($Root,$Version){
    $file=Join-Path (Get-YakuDataDir) 'active-version.json'
    if(![IO.File]::Exists($file)){return}
    $pointer=[IO.File]::ReadAllText($file)|ConvertFrom-Json
    $pending=$pointer.PSObject.Properties['pending']
    if($pending -and $pointer.attempts -gt 0){
        Save-YakuData active-version.json (@{failed=$pointer.pending;active=$pointer.previous;digest=$pointer.previousDigest}|ConvertTo-Json -Compress)
        return Resolve-YakuLaunch $Root $Version
    }
    $next=if($pending){$pointer.pending}else{$pointer.active}
    Assert-YakuVersion $next
    if([version]$next -le [version]$Version){return}
    $target=Join-Path (Split-Path $Root) "YakuLingo-v$next"
    try{Assert-YakuTree $target $next $pointer.digest}
    catch{Write-Warning '更新ファイルを確認できません。現在の版で起動します。';return}
    if($pending){
        $pointer.attempts=1
        Save-YakuData active-version.json ($pointer|ConvertTo-Json -Compress)
    }
    "$target\app\Start-YakuLingo.ps1"
}
function Confirm-YakuLaunch($Root,$Version){
    $file=Join-Path (Get-YakuDataDir) 'active-version.json'
    if(![IO.File]::Exists($file)){return}
    $state=[IO.File]::ReadAllText($file)|ConvertFrom-Json
    if($state.PSObject.Properties['pending'] -and $state.pending -ceq $Version -and $state.attempts -eq 1){
        Assert-YakuTree $Root $Version $state.digest
        Save-YakuData active-version.json (@{active=$Version;digest=$state.digest}|ConvertTo-Json -Compress)
    }
}
function Clear-YakuTemporaryFiles([Parameter(Mandatory)]$Root){
    $data=Get-YakuDataDir
    $record=Join-Path $data 'update-stage.txt'
    if([IO.File]::Exists($record)){
        $leaf=[IO.File]::ReadAllText($record)
        if($leaf -cnotmatch '\A\.yaku-upd-[a-f0-9]{32}\z'){throw 'invalid_stage'}
        $parent=Split-Path $Root
        $stage=Join-Path $parent $leaf
        Assert-YakuPlainPath $stage
        if([IO.Directory]::Exists($stage)){[IO.Directory]::Delete($stage,$true)}
        [IO.File]::Delete($record)
    }
    $tmp=Join-Path $data tmp
    Assert-YakuPlainPath $tmp
    if([IO.Directory]::Exists($tmp)){[IO.Directory]::Delete($tmp,$true)}
    [void][IO.Directory]::CreateDirectory($tmp)
    foreach($part in Get-ChildItem $data -File -Filter '*.tmp'){
        if($part.Name -match '\.[a-f0-9]{32}\.tmp$'){[IO.File]::Delete($part.FullName)}
    }
}

function Open-YakuAppWindow($Info,$DataDir){
    $argsEdge='--app=http://127.0.0.1:{0}/?token={1} --user-data-dir="{2}\tmp\ui" --no-first-run --no-default-browser-check --disable-background-mode --inprivate' -f $Info.port,$Info.token,$DataDir
    Start-Process -FilePath (Get-YakuEdge) -ArgumentList $argsEdge -PassThru
}
function Get-YakuInstanceAction([bool]$NoBrowser,[IntPtr]$Handle){
    if($NoBrowser){return 'none'}
    if($Handle -ne [IntPtr]::Zero){return 'focus'}
    'open'
}
function Invoke-YakuExistingInstance($Discovery,$DataDir,[switch]$NoBrowser){
    $owner=$null
    $window=$null
    try{
        $info=[IO.File]::ReadAllText($Discovery)|ConvertFrom-Json -ErrorAction Stop
        if($info.port -isnot [int] -or $info.port -lt 1 -or $info.port -gt 65535 -or
           $info.token -isnot [string] -or $info.token -cnotmatch '\A[0-9a-f]{64}\z' -or $info.pid -isnot [int]){throw 'invalid_instance'}
        $owner=Get-Process -Id $info.pid -ErrorAction Stop
        if($owner.ProcessName -ne 'powershell' -or $owner.StartTime.Ticks -ne $info.startTicks){throw 'stale_instance'}
        $listener=Get-CimInstance -Namespace root/StandardCimv2 -ClassName MSFT_NetTCPConnection -Filter "LocalPort=$($info.port) AND OwningProcess=$($info.pid) AND State=2" -ErrorAction Stop
        if(!$listener -or $listener.LocalAddress -ne '127.0.0.1' -or $owner.HasExited){throw 'missing_listener'}
        $handle=[IntPtr]::Zero
        if(!$NoBrowser -and $info.edgePid){
            $window=Get-Process -Id $info.edgePid -ErrorAction SilentlyContinue
            if($window -and $window.ProcessName -eq 'msedge' -and $window.StartTime.Ticks -eq $info.edgeStartTicks){
                $handle=$window.MainWindowHandle
            }
        }
        $action=Get-YakuInstanceAction $NoBrowser $handle
        if($action -eq 'none'){Write-Host '既に起動しています。';return}
        if($action -eq 'focus'){
            if(!('YakuV0.InstanceWindow' -as [type])){
                Add-Type -Namespace YakuV0 -Name InstanceWindow -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr window,int command);
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr window);
"@
            }
            [void][YakuV0.InstanceWindow]::ShowWindow($handle,9)
            if([YakuV0.InstanceWindow]::SetForegroundWindow($handle)){return}
        }
        $opened=Open-YakuAppWindow $info $DataDir
        $opened.Dispose()
    }catch{
        Write-Warning '既存の画面を開けません。起動中のアプリを確認してください。'
    }finally{
        if($owner){$owner.Dispose()}
        if($window){$window.Dispose()}
    }
}
function Start-YakuApp {
    param($Context,[switch]$NoBrowser,[switch]$Selected)
    foreach($module in $Context.UpdateModules){. $module}
    foreach($module in 'JobObject','Glossary','PdfPipeline','ScreenCapture','OcrPipeline','UiHost'){. "$($Context.AppRoot)\src\$module.ps1"}
    foreach($module in $Context['CaptureModules']){. $module}
    $data=Get-YakuDataDir
    $name='Local\YakuLingo_v0_Instance'
    if($env:YAKULINGO_V0_DATA_ROOT){
        $sha=[Security.Cryptography.SHA256]::Create()
        try{$name+='_'+[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($data.ToUpperInvariant())))}finally{$sha.Dispose()}
    }
    $mutex=[Threading.Mutex]::new($false,$name)
    $held=$false
    $server=$null
    $discovery="$data\runtime\server.json"
    try{
        try{$held=$mutex.WaitOne(0)}catch [Threading.AbandonedMutexException]{$held=$true}
        if(!$held){Invoke-YakuExistingInstance $discovery $data -NoBrowser:$NoBrowser;return}
        if(!$Selected){
            $next=Resolve-YakuLaunch $Context.Root $Context.Version
            if($next){
                $mutex.ReleaseMutex()
                $held=$false
                $arguments='-NoProfile -STA -ExecutionPolicy Bypass -File "{0}" -Selected -Transport {1}' -f $next,$Context.Transport
                if($NoBrowser){$arguments+=' -NoBrowser'}
                Start-Process -FilePath "$PSHOME\powershell.exe" -ArgumentList $arguments -WindowStyle Hidden
                return
            }
        }
        Initialize-YakuJobObject
        Clear-YakuTemporaryFiles -Root $Context.Root
        Add-Type -Path "$($Context.AppRoot)\src\UiHttp.cs"
        $server=[YakuV0.UiHttp]::new()
        $edge=$null
        [void][IO.Directory]::CreateDirectory("$data\runtime")
        $info=@{port=$server.Port;token=$server.Token;version=$Context.Version;pid=$PID;startTicks=(Get-Process -Id $PID).StartTime.Ticks;edgePid=0}
        if(!$NoBrowser){
            try{$edge=Open-YakuAppWindow $info $data}
            catch{
                [Console]::Error.WriteLine('Edge を起動できません。インストールと利用権限を確認してください。')
                exit 1
            }
            $info.edgePid=$edge.Id
            $info.edgeStartTicks=$edge.StartTime.Ticks
        }
        Save-YakuData 'runtime\server.json' ($info|ConvertTo-Json -Compress)
        Invoke-YakuUiHost $server $Context $edge
    }finally{
        if($server){$server.Dispose()}
        if($held){
            try{if($server){[IO.File]::Delete($discovery)}}finally{$mutex.ReleaseMutex()}
        }
        $mutex.Dispose()
    }
}
