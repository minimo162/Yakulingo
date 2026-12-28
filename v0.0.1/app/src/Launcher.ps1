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
    $argsEdge='--app=http://127.0.0.1:{0}/?token={1} --user-data-dir="{2}\tmp\ui" --no-first-run --no-default-browser-check --disable-background-mode --disable-breakpad --disable-crash-reporter --inprivate' -f $Info.port,$Info.token,$DataDir
    Start-Process -FilePath (Get-YakuEdge) -ArgumentList $argsEdge -PassThru
}
function Get-YakuInstanceAction([bool]$NoBrowser,[IntPtr]$Handle){
    if($NoBrowser){return 'none'}
    if($Handle -ne [IntPtr]::Zero){return 'focus'}
    'open'
}
function Test-YakuLocalListener([int]$Port,[int]$OwnerId){
    # Bind Win32 in memory so opening a second window does not start the C# compiler.
    if(!('YakuV0.InstanceTable' -as [type])){
        $name=[Reflection.AssemblyName]::new('YakuV0.InstanceNative')
        $assembly=[AppDomain]::CurrentDomain.DefineDynamicAssembly($name,[Reflection.Emit.AssemblyBuilderAccess]::Run)
        $type=$assembly.DefineDynamicModule('Native').DefineType('YakuV0.InstanceTable','Public,Abstract,Sealed')
        $attrs=[Reflection.MethodAttributes]'Public,Static,PinvokeImpl'
        $call=[Runtime.InteropServices.CallingConvention]::Winapi
        $charset=[Runtime.InteropServices.CharSet]::Auto
        $argsTable=[type[]]@([IntPtr],[int].MakeByRefType(),[bool],[int],[int],[int])
        foreach($method in @(
            $type.DefinePInvokeMethod('GetExtendedTcpTable','iphlpapi.dll',$attrs,'Standard',[uint32],$argsTable,$call,$charset)
            $type.DefinePInvokeMethod('AllowSetForegroundWindow','user32.dll',$attrs,'Standard',[bool],[type[]]@([int]),$call,$charset)
        )){$method.SetImplementationFlags([Reflection.MethodImplAttributes]::PreserveSig)}
        $null=$type.CreateType()
    }
    # AF_INET, TCP_TABLE_OWNER_PID_LISTENER. Each MIB_TCPROW_OWNER_PID is six DWORDs.
    $size=0
    $native=[Runtime.InteropServices.Marshal]
    for($attempt=0;$attempt -lt 4;$attempt++){
        $table=if($size){$native::AllocHGlobal($size)}else{[IntPtr]::Zero}
        try{
            $status=[YakuV0.InstanceTable]::GetExtendedTcpTable($table,[ref]$size,$false,2,3,0)
            if($status -eq 122){continue}
            if($status -or $table -eq [IntPtr]::Zero){return $false}
            $count=$native::ReadInt32($table)
            for($i=0;$i -lt $count;$i++){
                $row=4+$i*24
                if($native::ReadInt32($table,$row+20) -eq $OwnerId -and $native::ReadInt32($table,$row) -eq 2 -and
                    $native::ReadInt32($table,$row+4) -eq 0x0100007f -and
                    (256*$native::ReadByte($table,$row+8)+$native::ReadByte($table,$row+9)) -eq $Port){return $true}
            }
            return $false
        }finally{$native::FreeHGlobal($table)}
    }
    $false
}
function Invoke-YakuExistingInstance($Discovery,$DataDir,[switch]$NoBrowser){
    $owner=$null
    try{
        $null=[Reflection.Assembly]::LoadWithPartialName('System.Web.Extensions')
        $json=[Web.Script.Serialization.JavaScriptSerializer]::new()
        $info=$json.DeserializeObject([IO.File]::ReadAllText($Discovery))
        if($info.port -isnot [int] -or $info.port -lt 1 -or $info.port -gt 65535 -or
           $info.token -isnot [string] -or $info.token -cnotmatch '\A[0-9a-f]{64}\z' -or $info.pid -isnot [int]){throw 'invalid_instance'}
        $owner=[Diagnostics.Process]::GetProcessById($info.pid)
        if($owner.ProcessName -ne 'powershell' -or $owner.StartTime.Ticks -ne $info.startTicks){throw 'stale_instance'}
        if(!(Test-YakuLocalListener $info.port $info.pid) -or $owner.HasExited){throw 'missing_listener'}
        if($NoBrowser){[Console]::WriteLine('既に起動しています。');return}
        [void][YakuV0.InstanceTable]::AllowSetForegroundWindow($info.pid)
        $root="http://127.0.0.1:$($info.port)"
        $request=[Net.HttpWebRequest]::Create("$root/api/window/open")
        $request.Method='POST'
        $request.Proxy=$null
        $request.AllowAutoRedirect=$false
        $request.Timeout=3000
        $request.ContentLength=0
        $request.Referer="$root/"
        $request.Headers['Origin']=$root
        $request.Headers['X-Yaku-Session']=$info.token
        $response=$request.GetResponse()
        try{
            $reader=[IO.StreamReader]::new($response.GetResponseStream())
            try{$result=$json.DeserializeObject($reader.ReadToEnd())}finally{$reader.Dispose()}
            # A -NoBrowser server has no window lifecycle. Keep its discovery record unchanged.
            if(!$info.edgePid -and $result.ContainsKey('external') -and $result.external){
                $opened=Open-YakuAppWindow $info $DataDir
                $opened.Dispose()
            }
        }finally{$response.Dispose()}
    }catch{
        Write-Warning '既存の画面を開けません。起動中のアプリを確認してください。'
    }finally{
        if($owner){$owner.Dispose()}
    }
}
function Set-YakuConsoleVisible([bool]$Visible){
    if(!('YakuV0.LaunchConsole' -as [type])){
        Add-Type -Namespace YakuV0 -Name LaunchConsole -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern System.IntPtr GetConsoleWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr window,int command);
"@
    }
    [void][YakuV0.LaunchConsole]::ShowWindow([YakuV0.LaunchConsole]::GetConsoleWindow(),$(if($Visible){5}else{0}))
}
function Start-YakuApp {
    param($Context,[switch]$NoBrowser,[switch]$Selected)
    # Set only by the .cmd launchers. Child processes must not inherit it.
    $hideConsole=!$NoBrowser -and $env:YAKU_HIDE_CONSOLE -eq '1'
    $env:YAKU_HIDE_CONSOLE=$null
    $hidden=$false
    . "$($Context.AppRoot)\src\Paths.ps1"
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
        foreach($module in $Context.UpdateModules){. $module}
        foreach($module in 'JobObject','Glossary','PdfPipeline','ScreenCapture','OcrPipeline','CustomStyles','JobRequests','TtsHelper','PdfExport','UiHost'){. "$($Context.AppRoot)\src\$module.ps1"}
        foreach($module in $Context['CaptureModules']){. $module}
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
        Add-Type -Path "$($Context.AppRoot)\src\UiHttp.cs","$($Context.AppRoot)\src\GlobalHotkey.cs"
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
        if($hideConsole){Set-YakuConsoleVisible $false;$hidden=$true}
        Invoke-YakuUiHost $server $Context $edge $info
        $hidden=$false
    }finally{
        # Show it again after a failure so the message and the launcher's pause can be read.
        if($hidden){Set-YakuConsoleVisible $true}
        if($server){$server.Dispose()}
        if($held){
            try{if($server){[IO.File]::Delete($discovery)}}finally{$mutex.ReleaseMutex()}
        }
        $mutex.Dispose()
    }
}
