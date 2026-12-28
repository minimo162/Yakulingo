$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
if ($PSVersionTable.PSVersion.ToString(2) -ne '5.1') { throw 'Windows PowerShell 5.1 required' }
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName Microsoft.VisualBasic
$dev = Split-Path $PSScriptRoot
$versionRoot = Split-Path $dev
$repo = Split-Path $versionRoot
$app = Join-Path $versionRoot app
$tempBase = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
if ($tempBase.StartsWith("$repo\", [StringComparison]::OrdinalIgnoreCase)) { throw 'TEMP inside repository' }
$counts = @{}
$casePaths=[Collections.Generic.List[string]]::new()
$runStarted=Get-Date
$owned=[Collections.Generic.HashSet[int]]::new()
function Register-TestProcess([int]$ProcessId){
    [void]$owned.Add($ProcessId)
    foreach($descendant in Get-CimInstance Win32_Process -Filter "ParentProcessId=$ProcessId"){
        # 終了済みの親 PID が再利用されても、実行前から存在する子は今回の所有ではない。
        if($descendant.CreationDate -lt $runStarted){continue}
        if(!$owned.Contains($descendant.ProcessId)){Register-TestProcess $descendant.ProcessId}
    }
}
function Assert-Phase([bool]$Condition, [string]$Reason) {
    if (!$Condition) { throw $Reason }
}
function Wait-TestEdgeProfile([string]$Directory){
    # Never stop a process here. A profile that stays open must fail the test.
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $match='(?:^|\s)"?--user-data-dir="?'+[regex]::Escape($Directory)+'"?(?=\s|$)'
    do{
        $remaining=@(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -Property CommandLine,ProcessId | Where-Object {$_.CommandLine -match $match})
        if(!$remaining.Count){return}
        if($watch.ElapsedMilliseconds -ge 5000){throw "Edge profile still in use: $($remaining.ProcessId -join ',')"}
        Start-Sleep -Milliseconds 50
    }while($true)
}
function Invoke-Case([string]$Group, [string]$Name, [scriptblock]$Body) {
    if (!$counts.ContainsKey($Group)) { $counts[$Group] = @{Pass=0; Fail=0} }
    $sandbox = Join-Path $tempBase ('yakulingo-v001-' + [guid]::NewGuid().ToString('N'))
    $casePaths.Add($sandbox)
    $saved = @{}
    $vars = @{
        YAKULINGO_V0_PUBLIC_UPDATE=$null
        TEMP=$sandbox; TMP=$sandbox; LOCALAPPDATA="$sandbox\Local"
        YAKULINGO_V0_DATA_ROOT="$sandbox\Local\YakuLingo\v0"
        COPILOT_BRIDGE_ALLOW_MOCK='1'; COPILOT_BRIDGE_MOCK_SCENARIO=$null
        COPILOT_BRIDGE_MOCK_REPLY=$null; COPILOT_BRIDGE_MOCK_NEWCHAT_MS=$null; COPILOT_BRIDGE_MOCK_LIMITED=$null; COPILOT_BRIDGE_MODEL_POLICY=$null; YAKU_PDF_SCENARIO=$null; YAKU_TEXT_SCENARIO=$null;
        YAKU_BRIDGE_SCENARIO=$null; COPILOT_BRIDGE_MOCK_ORIGIN=$null
        YAKU_OCR_SCENARIO=$null; YAKU_OCR_CAPTURE=$null; YAKULINGO_NUMERIC_MASKING=$null
    }
    try {
        [void][IO.Directory]::CreateDirectory($vars.YAKULINGO_V0_DATA_ROOT)
        foreach ($key in $vars.Keys) {
            $saved[$key] = [Environment]::GetEnvironmentVariable($key)
            [Environment]::SetEnvironmentVariable($key,$vars[$key])
        }
        try{& $Body}finally{
            if([IO.Directory]::Exists("$sandbox\profile")){Wait-TestEdgeProfile "$sandbox\profile"}
        }
        $counts[$Group].Pass++
        Write-Host "PASS $Group $Name"
    } catch {
        $counts[$Group].Fail++
        $detail = $_.Exception.Message.Replace($repo,'<repo>').Replace($sandbox,'<temp>').Replace($env:USERPROFILE,'<profile>')
        Write-Host "FAIL $Group $Name ($($_.InvocationInfo.ScriptLineNumber)) $detail"
    } finally {
        foreach ($key in $saved.Keys) { [Environment]::SetEnvironmentVariable($key,$saved[$key]) }
        $target = (Resolve-Path -LiteralPath $sandbox).ProviderPath
        if ((Split-Path $target) -ne $tempBase.TrimEnd('\') -or (Split-Path $target -Leaf) -notmatch '^yakulingo-v001-[0-9a-f]{32}$') { throw 'Unsafe cleanup' }
        Remove-Item -LiteralPath $target -Force -Recurse
    }
}
function Send-TestHttp($Route,$Method,$Payload,$Headers){
    $req=[Net.HttpWebRequest]::Create("http://127.0.0.1:$port$Route")
    $req.Method=$Method
    $req.AllowAutoRedirect=$false
    $req.Proxy=$null
    $req.Timeout=30000
    $req.ServicePoint.Expect100Continue=$false
    foreach($key in $Headers.Keys){
        switch($key){
            'Host' {$req.Host=$Headers[$key]}
            'Referer' {$req.Referer=$Headers[$key]}
            default {$req.Headers[$key]=$Headers[$key]}
        }
    }
    if($null -ne $Payload){
        $bytes=[Text.Encoding]::UTF8.GetBytes(($Payload|ConvertTo-Json -Depth 12 -Compress))
        $req.ContentType='application/json'
        $req.ContentLength=$bytes.Length
        $stream=$req.GetRequestStream()
        try{$stream.Write($bytes,0,$bytes.Length)}finally{$stream.Dispose()}
    }
    try{$res=$req.GetResponse()}catch [Net.WebException]{
        $res=$_.Exception.Response
        if(!$res){throw}
    }
    try{
        $reader=[IO.StreamReader]::new($res.GetResponseStream())
        try{@{status=[int]$res.StatusCode;body=$reader.ReadToEnd();cache=$res.Headers['Cache-Control']}}
        finally{$reader.Dispose()}
    }finally{$res.Dispose()}
}
function Start-TestHost($Entry,$TestApp,[int]$UpdatePort,[string]$Stdout,[switch]$EnableUpdate){
    $arguments='-NoProfile -STA -NonInteractive -ExecutionPolicy Bypass -File "{0}" -NoBrowser' -f $Entry
    if($TestApp){$arguments+=' -AppRoot "{0}" -UpdatePort {1}' -f $TestApp,$UpdatePort}
    else{$arguments+=' -Transport mock'}
    if($EnableUpdate){$arguments+=' -EnableUpdate'}
    $redirect=@{}
    if($Stdout){$redirect.RedirectStandardOutput=$Stdout}
    $child=Start-Process @redirect -FilePath "$PSHOME\powershell.exe" -ArgumentList $arguments -WindowStyle Hidden -PassThru -RedirectStandardError "$sandbox\$([guid]::NewGuid()).err"
    $null=$child.Handle
    Register-TestProcess $child.Id
    $child
}
function Invoke-TestHost($Entry,[scriptblock]$Check,$TestApp,[int]$UpdatePort,[switch]$ForceExit,[switch]$Handoff,[switch]$EnableUpdate){
    $infoFile="$env:YAKULINGO_V0_DATA_ROOT\runtime\server.json"
    $proc=Start-TestHost $Entry $TestApp $UpdatePort -EnableUpdate:$EnableUpdate
    try{
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while($true){
            if([IO.File]::Exists($infoFile)){
                # 強制終了後は前の PID のファイルが残る。新版の原子的な置換を妨げない。
                try{
                    $reader=[IO.StreamReader]::new([IO.File]::Open($infoFile,'Open','Read',[IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
                    try{$info=$reader.ReadToEnd()|ConvertFrom-Json}finally{$reader.Dispose()}
                    if($Handoff -or $info.pid -eq $proc.Id){break}
                }catch [IO.IOException]{
                    if(($_.Exception.HResult -band 0xffff) -notin 2,32){throw}
                }
            }
            if((!$Handoff -and $proc.HasExited) -or $timer.Elapsed.TotalSeconds -gt 35){
                $errorText=(Get-ChildItem $sandbox -Filter '*.err' | Get-Content -Encoding Default | Select-Object -First 3) -join ' '
                throw "startup failed $errorText"
            }
            Start-Sleep -Milliseconds 50
        }
        if($Handoff){
            Assert-Phase ($proc.WaitForExit(5000) -and $proc.ExitCode -eq 0 -and $proc.Id -ne $info.pid) 'launcher handoff'
            $new=Get-CimInstance Win32_Process -Filter "ProcessId=$($info.pid)"
            Assert-Phase ($new.ParentProcessId -eq $proc.Id -and $new.Name -eq 'powershell.exe') 'unowned process'
            $proc.Dispose()
            $proc=Get-Process -Id $info.pid
            $null=$proc.Handle
            Register-TestProcess $proc.Id
        }
        $port=$info.port
        $base="http://127.0.0.1:$port"
        $headers=@{'X-Yaku-Session'=$info.token;Origin=$base;Referer="$base/"}
        Assert-Phase ($info.pid -eq $proc.Id -and $info.token -cmatch '^[0-9a-f]{64}$') 'discovery'
        & $Check
        if($ForceExit){
            $proc.Kill()
            Assert-Phase ($proc.WaitForExit(10000)) 'forced shutdown'
            return
        }
        $reply=Send-TestHttp /api/shutdown POST @{} $headers
        Assert-Phase ($reply.status -eq 200 -and $proc.WaitForExit(10000)) "shutdown $($reply.status)"
        Assert-Phase ($proc.ExitCode -eq 0) "exit $($proc.ExitCode)"
        Assert-Phase (![IO.File]::Exists($infoFile)) 'discovery remains'
        Write-Host 'host remaining=0'
    }finally{
        if(!$proc.HasExited){$proc.Kill();[void]$proc.WaitForExit(10000)}
        $proc.Dispose()
    }
}
function Complete-TestRun {
Invoke-Case Guards 'ExistingAssets' { Test-ExistingAssets }
Invoke-Case Guards 'NoOrphans' {
    # A browser can outlive its launcher while Windows drains profile I/O.
    # Keep the full ownership/command-line check on every pass, including the last.
    $drain=[Diagnostics.Stopwatch]::StartNew()
    do{
        $last=$drain.ElapsedMilliseconds -ge 75000
        $remaining=@(foreach($p in Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='msedge.exe'"){
            if($owned.Contains($p.ProcessId) -or $owned.Contains($p.ParentProcessId)){
                if($p.CreationDate -lt $runStarted){
                    Write-Host "pre-existing process with reused PID or parent PID: $($p.Name)"
                    continue
                }
                if($last){Write-Host "remaining $($p.Name) pid=$($p.ProcessId) parent=$($p.ParentProcessId) started=$($p.CreationDate)"}
                $p.ProcessId
                continue
            }
            foreach($location in $casePaths){
                if($p.CommandLine -and $p.CommandLine.Contains($location)){$p.ProcessId;break}
            }
        })
        if(!$remaining.Count -or $last){break}
        Start-Sleep -Milliseconds 250
    }while($true)
    Write-Host "tracked=$($owned.Count) orphans=$($remaining.Count)"
    Assert-Phase (!$remaining.Count) 'owned processes remain'
}
$failures = 0
foreach ($group in ($counts.Keys | Sort-Object)) {
    $failures += $counts[$group].Fail
    Write-Host "$group PASS=$($counts[$group].Pass) FAIL=$($counts[$group].Fail)"
}
if ($failures) { exit 1 }

}
