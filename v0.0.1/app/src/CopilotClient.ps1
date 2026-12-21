. "$PSScriptRoot\..\copilot-bridge\CopilotBridgeClient.ps1"
. "$PSScriptRoot\Prompts.ps1"

$script:YakuTurnStableMs=700

function New-YakuCopilotClient {
    param([Parameter(Mandatory)][ValidateSet('mock','cdp')]$Transport,[string]$StateDir,$Anchor)
    $connection=$null
    if(!$Anchor){
        if(!$StateDir){$StateDir=Join-Path (Get-YakuDataDir) 'bridge'}
        $connection=Connect-CopilotBridge -ClientName YakuLingo -Transport $Transport -StateDir $StateDir -EdgeProfileDir "$StateDir\profile" -PoolSize 1
    }
    [hashtable]::Synchronized(@{Transport=$Transport;Connection=$connection;Cancel=$false;Progress=$null;Anchor=$Anchor;Step=$null;Preview=$null})
}
function Close-YakuCopilotClient($Client){
    $connection=$Client.Connection
    if($Client.Anchor){$Client.Connection=$null;return}
    if(!$connection){return}
    $process=Get-Process -Id $connection.pid -ErrorAction SilentlyContinue
    try{
        Disconnect-CopilotBridge $connection
        if($connection.owned -and $process -and !$process.WaitForExit(10000)){throw 'bridge_shutdown_timeout'}
    }finally{
        if($process){$process.Dispose()}
        $Client.Connection=$null
    }
}
function Set-YakuClientNote($Client,$Key,$Value){
    if($Client -is [Collections.IDictionary]){$Client[$Key]=$Value}
}
function Connect-YakuBridgeAnchor($Anchor,$Client){
    while(![Threading.Monitor]::TryEnter($Anchor.Gate,100)){
        if($Anchor.Closing -or ($Client -and $Client.Cancel)){throw 'cancelled'}
    }
    try{
        if($Anchor.Closing -or ($Client -and $Client.Cancel)){throw 'cancelled'}
        $c=$Anchor.Connection
        if($c -and (Test-BridgeProcess $c.pid $c.startTimeUtc)){return $c}
        $Anchor.Connection=$null
        $Anchor.Code=$null
        $Anchor.Phase='connecting'
        try{
            $c=Connect-CopilotBridge -ClientName YakuLingo -Transport $Anchor.Transport -StateDir $Anchor.StateDir -EdgeProfileDir "$($Anchor.StateDir)\profile" -PoolSize $Anchor.PoolSize
        }catch{
            $Anchor.Code=$_.Exception.Message
            $Anchor.Phase='error'
            throw
        }
        $Anchor.Connection=$c
        if($Anchor.Closing){
            try{$null=Invoke-BridgeHttp $c POST shutdown @{}}catch{}
            throw 'cancelled'
        }
        $c
    }finally{[Threading.Monitor]::Exit($Anchor.Gate)}
}
function Update-YakuBridgePhase($Anchor,$Health){
    if($Anchor.Closing){return}
    $Anchor.Code=$null
    if($Health.state -eq 'signin_required'){$Anchor.Phase='signin_required'}
    elseif($Health.state -in 'untrusted_origin','error'){
        $Anchor.Code=$Health.state
        $Anchor.Phase='error'
    }elseif($Health.pool.warm -ge 1 -or $Health.state -in 'ready','busy'){$Anchor.Phase='ready'}
    else{$Anchor.Phase='warming'}
}
function Start-YakuBridgeWarmup($Anchor,[int]$TimeoutSec=60){
    try{
        $c=Connect-YakuBridgeAnchor $Anchor $null
        $null=Initialize-CopilotBridge $c 1
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while(!$Anchor.Closing -and $timer.Elapsed.TotalSeconds -lt $TimeoutSec){
            $health=Invoke-BridgeHttp $c GET health
            if($Anchor.Connection -ne $c){return}
            Update-YakuBridgePhase $Anchor $health
            if($Anchor.Phase -ne 'warming'){return}
            Start-Sleep -Milliseconds 250
        }
    }catch{
        if(!$Anchor.Closing){
            $Anchor.Code=$_.Exception.Message
            $Anchor.Phase='error'
        }
    }
}
function Wait-YakuBridgeSlot($Client,[int]$TimeoutSec=20,[switch]$Signin){
    $anchor=$Client.Anchor
    $Client.Connection=Connect-YakuBridgeAnchor $anchor $Client
    $timer=[Diagnostics.Stopwatch]::StartNew()
    while(!$Client.Cancel -and !$anchor.Closing){
        $health=Invoke-BridgeHttp $Client.Connection GET health
        Update-YakuBridgePhase $anchor $health
        if(!$Signin -and $health.state -eq 'signin_required'){throw 'signin_required'}
        if($health.state -ne 'warming' -or $health.pool.warm -gt 0 -or $timer.Elapsed.TotalSeconds -ge $TimeoutSec){return}
        $Client.Progress=@{status='queued';stage='warming';elapsedMs=$timer.ElapsedMilliseconds}
        Start-Sleep -Milliseconds 250
    }
    throw 'cancelled'
}
function Invoke-YakuSignin($Client){
    if(!$Client.Anchor){return Invoke-CopilotBridgeSignin $Client.Connection}
    Wait-YakuBridgeSlot $Client -Signin
    for($retry=0;;$retry++){
        if($Client.Cancel -or $Client.Anchor.Closing){throw 'cancelled'}
        try{
            $null=Invoke-CopilotBridgeSignin $Client.Connection
            $Client.Anchor.Code=$null
            $Client.Anchor.Phase='ready'
            return
        }catch{
            if($retry -ge 5 -or $_.Exception.Data['BridgeErrorCode'] -cne 'service_busy'){throw}
            Start-Sleep -Seconds 1
        }
    }
}
function Close-YakuBridgeAnchor($Anchor,[int]$TimeoutMs=5000){
    $Anchor.Closing=$true
    if(![Threading.Monitor]::TryEnter($Anchor.Gate,$TimeoutMs)){return}
    try{
        $c=$Anchor.Connection
        $Anchor.Connection=$null
        $Anchor.Phase='closed'
        if(!$c -or !(Test-BridgeProcess $c.pid $c.startTimeUtc)){return}
        $process=Get-Process -Id $c.pid -ErrorAction SilentlyContinue
        try{
            try{$null=Invoke-BridgeHttp $c POST shutdown @{}}catch{}
            if($process -and !$process.WaitForExit($TimeoutMs) -and (Test-BridgeProcess $c.pid $c.startTimeUtc)){
                $process.Kill()
                $null=$process.WaitForExit(2000)
            }
        }finally{if($process){$process.Dispose()}}
    }finally{[Threading.Monitor]::Exit($Anchor.Gate)}
}
function ConvertTo-YakuCopilotOutcome($Record){
    if($Record.status -eq 'succeeded'){
        $info=$Record.PSObject.Properties['completionInfo']
        if($info -and $info.Value -and $info.Value.PSObject.Properties['endMarkerMatched'] -and
            $info.Value.PSObject.Properties['truncated'] -and $info.Value.PSObject.Properties['refused'] -and
            $info.Value.endMarkerMatched -is [bool] -and $info.Value.endMarkerMatched -and
            $info.Value.truncated -is [bool] -and !$info.Value.truncated -and $info.Value.refused -is [bool] -and
            !$info.Value.refused -and ![string]::IsNullOrWhiteSpace($Record.replyText)){
            return @{status='succeeded';modelUsed=$Record.modelUsed;replyText=$Record.replyText}
        }
        return @{status='failed';code='incomplete'}
    }
    if($Record.status -eq 'cancelled'){return @{status='cancelled';code='cancelled'}}
    $code=$Record.error.code
    $status=if($code -eq 'model_limit'){'model_limit'}else{'failed'}
    @{status=$status;code=$code}
}
function Invoke-YakuCopilotTurn($Client,[hashtable]$Request){
    $anchor=$Client.Anchor
    for($attempt=0;;$attempt++){
        if($anchor){Wait-YakuBridgeSlot $Client}
        $connection=$Client.Connection
        try{
            $job=Start-CopilotBridgeJob $connection $Request
            break
        }catch{
            $code=$_.Exception.Data['BridgeErrorCode']
            if($code -eq 'signin_required'){
                if($anchor){$anchor.Phase='signin_required'}
                throw 'signin_required'
            }
            if(!$code){$code=$_.Exception.Message}
            if(!$anchor -or $attempt -or $code -notin 'host_unavailable','invalid_client'){throw}
            $anchor.Connection=$null
        }
    }
    $sent=$false
    do{
        if($Client.Cancel -and !$sent){
            $null=Stop-CopilotBridgeJob $connection $job.jobId
            $sent=$true
        }
        $record=Get-CopilotBridgeJob $connection $job.jobId -WaitMs 250
        $Client.Progress=@{status=$record.status;stage=$record.stage;elapsedMs=$record.elapsedMs}
    }while($record.status -in 'queued','running')
    $result=ConvertTo-YakuCopilotOutcome $record
    if($anchor -and !$anchor.Closing){
        if($result.status -eq 'succeeded'){$anchor.Code=$null;$anchor.Phase='ready'}
        elseif($result.code -eq 'signin_required'){$anchor.Phase='signin_required'}
    }
    $result
}
function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
    if($Client.Cancel){throw 'cancelled'}
    $request=@{prompt=$Prompt;modelCandidates=@('Auto');fallbackOnLimit=$true;completion=@{endMarker="YAKULINGO_END:$RequestId";timeouts=@{stableMs=$script:YakuTurnStableMs}}}
    if($Attachments.Count){$request.attachments=$Attachments}
    $result=Invoke-YakuCopilotTurn $Client $request
    if($result.status -ne 'succeeded'){throw $result.code}
    $result.replyText
}
