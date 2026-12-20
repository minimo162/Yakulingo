. "$PSScriptRoot\..\copilot-bridge\CopilotBridgeClient.ps1"
. "$PSScriptRoot\Prompts.ps1"

function New-YakuCopilotClient {
    param([Parameter(Mandatory)][ValidateSet('mock','cdp')]$Transport,[string]$StateDir)
    if(!$StateDir){$StateDir=Join-Path (Get-YakuDataDir) 'bridge'}
    $connection=Connect-CopilotBridge -ClientName YakuLingo -Transport $Transport -StateDir $StateDir -EdgeProfileDir "$StateDir\profile" -PoolSize 1
    [hashtable]::Synchronized(@{Transport=$Transport;Connection=$connection;Cancel=$false;Progress=$null})
}
function Close-YakuCopilotClient($Client){
    $connection=$Client.Connection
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
    $connection=$Client.Connection
    $job=Start-CopilotBridgeJob $connection $Request
    $sent=$false
    do{
        if($Client.Cancel -and !$sent){
            $null=Stop-CopilotBridgeJob $connection $job.jobId
            $sent=$true
        }
        $record=Get-CopilotBridgeJob $connection $job.jobId -WaitMs 250
        $Client.Progress=@{status=$record.status;stage=$record.stage;elapsedMs=$record.elapsedMs}
    }while($record.status -in 'queued','running')
    ConvertTo-YakuCopilotOutcome $record
}
function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
    if($Client.Cancel){throw 'cancelled'}
    $request=@{prompt=$Prompt;modelCandidates=@('Auto');fallbackOnLimit=$true;completion=@{endMarker="YAKULINGO_END:$RequestId"}}
    if($Attachments.Count){$request.attachments=$Attachments}
    $result=Invoke-YakuCopilotTurn $Client $request
    if($result.status -ne 'succeeded'){throw $result.code}
    $result.replyText
}
