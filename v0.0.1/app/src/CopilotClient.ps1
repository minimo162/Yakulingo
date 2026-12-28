. "$PSScriptRoot\..\copilot-bridge\CopilotBridgeClient.ps1"
. "$PSScriptRoot\Prompts.ps1"

function Get-YakuBridgePathArgs([string]$StateDir,[string]$EdgeProfileDir){
    if($StateDir -or $EdgeProfileDir){return @{StateDir=$StateDir;EdgeProfileDir=$EdgeProfileDir}}
    if(![string]::IsNullOrWhiteSpace($env:YAKULINGO_V0_DATA_ROOT)){
        $root=Join-Path ([IO.Path]::GetFullPath($env:YAKULINGO_V0_DATA_ROOT)) 'bridge'
        return @{StateDir="$root\state";EdgeProfileDir="$root\profile"}
    }
    @{}
}
function New-YakuBridgeAnchor([Parameter(Mandatory)][ValidateSet('mock','cdp')][string]$Transport,[string]$StateDir,[string]$EdgeProfileDir,[int]$PoolSize=2){
    $paths=Get-YakuBridgePathArgs $StateDir $EdgeProfileDir
    # 非同期の準備・再接続でも、起動するホストに同じポリシーを引き継ぐ。
    if([string]::IsNullOrWhiteSpace($env:COPILOT_BRIDGE_MODEL_POLICY)){
        $env:COPILOT_BRIDGE_MODEL_POLICY='requested'
    }
    New-CopilotBridgeAnchor -ClientName YakuLingo -Transport $Transport -PoolSize $PoolSize -WarmTabs 1 @paths
}
function Get-YakuBridgeStatus([Parameter(Mandatory)][hashtable]$Anchor){
    $view=Get-CopilotBridgeAnchorState -Anchor $Anchor
    $state=switch($view.state){
        'ready' {'ready'}
        'signin_required' {'signin_required'}
        'error' {'unavailable'}
        'closed' {'unavailable'}
        default {'preparing'}
    }
    @{state=$state;code=$null}
}
function Start-YakuBridgeWarmup([Parameter(Mandatory)][hashtable]$Anchor,[int]$TimeoutSec=60,[switch]$Async){
    $null=Start-CopilotBridgeWarmup -Anchor $Anchor -TimeoutSec $TimeoutSec -Async:$Async
}
function Close-YakuBridgeAnchor([Parameter(Mandatory)][hashtable]$Anchor,[int]$TimeoutMs=7000){
    Close-CopilotBridgeAnchor -Anchor $Anchor -TimeoutMs $TimeoutMs
}
function New-YakuCopilotClient {
    param([Parameter(Mandatory)][ValidateSet('mock','cdp')]$Transport,[string]$StateDir,[string]$EdgeProfileDir,$Anchor)
    $owned=$false
    $connection=$null
    if(!$Anchor){
        $Anchor=New-YakuBridgeAnchor -Transport $Transport -StateDir $StateDir -EdgeProfileDir $EdgeProfileDir -PoolSize 1
        $owned=$true
        try{$connection=Connect-CopilotBridgeAnchor -Anchor $Anchor}
        catch{Close-CopilotBridgeAnchor -Anchor $Anchor;throw}
    }
    [hashtable]::Synchronized(@{Transport=$Transport;Connection=$connection;Cancel=$false;Progress=$null;Anchor=$Anchor;OwnedAnchor=$owned;Step=$null;Preview=$null})
}
function Close-YakuCopilotClient($Client){
    if(!$Client){return}
    try{
        if($Client['OwnedAnchor'] -and $Client.Anchor){
            Close-CopilotBridgeAnchor -Anchor $Client.Anchor -TimeoutMs 10000
        }
    }finally{
        $Client.Connection=$null
        if($Client['OwnedAnchor']){$Client.Anchor=$null}
    }
}
function Set-YakuClientNote($Client,$Key,$Value){
    if($Client -is [Collections.IDictionary]){$Client[$Key]=$Value}
}
function Get-YakuFailureCode($Failure){
    $base=$Failure.Exception.GetBaseException()
    if($base.Data['BridgeErrorCode']){[string]$base.Data['BridgeErrorCode']}else{$base.Message}
}
function Test-YakuStopFailure($Failure){
    # 途中の追加の処理（短縮・画像チェック・戻し訳）が失敗しても、できあがった訳は捨てない。中止・サインイン・数値の漏れだけは全体を止める。
    $code=Get-YakuFailureCode $Failure
    $code -in 'cancelled','signin_required' -or $code -clike 'ERR_NUMERIC_MASK_LEAK*'
}
function Invoke-YakuSignin($Client){
    try{
        $null=Invoke-CopilotBridgeAnchorSignin -Anchor $Client.Anchor -CancelCheck {[bool]$Client.Cancel}
    }catch{
        $code=Get-BridgeFailureCode $_
        if($code -eq 'anchor_closed'){throw 'cancelled'}
        throw
    }finally{
        if($Client.Anchor){$Client.Connection=$Client.Anchor.Connection}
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
    $outcome=@{status=$status;code=$code}
    if($Record.error.PSObject.Properties['detail'] -and $Record.error.detail){$outcome.detail=$Record.error.detail}
    $outcome
}
function Invoke-YakuCopilotTurn($Client,[hashtable]$Request){
    $anchor=$Client.Anchor
    try{
        $record=Invoke-CopilotBridgeAnchorTurn -Anchor $anchor -Request $Request -OnProgress {
            param($r)
            $Client.Progress=@{status=$r.status;stage=$r.stage;elapsedMs=$r.elapsedMs}
        } -CancelCheck {[bool]$Client.Cancel}
    }catch{
        $code=Get-BridgeFailureCode $_
        if($code -eq 'anchor_closed'){throw 'cancelled'}
        if($code -eq 'signin_required'){throw 'signin_required'}
        throw
    }finally{
        if($anchor){$Client.Connection=$anchor.Connection}
    }
    ConvertTo-YakuCopilotOutcome $record
}
function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
    if($Client.Cancel){throw 'cancelled'}
    $request=@{prompt=$Prompt;model='Auto';completion=@{endMarker="YAKULINGO_END:$RequestId"}}
    if($Attachments.Count){$request.attachments=$Attachments}
    $result=Invoke-YakuCopilotTurn $Client $request
    if($result.status -ne 'succeeded'){throw $result.code}
    $result.replyText
}
