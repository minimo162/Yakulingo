. "$PSScriptRoot\BridgeCdp.ps1"
. "$PSScriptRoot\BridgeAttach.ps1"
. "$PSScriptRoot\BridgeDownload.ps1"

function Add-BridgePromptPart($Part) {
    $hydration=[Diagnostics.Stopwatch]::StartNew()
    do {
        Assert-BridgeActive $context
        $focus=Invoke-BridgePage -UserGesture -Data @{part=$Part} -Script @'
if(!composerReady())return 'hydrating';
if(!selectedModel(data.selected))return false;
editor.click();
editor.focus();
const selection=getSelection();
selection.selectAllChildren(editor);selection.collapseToEnd();
if(document.activeElement!==editor)return false;
return {before:inputLength(),expected:lexicalText(data.part).length};
'@
        if ($focus -cne 'hydrating') { break }
        if ($hydration.ElapsedMilliseconds -ge 5000) { throw 'input_failed' }
        Start-Sleep -Milliseconds 100
    } while ($true)
    if (!$focus.PSObject.Properties['before'] -or !$focus.PSObject.Properties['expected']) { throw 'input_failed' }
    Assert-BridgeActive $context
    $null=Invoke-BridgeCdp Input.insertText @{text=$Part}
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $fallback=$false
    while ($true) {
        Assert-BridgeActive $context
        $length=Invoke-BridgePage 'return inputLength();'
        if ($length -lt 0) { throw 'input_failed' }
        $growth=$length-$focus.before
        if ($growth -ge $focus.expected*0.9) { return }
        if ($timer.ElapsedMilliseconds -lt 1000) {
            Start-Sleep -Milliseconds 100
            continue
        }
        # Partial input must never be replayed. Recheck in the same evaluation as the fallback.
        if ($fallback -or $growth -ne 0) { throw 'input_failed' }
        Assert-BridgeActive $context
        $ok=Invoke-BridgePage -UserGesture -Data @{part=$Part;before=$focus.before} -Script @'
if(!composerReady())return 'hydrating';
if(!selectedModel(data.selected))return false;
editor.focus();
const selection=getSelection();
selection.selectAllChildren(editor);selection.collapseToEnd();
return document.activeElement===editor&&inputLength()===data.before&&document.execCommand('insertText',false,data.part);
'@
        if ($ok -is [string] -and $ok -ceq 'hydrating') {
            if ($timer.ElapsedMilliseconds -ge 5000) { throw 'input_failed' }
            Start-Sleep -Milliseconds 100
            continue
        }
        if ($ok -ne $true) { throw 'input_failed' }
        $fallback=$true
        $timer.Restart()
    }
}

function Wait-BridgeSent($Before,$Timer) {
    while ($Timer.ElapsedMilliseconds -lt 5000) {
        Assert-BridgeActive $context
        $now=Invoke-BridgePage 'return sendState();'
        if ($Timer.ElapsedMilliseconds -gt 5000) { break }
        if (!$now.PSObject.Properties['users'] -or !$now.PSObject.Properties['busy'] -or !$now.PSObject.Properties['len']) { throw 'send_failed' }
        if ($now.users -gt $Before.users -or (!$Before.busy -and $now.busy) -or $now.len -eq 0) { return $true }
        Start-Sleep -Milliseconds ([Math]::Max(0,[Math]::Min(100,5000-[int]$Timer.ElapsedMilliseconds)))
    }
    return $false
}

function Send-BridgePrompt($Request) {
    Assert-BridgeActive $context
    $session.Origin=Get-BridgePageOrigin
    if ($session['ResetInput']) {
        $cleared=Invoke-BridgePage -UserGesture -Script @'
if(!editor||sendState().busy)return false;
if(inputLength()===0)return true;
editor.focus();
const selection=getSelection();
selection.selectAllChildren(editor);
return document.activeElement===editor&&document.execCommand('delete',false)&&inputLength()===0;
'@
        if (!$cleared) { throw 'input_failed' }
        $session.ResetInput=$false
    }
    $clean=Invoke-BridgePage @'
if(model&&model.getAttribute('aria-expanded')==='true')model.click();
if(!editor||!selectedModel(data.selected))return false;
for(const chip of all(chipSel,composer)) {
    const remove=all('button,[role=button]',chip).find(b=>/remove|削除|取り消し/i.test(label(b)));
    if(remove)remove.click();
}
return true;
'@
    if (!$clean) { throw 'chat_not_ready' }
    $cleanup=[Diagnostics.Stopwatch]::StartNew()
    while (!(Invoke-BridgePage 'return !!composer&&!all(chipSel,composer).some(visible);')) {
        Assert-BridgeActive $context
        if ($cleanup.ElapsedMilliseconds -ge 4000) { throw (New-BridgeFailure upload_failed cleanup_timeout) }
        Start-Sleep -Milliseconds 100
    }
    $remote=$false
    $names=@()
    $urls=@()
    $null=Invoke-BridgeCdp Emulation.setFocusEmulationEnabled @{enabled=$true}
    $timeouts=$Request.completion.timeouts
    $totalBytes=0L
    if (!(Invoke-BridgePage 'return resetInlineAttachments();')) { throw (New-BridgeFailure input_failed) }
    foreach ($file in $Request.files) {
        if ($file.plain) { continue }
        Assert-BridgeActive $context
        $null=Resolve-BridgeAttachments $Request.attachments $Request['allowPlainLinks'] $Request.maxAttachmentBytes
        $session.Origin=Get-BridgePageOrigin
        Add-BridgeAttachment $file.path $file.remote
        $remote=$remote -or $file.remote
        $pending=$names+@($file.name)
        $bytes=if ($file.remote) { 0 } else { [IO.FileInfo]::new($file.path).Length }
        $totalBytes+=$bytes
        $limit=Get-BridgeUploadLimitSec $bytes $timeouts.totalSec $timeouts['attachSec']
        if ($file.remote) {
            $urls+=$file.path
            $limit=[Math]::Min(90.0,[Math]::Min([double]$timeouts.totalSec,$limit))
        } else { $urls+='' }
        Wait-BridgeTray $pending $file.remote $names -Individual -LimitSec $limit -Urls $urls
        $names=$pending
    }
    $text=$Request.text
    Assert-BridgeActive $context
    if (!(Invoke-BridgePage 'return markInlineAttachments();')) { throw (New-BridgeFailure input_failed) }
    foreach ($part in (Split-BridgePrompt $text 3000)) { Add-BridgePromptPart $part }
    if ($names.Count) { Wait-BridgeTray $names $remote $names -Urls $urls -LimitSec (Get-BridgeUploadLimitSec $totalBytes $timeouts.totalSec $timeouts['attachSec']) }
    $data=@{text=$text;verify=$Request.completion.verifyInput;names=$names;urls=$urls;remote=$remote;confirmed=$names}
    $prepare=@'
const trayState=tray(data.names,data.remote,data.confirmed,false,data.urls);
if(trayState==='failed')return 'upload_failed';
if(!editor||!selectedModel(data.selected)||trayState!=='done')return 'send_failed';
if(data.before)editor.focus();
const state=sendState();
if(data.before){
    if(document.activeElement!==editor||state.users>data.before.users||(!data.before.busy&&state.busy)||state.len===0)return 'send_failed';
}
const expected=promptText(data.text);
const body=promptBody(data.remote);
const actual=promptText(body);
if(!actual.length)return 'input_failed';
if(data.verify&&actual!==expected){
    const normalized=lexicalText(data.text);
    if(!normalized||lexicalText(body)!==normalized)return 'input_failed';
}
const status={};
const send=sendButton(status);
if(!composerReady()||(!send&&status.pending))return 'send_pending';
if(data.before)return state;
if(send)send.click();
return {...state,clicked:!!send};
'@
    Assert-BridgeActive $context
    $timer=[Diagnostics.Stopwatch]::StartNew()
    do {
        Assert-BridgeActive $context
        $before=Invoke-BridgePage -UserGesture -Script $prepare -Data $data
        if ($before -is [string]) {
            if ($before -cne 'send_pending') { break }
            if ($timer.ElapsedMilliseconds -ge 4000) { throw 'send_failed' }
        } elseif (!$before.PSObject.Properties['clicked'] -or $before.clicked -or $timer.ElapsedMilliseconds -ge 4000) { break }
        Start-Sleep -Milliseconds 100
    } while ($true)
    $timer.Restart()
    if ($before -ceq 'upload_failed') { throw (New-BridgeFailure upload_failed final_failed) }
    if ($before -is [string]) { throw $before }
    if (!$before.PSObject.Properties['clicked'] -or !$before.PSObject.Properties['users'] -or
        !$before.PSObject.Properties['busy']) { throw 'send_failed' }
    if ($before.clicked -and (Wait-BridgeSent $before $timer)) { return }

    # A delayed click must not be followed by Enter after the composer has changed.
    Assert-BridgeActive $context
    $data.before=$before
    $ready=Invoke-BridgePage -UserGesture -Script $prepare -Data $data
    if ($ready -ceq 'upload_failed') { throw (New-BridgeFailure upload_failed final_failed) }
    if ($ready -ceq 'send_pending') { throw 'send_failed' }
    if ($ready -is [string]) { throw $ready }
    if (!$ready.PSObject.Properties['len'] -or $ready.len -le 0 -or
        !$ready.PSObject.Properties['users'] -or !$ready.PSObject.Properties['busy']) { throw 'send_failed' }
    $key=@{key='Enter';code='Enter';windowsVirtualKeyCode=13;nativeVirtualKeyCode=13}
    Assert-BridgeActive $context
    $timer.Restart()
    $null=Invoke-BridgeCdp Input.dispatchKeyEvent ($key+@{type='keyDown';text=[string][char]13;unmodifiedText=[string][char]13})
    Assert-BridgeActive $context
    $null=Invoke-BridgePage 'return true;' -UserGesture
    Assert-BridgeActive $context
    $null=Invoke-BridgeCdp Input.dispatchKeyEvent ($key+@{type='keyUp'})
    if (!(Wait-BridgeSent $ready $timer)) { throw 'send_failed' }
}

function Get-BridgeSnapshot {
    $snapshot=Invoke-BridgePage @'
const r=latest();
const links=r.links.map(a=>({href:a.href,name:a.download||label(a)||a.pathname.split('/').pop(),
    kind:/^(blob:|https:\/\/asyncgw\.)/i.test(a.href)?'fetch':a.protocol==='sandbox:'?'download':'share'}));
return {users:sendState().users,text:r.text,toolText:r.toolText,activityHash:String(r.activityHash),activityLen:r.activityLen,security:r.security,limit:r.limit,blocked:r.blocked,busy:r.busy,progress:r.progress,links,
    url:location.origin+location.pathname,conversation:/\/chat\/conversation\/[^/]+/.test(location.pathname),
    refused:r.refused,truncated:r.truncated};
'@
    if ($snapshot.conversation) { Save-BridgeConversation $snapshot.url }
    $snapshot
}

function Restart-BridgeConversation {
    $null=Get-BridgePageOrigin
    $null=Invoke-BridgeCdp Page.reload @{ignoreCache=$true}
    Wait-BridgePage
}

function Invoke-Job($Request,$Model) {
    $null=Invoke-BridgePage 'return markStaleBanners();'
    Select-BridgeModel $Model
    $before=Get-BridgeSnapshot
    Send-BridgePrompt $Request
    Wait-BridgeResponse $Request $before $Model
}
