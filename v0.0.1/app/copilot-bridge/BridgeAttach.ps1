function Set-BridgeUploadFiles($Target,$Path) {
    $completed=$false
    try {
        Assert-BridgeActive $context
        $null=Invoke-BridgePage 'return true;'
        try { $null=Invoke-BridgeCdp DOM.setFileInputFiles ($Target+@{files=@($Path)}) }
        catch {
            if ($_.Exception.Data['BridgeSubreason'] -or $_.Exception.Message -in 'cancelled','timeout','untrusted_origin') { throw }
            throw (New-BridgeFailure upload_failed set_files_failed)
        }
        $completed=$true
    } finally {
        if ($Target.ContainsKey('objectId')) {
            try { $null=Invoke-BridgeCdp Runtime.releaseObject $Target }
            catch { if ($completed) { throw } }
        }
    }
}

function Add-BridgeAttachment($Path,$Remote) {
    if ($Remote) {
        for ($attempt=0;$attempt -lt 2;$attempt++) {
            Assert-BridgeActive $context
            $result=Invoke-BridgePage -UserGesture -Data @{url=$Path} -Script @'
if(!editor||!selectedModel(data.selected))return 'editor_unavailable';
editor.click();
editor.focus();
if(document.activeElement!==editor)return 'editor_unavailable';
const selection=getSelection();
selection.selectAllChildren(editor);
selection.collapseToEnd();
const range=document.createRange();
range.setStart(editor,editor.childNodes.length);
range.collapse(true);
selection.removeAllRanges();
selection.addRange(range);
const transfer=new DataTransfer();
transfer.setData('text/plain',data.url);
const event=new ClipboardEvent('paste',{clipboardData:transfer,bubbles:true,cancelable:true});
const count=all(chipSel,trayScope()).length,text=editor.innerText;
editor.dispatchEvent(event);
if(event.defaultPrevented)return 'accepted';
// Keep the editor contents in the page while waiting for asynchronous paste handlers.
return (async()=>{
    for(let i=0;i<=3;i++){
        if(i)await new Promise(resolve=>setTimeout(resolve,100));
        if(!editor.isConnected)return 'editor_unavailable';
        if(count!==all(chipSel,trayScope()).length||text!==editor.innerText)return 'accepted';
    }
    return 'ignored';
})();
'@
            if ($result -ceq 'accepted') { return }
            if ($result -cne 'ignored') { throw (New-BridgeFailure upload_failed editor_unavailable) }
        }
        throw (New-BridgeFailure upload_failed remote_paste_ignored)
    } else {
        $extension=[IO.Path]::GetExtension($Path).ToLowerInvariant()
        $timer=[Diagnostics.Stopwatch]::StartNew()
        do {
            Assert-BridgeActive $context
            $last=$timer.ElapsedMilliseconds -ge 11900
            $state=Invoke-BridgePage 'return uploadInput(data.final,data.extension)?"found":location.pathname.endsWith("/home")?"wait":"chooser";' @{final=$last;extension=$extension}
            if ($state -eq 'found') {
                $node=Invoke-BridgePage 'return uploadInput(true,data.extension);' @{extension=$extension} -Node
                Set-BridgeUploadFiles @{objectId=$node} $Path
                return
            }
            if ($state -ne 'wait' -or $last) { break }
            Start-Sleep -Milliseconds 100
        } while ($true)
        $null=Invoke-BridgeCdp Page.enable @{}
        $null=Invoke-BridgeCdp Page.setInterceptFileChooserDialog @{enabled=$true}
        $completed=$false
        try {
            Clear-BridgeCdpEvent Page.fileChooserOpened
            $chooser=Open-BridgeFileChooser
            Assert-BridgeActive $context
            if ($null -ne $chooser) {
                if (!$chooser.PSObject.Properties['backendNodeId'] -or $chooser.backendNodeId -le 0) { throw (New-BridgeFailure upload_failed chooser_invalid) }
                $target=@{backendNodeId=$chooser.backendNodeId}
            } else {
                $target=@{objectId=(Invoke-BridgePage 'return newFileInput();' -Node)}
            }
            Set-BridgeUploadFiles $target $Path
            $completed=$true
        } finally {
            # Preserve the upload or origin error if cleanup also fails.
            try { $null=Invoke-BridgeCdp Page.setInterceptFileChooserDialog @{enabled=$false} }
            catch { if ($completed) { throw } }
        }
    }
}

function Open-BridgeFileChooser {
    $timer=[Diagnostics.Stopwatch]::StartNew()
    do {
        Assert-BridgeActive $context
        $state=Invoke-BridgePage -UserGesture -Script @'
const button=plusButton();
if(button.state!=='ready')return button.state;
markInputs();
for(const n of all(uploadSel))n.toggleAttribute('data-copilot-bridge-visible',visible(n));
button.node.click();
return 'clicked';
'@
        if ($state -eq 'clicked') { break }
        Start-Sleep -Milliseconds 200
    } while ($timer.ElapsedMilliseconds -lt 6000)
    if ($state -ne 'clicked') { throw (New-BridgeFailure upload_failed chooser_unavailable) }

    $timer.Restart()
    do {
        $event=Wait-BridgeCdpEvent Page.fileChooserOpened 0
        if ($null -ne $event) { return $event }
        $clicked=Invoke-BridgePage -UserGesture -Script @'
const item=uploadItem();
if(!item)return false;
markInputs();
item.click();
return true;
'@
        if ($clicked) { return Wait-BridgeCdpEvent Page.fileChooserOpened 5000 }
        Start-Sleep -Milliseconds 150
    } while ($timer.ElapsedMilliseconds -lt 3000)
    throw (New-BridgeFailure upload_failed chooser_not_opened)
}

function Get-BridgeUploadLimitSec([long]$Bytes,[double]$UpperSec=600,[Nullable[double]]$AttachSec) {
    if ($null -ne $AttachSec) { return $AttachSec }
    [Math]::Min($UpperSec,[Math]::Max(90.0,60 + 20 * ($Bytes / 1MB)))
}

function Wait-BridgeTray($Names,$Remote,$Confirmed,[switch]$Individual,[double]$LimitSec=90,$Urls=@()) {
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $stable=$null
    $window=if ($Remote) {4000} else {500}
    do {
        Assert-BridgeActive $context
        $report=Invoke-BridgePage 'return trayReport(data.names,data.remote,data.confirmed,data.individual,data.urls);' @{
            names=$Names;urls=$Urls;remote=$Remote;confirmed=$Confirmed;individual=$Individual.IsPresent
        }
        if ((Get-BridgeElapsedSeconds $timer) -ge $LimitSec) {
            $reason=if (!$Individual) { 'final_timeout' } elseif ($Remote) { 'remote_timeout' } else { 'local_timeout' }
            throw (New-BridgeFailure upload_failed $reason $report.diag)
        }
        if ($report.status -eq 'failed') { throw (New-BridgeFailure upload_failed upload_banner) }
        if ($report.status -ne 'done') { $stable=$null }
        elseif (!$stable) { $stable=[datetime]::UtcNow }
        elseif (([datetime]::UtcNow-$stable).TotalMilliseconds -ge $window) { return }
        Start-Sleep -Milliseconds 150
    } while ($true)
}
