# CopilotClient.ps1 — M365 Copilot /home 対応 CDP 制御・タブ管理・応答契約検証・モック翻訳。
# V91.60 の全滅原因（B1〜B5）を設計書 第7章の規則で根絶する。DOM 依存はすべて selectors.json に外出し。

$script:YakuCdpNextId = 1

# ---------------------------------------------------------------- 設定・URL 判定

function Get-YakuSelectors {
    # 優先順：%USERPROFILE%\.yakulingo-ps\config\selectors.override.json → 共有ルート selectors.override.json → 同梱。
    $bundled = Join-Path (Get-YakuAppRoot) 'config\selectors.json'
    $sel = [IO.File]::ReadAllText($bundled) | ConvertFrom-Json
    $candidates = @((Join-Path (Get-YakuSubDir 'config') 'selectors.override.json'))
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_SHARED_ROOT)) { $candidates += (Join-Path $env:YAKULINGO_SHARED_ROOT 'selectors.override.json') }
    foreach ($p in $candidates) {
        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { continue }
        try {
            $o = [IO.File]::ReadAllText($p) | ConvertFrom-Json
            foreach ($prop in $o.PSObject.Properties) { $sel | Add-Member -NotePropertyName $prop.Name -NotePropertyValue $prop.Value -Force }
            Write-YakuLog "selectors override loaded: $p"
            break
        } catch { Write-YakuLog "selectors override ignored: $p $($_.Exception.Message)" 'WARN' }
    }
    return $sel
}

function Test-YakuCopilotUrl {
    # 許可ホスト＋許可パス（^/(home|chat)(/.*)?$）。?auth=2 等のクエリは正常として許可する（B1）。
    param([AllowNull()][string]$Url, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Url, [UriKind]::Absolute, [ref]$u)) { return $false }
    if ($u.Scheme -ne 'https') { return $false }
    $hostOk = $false
    foreach ($h in @($Selectors.allowedHosts)) { if ($u.Host -ieq [string]$h) { $hostOk = $true; break } }
    if (-not $hostOk) { return $false }
    return [regex]::IsMatch($u.AbsolutePath, [string]$Selectors.allowedPathRegex, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

function Test-YakuAuthUrl {
    param([AllowNull()][string]$Url, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Url, [UriKind]::Absolute, [ref]$u)) { return $false }
    foreach ($h in @($Selectors.authHosts)) { if ($u.Host -ieq [string]$h -or $u.Host.EndsWith('.' + [string]$h, [StringComparison]::OrdinalIgnoreCase)) { return $true } }
    return $false
}

function New-YakuCodedException {
    param([string]$Code, [string]$Message, [string]$Detail = '')
    $ex = New-Object System.InvalidOperationException(($Code + ': ' + $Message))
    $ex.Data['YakuCode'] = $Code
    $ex.Data['YakuDetail'] = $Detail
    $ex.Data['YakuMessage'] = $Message
    return $ex
}

function Get-YakuErrorCode {
    param($ErrorRecord)
    $ex = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($null -ne $ex) {
        if ($ex.Data -and $ex.Data.Contains('YakuCode')) { return [string]$ex.Data['YakuCode'] }
        if ($ex.Message -match '^(ERR_[A-Z_]+):') { return $Matches[1] }
        $ex = $ex.InnerException
    }
    return ''
}

# ---------------------------------------------------------------- Edge 起動・タブ管理

function Get-YakuEdgePath {
    foreach ($p in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe", "$env:LOCALAPPDATA\Microsoft\Edge\Application\msedge.exe")) {
        if (-not [string]::IsNullOrWhiteSpace($p) -and (Test-Path -LiteralPath $p -PathType Leaf)) { return $p }
    }
    return 'msedge.exe'
}

function Get-YakuCdpPort {
    $p = 9433
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_CDP_PORT)) { $p = [int]$env:YAKULINGO_CDP_PORT }
    return $p
}

function Invoke-YakuCdpHttp {
    param([int]$Port, [string]$Path, [string]$Method = 'GET', [int]$TimeoutMs = 3000)
    $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$Port$Path")
    $req.Method = $Method
    $req.Timeout = $TimeoutMs
    $req.Proxy = $null
    $resp = $req.GetResponse()
    try { $sr = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8); return $sr.ReadToEnd() } finally { $resp.Close() }
}

function Test-YakuCdpAlive {
    param([int]$Port = (Get-YakuCdpPort))
    try { $null = Invoke-YakuCdpHttp -Port $Port -Path '/json/version' -TimeoutMs 1500; return $true } catch { return $false }
}

function Get-YakuEdgeProfileDir {
    # Copilot 用 Edge のプロファイル。データフォルダ（既定 %USERPROFILE%\.yakulingo-ps、テストは YAKULINGO_DATA_DIR）配下に統一。
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_EDGE_PROFILE)) { return [string]$env:YAKULINGO_EDGE_PROFILE }
    return (Join-Path (Get-YakuDataDir) 'edge-profile')
}

function Start-YakuCopilotEdge {
    # Copilot 用 Edge（edge-profile：V91.60 のログイン済みプロファイルを継承）を最小化で起動する。
    param([int]$Port = (Get-YakuCdpPort), [switch]$Show, $Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    if (Test-YakuCdpAlive -Port $Port) { if ($Show) { Show-YakuCopilotEdgeWindow }; return $true }
    $profile = Get-YakuEdgeProfileDir
    $args = @(
        "--remote-debugging-port=$Port", '--remote-debugging-address=127.0.0.1', "--user-data-dir=`"$profile`"", '--no-first-run',
        '--disable-background-timer-throttling', '--disable-backgrounding-occluded-windows', '--disable-renderer-backgrounding',
        '--disable-features=CalculateNativeWinOcclusion,msEdgeTranslate', [string]$Selectors.entryUrl
    )
    $style = if ($Show) { 'Normal' } else { 'Minimized' }
    Start-Process -FilePath (Get-YakuEdgePath) -ArgumentList $args -WindowStyle $style | Out-Null
    $dl = New-YakuDeadline -Seconds 20
    while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
        if (Test-YakuCdpAlive -Port $Port) { return $true }
        Start-Sleep -Milliseconds 300
    }
    return $false
}

function Show-YakuCopilotEdgeWindow {
    try {
        $pids = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop | Where-Object { [string]$_.CommandLine -like '*edge-profile*' -and [string]$_.CommandLine -like '*remote-debugging-port*' } | ForEach-Object { [int]$_.ProcessId })
        if ($pids.Count -eq 0) { return $false }
        $h = Find-YakuWindowByProcessIds -ProcessIds $pids
        if ($h -ne [IntPtr]::Zero) { return (Show-YakuWindow -Hwnd $h) }
    } catch {}
    return $false
}

function Stop-YakuCopilotEdge {
    param([int]$Port = (Get-YakuCdpPort))
    try {
        $ver = Invoke-YakuCdpHttp -Port $Port -Path '/json/version' | ConvertFrom-Json
        $ws = Connect-YakuWebSocket -Url ([string]$ver.webSocketDebuggerUrl)
        try { $null = Send-YakuCdpRequest -WebSocket $ws -Method 'Browser.close' } finally { try { $ws.Dispose() } catch {} }
    } catch {}
}

function Get-YakuCdpTargets {
    param([int]$Port = (Get-YakuCdpPort))
    $raw = Invoke-YakuCdpHttp -Port $Port -Path '/json/list'
    # Windows PowerShell 5.1 の ConvertFrom-Json は JSON 配列を 1 個のオブジェクトとして返すため、明示的に展開する。
    $parsed = $raw | ConvertFrom-Json
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($t in $parsed) { $list.Add($t) }
    return $list.ToArray()
}

function Select-YakuCopilotTarget {
    <#
      B2：type=page かつ許可ホストの既存タブを 1 枚だけ再利用し、余剰の同一オリジンタブは閉じる。
      再利用判定と掃除判定は同じ Test-YakuCopilotTargetCandidate を使う。/json/new の連発はしない。
    #>
    param([int]$Port = (Get-YakuCdpPort), $Selectors = $null, [switch]$NoCreate)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $targets = Get-YakuCdpTargets -Port $Port
    $candidates = @($targets | Where-Object { Test-YakuCopilotTargetCandidate -Target $_ -Selectors $Selectors })
    if ($NoCreate) {
        # 状態確認専用：通常ページが 1 枚でもあればタブを作らず・閉じず、Copilot タブ → サインイン画面 →
        # その他の通常ページ（外部 IdP/MFA）の順に既存タブを返す。通常ページが 0 枚のときだけ下の作成処理へ進む。
        if ($candidates.Count -gt 0) { return $candidates[0] }
        $pages = @($targets | Where-Object { Test-YakuUserPageTarget -Target $_ })
        $auth = @($pages | Where-Object { Test-YakuAuthUrl -Url ([string]$_.url) -Selectors $Selectors })
        if ($auth.Count -gt 0) { return $auth[0] }
        if ($pages.Count -gt 0) { return $pages[0] }
    }
    if ($candidates.Count -gt 0) {
        $keep = $candidates[0]
        foreach ($extra in @($candidates | Select-Object -Skip 1)) {
            try { $null = Invoke-YakuCdpHttp -Port $Port -Path ('/json/close/' + [string]$extra.id) } catch {}
        }
        return $keep
    }
    # 既存タブが無い：サインイン画面のタブがあればそれを使う。なければ 1 枚だけ作る。
    $auth = @($targets | Where-Object { [string]$_.type -eq 'page' -and (Test-YakuAuthUrl -Url ([string]$_.url) -Selectors $Selectors) })
    if ($auth.Count -gt 0) { return $auth[0] }
    $url = [Uri]::EscapeDataString([string]$Selectors.entryUrl)
    $created = $null
    try { $created = Invoke-YakuCdpHttp -Port $Port -Path "/json/new?$url" -Method 'PUT' | ConvertFrom-Json } catch { $created = Invoke-YakuCdpHttp -Port $Port -Path "/json/new?$url" | ConvertFrom-Json }
    return $created
}

function Test-YakuUserPageTarget {
    # type=page かつ Edge 内部ページ（edge:// ・ devtools:// ・ chrome:// ・ 拡張機能）以外。
    param($Target)
    if ([string]$Target.type -ne 'page') { return $false }
    $u = [string]$Target.url
    return -not ($u -match '^(?i)(edge|devtools|chrome|chrome-extension|extension):')
}

function Test-YakuCopilotTargetCandidate {
    param($Target, $Selectors)
    if ([string]$Target.type -ne 'page') { return $false }
    $u = $null
    if (-not [Uri]::TryCreate([string]$Target.url, [UriKind]::Absolute, [ref]$u)) { return $false }
    foreach ($h in @($Selectors.allowedHosts)) { if ($u.Host -ieq [string]$h) { return $true } }
    return $false
}

# ---------------------------------------------------------------- CDP WebSocket

function Connect-YakuWebSocket {
    param([Parameter(Mandatory=$true)][string]$Url, [int]$TimeoutSeconds = 15)
    $ws = New-Object System.Net.WebSockets.ClientWebSocket
    $cts = New-Object System.Threading.CancellationTokenSource
    $cts.CancelAfter([TimeSpan]::FromSeconds($TimeoutSeconds))
    try { $null = $ws.ConnectAsync([Uri]$Url, $cts.Token).GetAwaiter().GetResult() }
    catch { try { $ws.Dispose() } catch {}; throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Edge に接続できません。' -Detail $_.Exception.Message) }
    finally { $cts.Dispose() }
    return $ws
}

function Receive-YakuWsMessage {
    param($WebSocket, [int]$TimeoutSeconds = 30)
    $buffer = New-Object byte[] 65536
    $ms = New-Object IO.MemoryStream
    $cts = New-Object System.Threading.CancellationTokenSource
    $cts.CancelAfter([TimeSpan]::FromSeconds([Math]::Max(1, $TimeoutSeconds)))
    try {
        do {
            $seg = New-Object 'System.ArraySegment[byte]' (,$buffer)
            $res = $WebSocket.ReceiveAsync($seg, $cts.Token).GetAwaiter().GetResult()
            if ($res.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'CDP 接続が閉じられました。') }
            if ($res.Count -gt 0) { $ms.Write($buffer, 0, $res.Count) }
        } while (-not $res.EndOfMessage)
        return [Text.Encoding]::UTF8.GetString($ms.ToArray())
    } catch {
        if ($cts.IsCancellationRequested) { return $null }
        throw
    } finally { $cts.Dispose(); $ms.Dispose() }
}

function Send-YakuCdpRequest {
    param($WebSocket, [string]$Method, [hashtable]$Params = @{})
    $id = $script:YakuCdpNextId; $script:YakuCdpNextId++
    $payload = @{ id = $id; method = $Method; params = $Params } | ConvertTo-Json -Depth 30 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
    $seg = New-Object 'System.ArraySegment[byte]' (,$bytes)
    $cts = New-Object System.Threading.CancellationTokenSource
    $cts.CancelAfter([TimeSpan]::FromSeconds(15))
    try { $null = $WebSocket.SendAsync($seg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $cts.Token).GetAwaiter().GetResult() } finally { $cts.Dispose() }
    return $id
}

function Invoke-YakuCdp {
    param([string]$WsUrl, [string]$Method, [hashtable]$Params = @{}, [int]$TimeoutSeconds = 30)
    $ws = Connect-YakuWebSocket -Url $WsUrl
    try {
        $id = Send-YakuCdpRequest -WebSocket $ws -Method $Method -Params $Params
        $dl = New-YakuDeadline -Seconds $TimeoutSeconds
        while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
            $msg = Receive-YakuWsMessage -WebSocket $ws -TimeoutSeconds ([Math]::Max(1, [int](([DateTime]$dl.DeadlineUtc - [DateTime]::UtcNow).TotalSeconds)))
            if ($null -eq $msg) { break }
            $obj = $null
            try { $obj = $msg | ConvertFrom-Json } catch { continue }
            if ($obj.PSObject.Properties.Name -contains 'id' -and [int]$obj.id -eq $id) { return $obj }
            if ([string]$obj.method -eq 'Page.javascriptDialogOpening') { $null = Send-YakuCdpRequest -WebSocket $ws -Method 'Page.handleJavaScriptDialog' -Params @{ accept = $true } }
        }
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答がありません。' -Detail "CDP timeout: $Method")
    } finally { try { $ws.Dispose() } catch {} }
}

function Invoke-YakuCdpEval {
    param([string]$WsUrl, [string]$Expression, [int]$TimeoutSeconds = 30)
    $resp = Invoke-YakuCdp -WsUrl $WsUrl -Method 'Runtime.evaluate' -Params @{ expression = $Expression; awaitPromise = $true; returnByValue = $true; userGesture = $true } -TimeoutSeconds $TimeoutSeconds
    if ($resp.error) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面を操作できません。' -Detail ($resp.error | ConvertTo-Json -Compress)) }
    if ($resp.result.exceptionDetails) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 画面の操作に失敗しました。' -Detail ($resp.result.exceptionDetails | ConvertTo-Json -Compress -Depth 6)) }
    return $resp.result.result.value
}

# ---------------------------------------------------------------- DOM ライブラリ（selectors.json 駆動）

function Get-YakuCopilotDomLibrary {
    param($Selectors = $null)
    if ($null -eq $Selectors) { $Selectors = Get-YakuSelectors }
    $json = $Selectors | ConvertTo-Json -Depth 6 -Compress
    $js = @'
(function(S){
  if (window.__yakuDom && window.__yakuDom.v === S.__v) return window.__yakuDom;
  var vis=function(e){if(!e)return false;var d=e.ownerDocument,w=d.defaultView,cs=w.getComputedStyle(e);if(cs.display==='none'||cs.visibility==='hidden')return false;var r=e.getBoundingClientRect();if(r.width>0&&r.height>0)return true;if(d.visibilityState==='hidden'||w.innerWidth===0||w.innerHeight===0){return true;}return false;};
  var docs=function(){var a=[document];var fs=document.querySelectorAll('iframe');for(var i=0;i<fs.length;i++){try{if(fs[i].contentDocument)a.push(fs[i].contentDocument);}catch(e){}}return a;};
  var all=function(sel){var out=[];docs().forEach(function(d){try{Array.prototype.push.apply(out,Array.prototype.slice.call(d.querySelectorAll(sel)));}catch(e){}});return out;};
  var first=function(sels){for(var i=0;i<sels.length;i++){var c=all(sels[i]);for(var j=0;j<c.length;j++){if(vis(c[j]))return c[j];}}return null;};
  var labelsOf=function(el){var a=[(el.getAttribute('aria-label')||''),(el.getAttribute('title')||''),(el.innerText||el.textContent||'')];return a.map(function(x){return String(x).replace(/\s+/g,' ').trim();});};
  var exact=function(el,list){var ls=labelsOf(el);for(var i=0;i<ls.length;i++){if(!ls[i])continue;for(var j=0;j<list.length;j++){if(ls[i].toLowerCase()===String(list[j]).toLowerCase())return ls[i];}}return null;};
  var excluded=function(el,re){if(!re)return false;var r=new RegExp(re,'i');var ls=labelsOf(el);for(var i=0;i<ls.length;i++){if(r.test(ls[i]))return true;}return false;};
  var enabled=function(el){return !el.disabled&&el.getAttribute('aria-disabled')!=='true';};
  var clickables=function(){return all('button,a,[role="button"],[role="menuitem"]').filter(vis);};
  var composer=function(){return first(S.composerSelectors||[]);};
  var compText=function(c){if(!c)return '';var v=(c.value!==undefined&&c.tagName==='TEXTAREA')?c.value:(c.innerText||c.textContent||'');return String(v);};
  var turnCount=function(){var sels=(S.assistantMessageSelectors||[]).concat(S.userMessageSelectors||[]);var seen=[];sels.forEach(function(s){all(s).forEach(function(e){if(seen.indexOf(e)<0)seen.push(e);});});return seen.length;};
  var stopBtn=function(){var bs=clickables();for(var i=0;i<bs.length;i++){if(exact(bs[i],S.stopGeneratingLabels||[]))return bs[i];}return null;};
  var sendBtn=function(){var bs=clickables();for(var i=0;i<bs.length;i++){var b=bs[i];if(!exact(b,S.sendButtonExactLabels||[]))continue;if(excluded(b,S.sendButtonExcludeRegex))continue;return b;}return null;};
  var newChatBtn=function(){var bs=clickables();for(var i=0;i<bs.length;i++){var b=bs[i];var l=exact(b,S.newChatExactLabels||[]);if(!l)continue;if(excluded(b,S.newChatExcludeRegex))continue;if(!enabled(b))continue;return {el:b,label:l};}return null;};
  var signinDom=function(){var s=S.signinDomSelectors||[];for(var i=0;i<s.length;i++){var c=all(s[i]);for(var j=0;j<c.length;j++){if(vis(c[j]))return s[i];}}return '';};
  var lib={v:S.__v,
    state:function(){var c=composer();var t=compText(c).replace(/[\s​-‏﻿]+/g,'');var sb=sendBtn();
      return {url:String(location.href),composer:!!c,composerEmpty:t.length===0,turns:turnCount(),signinDom:signinDom(),stop:!!stopBtn(),send:!!sb,sendEnabled:!!(sb&&enabled(sb)),title:String(document.title||'')};},
    fresh:function(dry){var st=lib.state();
      if(st.turns===0&&st.composer&&st.composerEmpty){return {action:'already_fresh',clicked:''};}
      var nb=newChatBtn(); if(nb){ if(!dry){nb.el.click();} return {action:'clicked',clicked:nb.label}; }
      return {action:'navigate',clicked:''};},
    setText:function(text){var c=composer();if(!c)return {ok:false,reason:'no_composer'};c.focus();
      if(c.tagName==='TEXTAREA'){var setter=Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype,'value').set;setter.call(c,text);c.dispatchEvent(new Event('input',{bubbles:true}));return {ok:true,mode:'textarea'};}
      try{var sel=c.ownerDocument.getSelection();var rg=c.ownerDocument.createRange();rg.selectNodeContents(c);sel.removeAllRanges();sel.addRange(rg);
        var dt=new DataTransfer();dt.setData('text/plain',text);var ev=new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true});c.dispatchEvent(ev);
        if(!ev.defaultPrevented){c.ownerDocument.execCommand('insertText',false,text);} }catch(e){return {ok:false,reason:String(e)};}
      return {ok:true,mode:'paste'};},
    readText:function(){return compText(composer());},
    send:function(dry){var b=sendBtn();if(!b)return {ok:false,label:''};if(!enabled(b))return {ok:false,label:exact(b,S.sendButtonExactLabels),disabled:true};if(!dry)b.click();return {ok:true,label:exact(b,S.sendButtonExactLabels)};},
    readReply:function(){var sels=S.assistantMessageSelectors||[];var last=null;sels.forEach(function(s){var c=all(s);if(c.length){var e=c[c.length-1];if(!last||(last.compareDocumentPosition(e)&Node.DOCUMENT_POSITION_FOLLOWING))last=e;}});
      return {found:!!last,text:last?String(last.innerText||last.textContent||''):'',stop:!!stopBtn(),turns:turnCount()};}
  };
  window.__yakuDom=lib; return lib;
})(__SEL__)
'@
    $sel = $Selectors | ConvertTo-Json -Depth 6 | ConvertFrom-Json
    $sel | Add-Member -NotePropertyName '__v' -NotePropertyValue ([string]$json.GetHashCode()) -Force
    return $js.Replace('__SEL__', ($sel | ConvertTo-Json -Depth 6 -Compress))
}

function Invoke-YakuCopilotDom {
    param([string]$WsUrl, [string]$Call, $Selectors = $null, [int]$TimeoutSeconds = 20)
    $lib = Get-YakuCopilotDomLibrary -Selectors $Selectors
    $expr = '(function(){var L=' + $lib + ';return JSON.stringify(' + $Call + ');})()'
    $raw = Invoke-YakuCdpEval -WsUrl $WsUrl -Expression $expr -TimeoutSeconds $TimeoutSeconds
    if ($null -eq $raw) { return $null }
    return ($raw | ConvertFrom-Json)
}

function ConvertFrom-YakuCopilotReplyText {
    # ゼロ幅制御文字（U+200B..U+200F, U+FEFF）と防御的 Markdown バックスラッシュエスケープを除去する。
    param([AllowNull()][string]$Text)
    $t = [string]$Text
    $t = [regex]::Replace($t, '[​-‏﻿]', '')
    $t = [regex]::Replace($t, '\\([\\`*_{}\[\]()#+\-.!|<>~])', '$1')
    $t = $t.Replace("`r`n", "`n")
    return $t
}

function Get-YakuReplyBody {
    # 終端マーカー YAKULINGO_END:<request_id> までを返す。無ければ $null。
    param([AllowNull()][string]$Text, [string]$RequestId)
    $t = ConvertFrom-YakuCopilotReplyText $Text
    $marker = 'YAKULINGO_END:' + $RequestId
    $idx = $t.LastIndexOf($marker)
    if ($idx -lt 0) { return $null }
    return $t.Substring(0, $idx).TrimEnd()
}

function Get-YakuCopilotPageState {
    param([string]$WsUrl, $Selectors)
    $st = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors
    $url = [string]$st.url
    $signin = (Test-YakuAuthUrl -Url $url -Selectors $Selectors) -or -not [string]::IsNullOrEmpty([string]$st.signinDom)
    $st | Add-Member -NotePropertyName 'allowed' -NotePropertyValue (Test-YakuCopilotUrl -Url $url -Selectors $Selectors) -Force
    $st | Add-Member -NotePropertyName 'signinRequired' -NotePropertyValue ([bool]$signin) -Force
    return $st
}

function Invoke-YakuCopilotFreshChat {
    # B3/B4：空の /home・/chat ではボタンを一切押さず already_fresh で通過。厳密一致ラベルのみクリックし、
    # 見つからなければ曖昧一致を使わず Page.navigate でベース URL へ遷移、会話 0 件を確認する。
    param([string]$WsUrl, $Selectors)
    $r = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.fresh(false)' -Selectors $Selectors
    if ([string]$r.action -eq 'already_fresh') { return $r }
    if ([string]$r.action -eq 'clicked') {
        $dl = New-YakuDeadline -Seconds 6
        while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
            Start-Sleep -Milliseconds 400
            $st = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.state()' -Selectors $Selectors
            if ([int]$st.turns -eq 0 -and $st.composer) { return $r }
        }
    }
    $null = Invoke-YakuCdp -WsUrl $WsUrl -Method 'Page.navigate' -Params @{ url = [string]$Selectors.entryUrl } -TimeoutSeconds 30
    $dl = New-YakuDeadline -Seconds 30
    while (-not (Test-YakuDeadlineExpired -Deadline $dl)) {
        Start-Sleep -Milliseconds 700
        try {
            $st = Get-YakuCopilotPageState -WsUrl $WsUrl -Selectors $Selectors
            if ($st.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
            if ([int]$st.turns -eq 0 -and $st.composer) { return [pscustomobject]@{ action = 'navigated'; clicked = '' } }
        } catch { if ((Get-YakuErrorCode $_) -eq 'ERR_COPILOT_SIGNIN_REQUIRED') { throw } }
    }
    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '新しいチャットを開けませんでした。')
}

function Get-YakuCompactText { param([string]$Text) return ([regex]::Replace([string]$Text, '[\s​-‏﻿]+', '')) }

function Set-YakuCopilotPrompt {
    # Lexical 入力検証：空白・改行を除いた本文一致。許容差 Max(16, 期待長 * 0.10)。
    param([string]$WsUrl, [string]$Prompt, $Selectors)
    $arg = ConvertTo-Json -InputObject $Prompt -Compress
    $null = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call ("L.setText($arg)") -Selectors $Selectors
    Start-Sleep -Milliseconds 300
    $now = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.readText()' -Selectors $Selectors
    $expected = Get-YakuCompactText $Prompt
    $actual = Get-YakuCompactText ([string]$now)
    $tol = [Math]::Max(16, [int]($expected.Length * 0.10))
    if ([Math]::Abs($expected.Length - $actual.Length) -le $tol -and $actual.Length -gt 0) { return $true }
    # 貼り付けが効かない場合は Input.insertText で入れ直す。
    $null = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.setText("")' -Selectors $Selectors
    $null = Invoke-YakuCdp -WsUrl $WsUrl -Method 'Input.insertText' -Params @{ text = $Prompt }
    Start-Sleep -Milliseconds 300
    $now = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.readText()' -Selectors $Selectors
    $actual = Get-YakuCompactText ([string]$now)
    return ([Math]::Abs($expected.Length - $actual.Length) -le $tol -and $actual.Length -gt 0)
}

function Wait-YakuCopilotReply {
    # 応答完了：「停止」ボタン消滅 ＋ 最終行の YAKULINGO_END:<request_id> 到達の両成立。
    param([string]$WsUrl, [string]$RequestId, $Selectors, [int]$TimeoutSeconds = 240, [scriptblock]$ShouldCancel = $null)
    $dl = New-YakuDeadline -Seconds $TimeoutSeconds
    $stable = 0; $lastLen = -1
    while (-not (Test-YakuDeadlineExpired -Deadline $dl -ExpectedTickSeconds 1)) {
        if ($ShouldCancel -and (& $ShouldCancel)) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
        Start-Sleep -Milliseconds 1000
        $r = Invoke-YakuCopilotDom -WsUrl $WsUrl -Call 'L.readReply()' -Selectors $Selectors
        if (-not $r.found) { continue }
        $body = Get-YakuReplyBody -Text ([string]$r.text) -RequestId $RequestId
        if ($null -ne $body -and -not $r.stop) {
            if ($body.Length -eq $lastLen) { $stable++ } else { $stable = 0; $lastLen = $body.Length }
            if ($stable -ge 1) { return $body }
        }
    }
    throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot の応答が時間内に完了しませんでした。')
}

function Send-YakuCopilotPrompt {
    <#
      送信ボタンを押す。貼り付け直後は Copilot 側の入力検証が終わるまで送信ボタンが disabled のことがあるため、
      disabled の間は 250ms 間隔で最大 3 秒待って押し直す（ボタン自体が無い場合は待たない）。
    #>
    param([string]$WsUrl, $Selectors, [int]$MaxWaitMs = 3000, [int]$IntervalMs = 250, [scriptblock]$Invoker = $null)
    if ($null -eq $Invoker) { $Invoker = { param($w, $s) Invoke-YakuCopilotDom -WsUrl $w -Call 'L.send(false)' -Selectors $s } }
    $sent = & $Invoker $WsUrl $Selectors
    $waited = 0
    while ($null -ne $sent -and -not [bool]$sent.ok -and [bool]$sent.disabled -and $waited -lt $MaxWaitMs) {
        Start-Sleep -Milliseconds $IntervalMs
        $waited += $IntervalMs
        $sent = & $Invoker $WsUrl $Selectors
    }
    if ($null -eq $sent) { return [pscustomobject]@{ ok = $false; label = ''; disabled = $false; waitedMs = $waited } }
    $sent | Add-Member -NotePropertyName 'waitedMs' -NotePropertyValue $waited -Force
    return $sent
}

function Invoke-YakuCopilotTurn {
    param([string]$Prompt, [string]$RequestId, [int]$TimeoutSeconds = 240, [scriptblock]$ShouldCancel = $null)
    $sel = Get-YakuSelectors
    $port = Get-YakuCdpPort
    if (-not (Start-YakuCopilotEdge -Port $port -Selectors $sel)) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot 用の Edge を起動できませんでした。') }
    $target = Select-YakuCopilotTarget -Port $port -Selectors $sel
    if ($null -eq $target) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot のタブが見つかりません。') }
    $ws = [string]$target.webSocketDebuggerUrl
    $st = Get-YakuCopilotPageState -WsUrl $ws -Selectors $sel
    if ($st.signinRequired) { throw (New-YakuCodedException -Code 'ERR_COPILOT_SIGNIN_REQUIRED' -Message 'Copilot へのサインインが必要です。') }
    if (-not $st.allowed) {
        $null = Invoke-YakuCdp -WsUrl $ws -Method 'Page.navigate' -Params @{ url = [string]$sel.entryUrl }
        Start-Sleep -Seconds 3
    }
    $fresh = Invoke-YakuCopilotFreshChat -WsUrl $ws -Selectors $sel
    Write-YakuLog ("Copilot fresh chat: " + [string]$fresh.action)
    if (-not (Set-YakuCopilotPrompt -WsUrl $ws -Prompt $Prompt -Selectors $sel)) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '入力欄へ文章を入れられませんでした。') }
    $sent = Send-YakuCopilotPrompt -WsUrl $ws -Selectors $sel
    if (-not $sent.ok) { throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message '送信ボタンが見つかりません。') }
    return (Wait-YakuCopilotReply -WsUrl $ws -RequestId $RequestId -Selectors $sel -TimeoutSeconds $TimeoutSeconds -ShouldCancel $ShouldCancel)
}

function Get-YakuCopilotStatus {
    # /api/health 用。ready | launching | signin_required | error（モック時は mock）。
    # 状態確認では /json/new を呼ばない（外部 IdP・MFA の途中に 10 秒周期でタブが増えるのを防ぐ）。
    param([switch]$NoLaunch)
    try {
        $sel = Get-YakuSelectors
        $port = Get-YakuCdpPort
        if (-not (Test-YakuCdpAlive -Port $port)) {
            if ($NoLaunch) { return @{ state = 'launching'; message = '接続を確認中…' } }
            if (-not (Start-YakuCopilotEdge -Port $port -Selectors $sel)) { return @{ state = 'error'; message = '接続エラー' } }
        }
        $t = Select-YakuCopilotTarget -Port $port -Selectors $sel -NoCreate
        if ($null -eq $t) { return @{ state = 'launching'; message = '接続を確認中…' } }
        if (Test-YakuAuthUrl -Url ([string]$t.url) -Selectors $sel) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        $st = Get-YakuCopilotPageState -WsUrl ([string]$t.webSocketDebuggerUrl) -Selectors $sel
        if ($st.signinRequired) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        if ($st.allowed -and $st.composer) { return @{ state = 'ready'; message = '準備完了' } }
        # Copilot 以外のページ（社内 IdP・MFA 画面など）に居る＝サインイン操作の途中。
        if (-not $st.allowed -and [string]$t.url -match '^(?i)https?://' -and -not (Test-YakuCopilotTargetCandidate -Target $t -Selectors $sel)) { return @{ state = 'signin_required'; message = 'サインインが必要です' } }
        return @{ state = 'launching'; message = '接続を確認中…' }
    } catch {
        return @{ state = 'error'; message = '接続エラー' }
    }
}

function Invoke-YakuCopilotSignin {
    <#
      POST /api/copilot/signin 本体。翻訳ターン・状態監視と同じ CopilotGate の中で Edge を前面表示し、
      実測した状態を $Shared.Copilot と応答の両方に同じ値で設定する。Edge を起動できなければ error。
    #>
    param($Shared, [int]$GateTimeoutMs = 15000)
    $gate = $null
    if ($null -ne $Shared -and $Shared.ContainsKey('CopilotGate')) { $gate = $Shared.CopilotGate }
    $acquired = $true
    if ($null -ne $gate) { $acquired = $gate.Wait($GateTimeoutMs) }
    if (-not $acquired) {
        # 翻訳ターンが Copilot を使用中。状態は変えずに現在値を返す。
        $cur = $Shared.Copilot
        return @{ state = [string]$cur.state; message = [string]$cur.message }
    }
    try {
        if (-not (Start-YakuCopilotEdge -Show)) {
            $st = @{ state = 'error'; message = 'Copilot 用の Edge を起動できませんでした。' }
        } else {
            $null = Show-YakuCopilotEdgeWindow
            $st = Get-YakuCopilotStatus -NoLaunch
            if ([string]$st.state -eq 'signin_required') { $st = @{ state = 'signin_required'; message = 'Edge ウィンドウでサインインしてください' } }
        }
        if ($null -ne $Shared) { $Shared.Copilot = $st }
        return $st
    } finally { if ($null -ne $gate) { [void]$gate.Release() } }
}

# ---------------------------------------------------------------- モック翻訳（-UseMockTranslator）

function Get-YakuMockWord {
    param([string]$Text)
    $md5 = [Security.Cryptography.MD5]::Create()
    try { $h = $md5.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text)) } finally { $md5.Dispose() }
    $words = @('Sales','Profit','Cost','Market','Volume','Plan','Result','Impact','Factor','Region','Model','Change','Review','Target','Outlook','Trend')
    return $words[$h[0] % $words.Count] + ' ' + $words[$h[1] % $words.Count].ToLowerInvariant()
}

function ConvertTo-YakuMockEnglish {
    param([string]$Text)
    $g = Get-YakuGlossary
    $out = [string]$Text
    # 用語集の日本語→英語（最長一致）。
    $terms = New-Object System.Collections.Generic.List[object]
    foreach ($k in $g.Exact.Keys) { if ((Test-YakuHasJapanese $k) -and $k.Length -ge 2) { $terms.Add([pscustomobject]@{ K = $k; V = [string]$g.Exact[$k] }) } }
    foreach ($t in @($terms | Sort-Object { $_.K.Length } -Descending)) { if ($out.Contains($t.K)) { $out = $out.Replace($t.K, ' ' + $t.V + ' ') } }
    $out = $out.Replace('、', ', ').Replace('。', '. ').Replace('：', ': ').Replace('「', '"').Replace('」', '"')
    $out = [regex]::Replace($out, '[぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ々〆ー]+', { param($m) ' ' + (Get-YakuMockWord $m.Value) + ' ' })
    $out = [regex]::Replace($out, '[ ]{2,}', ' ')
    $out = [regex]::Replace($out, ' +([,.:;)\]])', '$1')
    $out = [regex]::Replace($out, '([(\[]) +', '$1')
    $lines = $out -split "`n" | ForEach-Object { $_.Trim() }
    return ($lines -join "`n")
}

function Invoke-YakuMockReorderTags {
    # 語順が逆転する日→英を模擬：最初のタグ付きスパンを文末へ移す。
    param([string]$Text)
    $m = [regex]::Match($Text, '⟪s(\d+)⟫.*?⟪/s\1⟫')
    if (-not $m.Success -or $Text.Contains("`n")) { return $Text }
    $rest = ($Text.Remove($m.Index, $m.Length)).Trim()
    if ($rest -eq '') { return $Text }
    return ($rest.TrimEnd('.') + ' ' + $m.Value).Trim()
}

function Add-YakuMockLog {
    param([string]$Kind, [string[]]$Ids)
    $log = [string]$env:YAKULINGO_MOCK_LOG
    if ([string]::IsNullOrWhiteSpace($log)) { return }
    $line = (@{ kind = $Kind; ids = @($Ids); at = (Get-Date).ToString('o') } | ConvertTo-Json -Compress)
    $fs = New-Object IO.FileStream($log, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
    try { $b = [Text.Encoding]::UTF8.GetBytes($line + "`n"); $fs.Write($b, 0, $b.Length) } finally { $fs.Dispose() }
}

function Invoke-YakuMockTranslator {
    <#
      決定論的なモック。応答契約（[[ID:n]] / AUDIT_ALL_OK / [[FIX:n]] / YAKULINGO_END）を実 Copilot と同じ形で返す。
      故障注入（テスト専用）：MOCKDROP=伏せ字を常に落とす / MOCKFLAKY=初回だけ落とす / MOCKTAGBREAK=閉じタグを落とす /
                             MOCKAUDITFIX=Pass 2 で修正提案を返す / MOCKCUT=短縮で否定と数値を落とす
    #>
    param([string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en')
    $delay = 0
    if (-not [string]::IsNullOrWhiteSpace([string]$env:YAKULINGO_MOCK_DELAY_MS)) { $delay = [int]$env:YAKULINGO_MOCK_DELAY_MS }
    if ($delay -gt 0) { Start-Sleep -Milliseconds $delay }
    if ($null -eq $script:YakuMockSeen) { $script:YakuMockSeen = @{} }
    $sb = New-Object System.Text.StringBuilder
    if ($Kind -eq 'audit') {
        $fixes = New-Object System.Collections.Generic.List[string]
        foreach ($m in [regex]::Matches($Prompt, '(?ms)^\[\[ID:(\d+)\]\]\s*SOURCE:\s*(.*?)\r?\n\s*TRANSLATION:\s*(.*?)(?=^\[\[ID:|\z)')) {
            if ($m.Groups[2].Value -match 'MOCKAUDITFIX') { $fixes.Add(('[[FIX:{0}]] type=omission || {1} (reviewed)' -f $m.Groups[1].Value, $m.Groups[3].Value.Trim())) }
        }
        Add-YakuMockLog -Kind 'audit' -Ids @([regex]::Matches($Prompt, '\[\[ID:(\d+)\]\]') | ForEach-Object { $_.Groups[1].Value })
        if ($fixes.Count -eq 0) { [void]$sb.AppendLine('AUDIT_ALL_OK') } else { foreach ($f in $fixes) { [void]$sb.AppendLine($f) } }
        [void]$sb.Append('YAKULINGO_END:' + $RequestId)
        return $sb.ToString()
    }
    if ($Kind -eq 'shorten') {
        $cur = [regex]::Match($Prompt, '(?ms)CURRENT TRANSLATION\r?\n(.*?)\r?\n\r?\nOUTPUT FORMAT').Groups[1].Value.Trim()
        $short = $cur
        foreach ($pair in @(@('Variable Profit','VP'),@('Operating Profit','OP'),@(' per ','/'),@('Vehicle','Veh.'),@('excluding','excl.'),@('including','incl.'),@('approximately','approx.'),@('Environmental Regulation','Env. Reg.'),@(' the ',' '))) { $short = $short.Replace($pair[0], $pair[1]) }
        if ($short -eq $cur -and $cur.Length -gt 12) { $short = [regex]::Replace($cur, '\s*\([^()⟦⟧]*\)\s*$', '') }
        if ($cur -match 'MOCKCUT') { $short = [regex]::Replace([regex]::Replace($cur, '(?i)\bnot\s+', ''), '\(?⟦#[A-Z]{3}⟧\)?\s*', '') }
        Add-YakuMockLog -Kind 'shorten' -Ids @('1')
        [void]$sb.AppendLine('[[ID:1]] ' + $short)
        [void]$sb.Append('YAKULINGO_END:' + $RequestId)
        return $sb.ToString()
    }
    $ids = New-Object System.Collections.Generic.List[string]
    $itemsSection = $Prompt
    $cut = $Prompt.IndexOf("`nOUTPUT FORMAT")
    if ($cut -lt 0) { $cut = $Prompt.IndexOf("`n出力形式") }
    if ($cut -gt 0) { $itemsSection = $Prompt.Substring(0, $cut) }
    foreach ($m in [regex]::Matches($itemsSection, '(?ms)^\[\[ID:(\d+)\]\]\s*\[[^\]\r\n]*\]\s?(.*?)(?=^\[\[ID:|\z)')) {
        $id = $m.Groups[1].Value
        $src = $m.Groups[2].Value.TrimEnd("`r", "`n", ' ')
        $ids.Add($id)
        if ($Direction -eq 'en_to_ja') {
            $t = $src
            $g = Get-YakuGlossary
            foreach ($k in @($g.Reverse.Keys | Sort-Object Length -Descending)) { if ($k.Length -ge 3) { $t = [regex]::Replace($t, '(?i)(?<![A-Za-z])' + [regex]::Escape($k) + '(?![A-Za-z])', [string]$g.Reverse[$k]) } }
            $t = [regex]::Replace($t, '\((⟦#[A-Z]{3}⟧)\)\s*oku', '▲$1億円')
            $t = [regex]::Replace($t, '(⟦#[A-Z]{3}⟧)\s*oku', '$1億円')
            $t = '（訳）' + $t
        } else {
            $t = ConvertTo-YakuMockEnglish -Text $src
            $t = Invoke-YakuMockReorderTags -Text $t
            if ($t -match '^[a-z]') { $t = $t.Substring(0, 1).ToUpperInvariant() + $t.Substring(1) }
        }
        $key = $src.GetHashCode().ToString()
        if ($src -match 'MOCKDROP' -or ($src -match 'MOCKFLAKY' -and -not $script:YakuMockSeen.ContainsKey($key))) { $t = [regex]::Replace($t, '⟦#[A-Z]{3}⟧', '') }
        if ($src -match 'MOCKTAGBREAK') { $t = [regex]::Replace($t, '⟪/s\d+⟫', '') }
        $script:YakuMockSeen[$key] = $true
        $t = $t.Replace('MOCKDROP', 'MOCKDROP').Replace("`r", '')
        [void]$sb.AppendLine('[[ID:' + $id + ']] ' + $t)
    }
    Add-YakuMockLog -Kind 'translate' -Ids @($ids.ToArray())
    [void]$sb.Append('YAKULINGO_END:' + $RequestId)
    return $sb.ToString()
}

# ---------------------------------------------------------------- 翻訳ターン（モック／実 Copilot・再試行上限）

function New-YakuRequestId { return ('r' + [guid]::NewGuid().ToString('N').Substring(0, 10)) }

function Invoke-YakuTranslatorTurn {
    <#
      1 ターン送受信。実 Copilot は「チャットリセット → 再送 → Edge CDP 再接続」の最大 3 回で打ち切り、
      失敗時は ERR_COPILOT_UNREACHABLE / ERR_COPILOT_SIGNIN_REQUIRED を投げる（無限ループしない）。
    #>
    param($Shared, [string]$Prompt, [string]$RequestId, [string]$Kind = 'translate', [string]$Direction = 'ja_to_en', [scriptblock]$ShouldCancel = $null)
    $useMock = $false
    if ($null -ne $Shared -and $Shared.ContainsKey('UseMock')) { $useMock = [bool]$Shared.UseMock }
    if ([string]$env:YAKULINGO_USE_MOCK -eq '1') { $useMock = $true }
    if ($useMock) { return (Invoke-YakuMockTranslator -Prompt $Prompt -RequestId $RequestId -Kind $Kind -Direction $Direction) }
    $gate = $null
    if ($null -ne $Shared -and $Shared.ContainsKey('CopilotGate')) { $gate = $Shared.CopilotGate }
    if ($null -ne $gate) { $null = $gate.Wait() }
    try {
        $lastErr = $null
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            if ($ShouldCancel -and (& $ShouldCancel)) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
            try {
                $r = Invoke-YakuCopilotTurn -Prompt $Prompt -RequestId $RequestId -ShouldCancel $ShouldCancel
                if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'ready'; message = '準備完了' } }
                return $r
            } catch {
                $lastErr = $_
                $code = Get-YakuErrorCode $_
                Write-YakuLog ("Copilot turn failed attempt=$attempt code=$code " + $_.Exception.Message) 'WARN'
                if ($code -eq 'ERR_COPILOT_SIGNIN_REQUIRED') {
                    if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'signin_required'; message = 'サインインが必要です' } }
                    throw
                }
                if ($code -eq 'ERR_JOB_CANCELLED') { throw }
                if ($attempt -eq 3) { break }
                if ($attempt -eq 2) { try { Stop-YakuCopilotEdge; Start-Sleep -Seconds 2 } catch {} }
            }
        }
        if ($null -ne $Shared) { $Shared.Copilot = @{ state = 'error'; message = '接続エラー' } }
        throw (New-YakuCodedException -Code 'ERR_COPILOT_UNREACHABLE' -Message 'Copilot に接続できませんでした。' -Detail ([string]$lastErr.Exception.Message))
    } finally { if ($null -ne $gate) { [void]$gate.Release() } }
}

# ---------------------------------------------------------------- プロンプト構築・応答契約

function Get-YakuPromptTemplate {
    param([string]$Name)
    return [IO.File]::ReadAllText((Join-Path (Get-YakuAppRoot) ('prompts\' + $Name + '.txt')))
}

function Get-YakuUnitRuleText {
    param([string]$UnitMode)
    switch ($UnitMode) {
        'bn' { return 'Amounts already converted to billions are written as ⟦#ABC⟧bn; keep "bn" attached. Standalone unit labels are written as (100M yen) / Unit: 100M yen and must stay so.' }
        '100M_yen' { return 'Amounts in 100 million yen: in sentences write "⟦#ABC⟧ hundred million yen"; in tables and notes keep "⟦#ABC⟧ (100M yen)". Standalone unit labels stay (100M yen).' }
        default { return 'Amounts in 100 million yen are written as "⟦#ABC⟧ oku"; keep "oku" exactly. Standalone unit labels are (oku) / Unit: oku.' }
    }
}

function New-YakuTranslatePrompt {
    param([object[]]$Items, [string]$Direction, [string]$UnitMode, [string]$RequestId, [int]$GlossaryLimit = 48, [string[]]$Corrections = @())
    $tplName = if ($Direction -eq 'en_to_ja') { 'translate_en_to_ja' } else { 'translate_ja_to_en' }
    $tpl = Get-YakuPromptTemplate $tplName
    $itemsSb = New-Object System.Text.StringBuilder
    $allText = New-Object System.Text.StringBuilder
    foreach ($it in $Items) {
        $ctxParts = @('sheet=' + [string]$it.CtxSheet, 'addr=' + [string]$it.Addr, 'role=' + [string]$it.Role)
        if (-not [string]::IsNullOrWhiteSpace([string]$it.CtxText)) { $ctxParts += ('ctx="' + [string]$it.CtxText + '"') }
        [void]$itemsSb.AppendLine(('[[ID:{0}]] [{1}] {2}' -f $it.Id, ($ctxParts -join ' | '), [string]$it.Masked))
        [void]$allText.AppendLine([string]$it.Masked)
    }
    $itemsBlock = $itemsSb.ToString().TrimEnd()
    if ($Corrections.Count -gt 0) { $itemsBlock = $itemsBlock + "`n`nCORRECTIONS REQUIRED (previous attempt failed):`n" + ($Corrections -join "`n") }
    Assert-YakuNumericMaskClean -Text $itemsBlock -Location 'pass1'
    $gl = New-Object System.Text.StringBuilder
    foreach ($m in (Get-YakuPromptGlossaryMatches -Text $allText.ToString() -Direction $Direction -Limit $GlossaryLimit -UnitMode $UnitMode)) { [void]$gl.AppendLine(('- {0} => {1}' -f $m.Source, $m.Target)) }
    if ($gl.Length -eq 0) { [void]$gl.AppendLine('- (none)') }
    return $tpl.Replace('{{UNIT_RULE}}', (Get-YakuUnitRuleText $UnitMode)).Replace('{{GLOSSARY}}', $gl.ToString().TrimEnd()).Replace('{{ITEMS}}', $itemsBlock).Replace('{{REQUEST_ID}}', $RequestId)
}

# Pass 2 の 1 ペア＝ 1 行契約のための可逆改行トークン（' / ' は原文中のスラッシュと区別できず復元できない）。
$script:YakuAuditNewlineToken = '⏎'

function ConvertTo-YakuAuditLine {
    param([AllowNull()][string]$Text)
    return ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", $script:YakuAuditNewlineToken)
}

function ConvertFrom-YakuAuditLine {
    param([AllowNull()][string]$Text)
    return ([string]$Text).Replace($script:YakuAuditNewlineToken, "`n")
}

function New-YakuAuditPrompt {
    param([object[]]$Pairs, [string]$RequestId)
    $tpl = Get-YakuPromptTemplate 'audit_completeness'
    $sb = New-Object System.Text.StringBuilder
    foreach ($p in $Pairs) {
        [void]$sb.AppendLine(('[[ID:{0}]] SOURCE: {1}' -f $p.Id, (ConvertTo-YakuAuditLine ([string]$p.Masked))))
        [void]$sb.AppendLine(('TRANSLATION: {0}' -f (ConvertTo-YakuAuditLine ([string]$p.Translation))))
    }
    $block = $sb.ToString().TrimEnd()
    Assert-YakuNumericMaskClean -Text $block -Location 'pass2'
    return $tpl.Replace('{{PAIRS}}', $block).Replace('{{REQUEST_ID}}', $RequestId)
}

function New-YakuShortenPrompt {
    # 英→日は日本語の短縮指示（shorten_formal_ja）、日→英は英語の短縮指示（shorten_formal）。
    param([string]$MaskedSource, [string]$MaskedCurrent, [string]$Role, [string]$RequestId, [string]$Direction = 'ja_to_en')
    Assert-YakuNumericMaskClean -Text ($MaskedSource + "`n" + $MaskedCurrent) -Location 'shorten'
    $tplName = if ($Direction -eq 'en_to_ja') { 'shorten_formal_ja' } else { 'shorten_formal' }
    $tpl = Get-YakuPromptTemplate $tplName
    return $tpl.Replace('{{ROLE}}', $Role).Replace('{{SOURCE}}', $MaskedSource).Replace('{{CURRENT}}', $MaskedCurrent).Replace('{{REQUEST_ID}}', $RequestId)
}

function Test-YakuShortenCandidate {
    <#
      短縮案の合否（ファイル S4・テキスト共通）。まず通常訳と同じ決定論的監査（NG 語・未訳・空訳・伏せ字・符号）を通し、
      合格した正規化後の訳文で Test-YakuShortenPreservesLogic（否定・条件・比較が落ちていないか）を判定する。
      戻り値：Ok / Text（NG 自動正規化後）/ Reason
    #>
    param([string]$MaskedSource, [string]$Previous, [AllowNull()][string]$Candidate, [string]$Direction = 'ja_to_en', [string[]]$StyleIds = @())
    $audit = Test-YakuTranslationAudit -MaskedSource $MaskedSource -Translation $Candidate -Direction $Direction -StyleIds $StyleIds
    if (-not $audit.Ok) { return [pscustomobject]@{ Ok = $false; Text = $audit.Text; Reason = ('audit:' + ((@($audit.Issues) | ForEach-Object { $_.Code }) -join ',')) } }
    $chk = Test-YakuShortenPreservesLogic -Previous $Previous -Shortened $audit.Text -MaskedSource $MaskedSource -Direction $Direction
    return [pscustomobject]@{ Ok = [bool]$chk.Ok; Text = $audit.Text; Reason = [string]$chk.Reason }
}

function ConvertFrom-YakuItemResponse {
    # [[ID:n]] <訳文>（複数行可）＋ YAKULINGO_END。戻り値：FramingOk / Items(@{id=text}) / Duplicates
    param([AllowNull()][string]$Text, [string]$RequestId)
    $body = Get-YakuReplyBody -Text $Text -RequestId $RequestId
    $items = @{}; $dups = New-Object System.Collections.Generic.List[string]
    if ($null -eq $body) { return [pscustomobject]@{ FramingOk = $false; Items = $items; Duplicates = @() } }
    $body = [regex]::Replace($body, '(?m)^\s*```[a-z]*\s*$', '')
    foreach ($m in [regex]::Matches($body, '(?ms)^\s*\[\[ID:(\d+)\]\][ \t]?(.*?)(?=^\s*\[\[ID:\d+\]\]|\z)')) {
        $id = $m.Groups[1].Value
        $t = ($m.Groups[2].Value -replace "`r", '').Trim("`n", ' ', "`t")
        if ($items.ContainsKey($id)) { $dups.Add($id) } else { $items[$id] = $t }
    }
    return [pscustomobject]@{ FramingOk = ($items.Count -gt 0); Items = $items; Duplicates = @($dups.ToArray()) }
}

function ConvertFrom-YakuAuditResponse {
    param([AllowNull()][string]$Text, [string]$RequestId)
    $body = Get-YakuReplyBody -Text $Text -RequestId $RequestId
    if ($null -eq $body) { return [pscustomobject]@{ FramingOk = $false; AllOk = $false; Fixes = @{} } }
    $fixes = @{}
    foreach ($m in [regex]::Matches($body, '(?m)^\s*\[\[FIX:(\d+)\]\]\s*type=([a-z]+)\s*\|\|\s*(.*)$')) { $fixes[$m.Groups[1].Value] = [pscustomobject]@{ Type = $m.Groups[2].Value; Text = (ConvertFrom-YakuAuditLine ($m.Groups[3].Value.Trim())) } }
    $allOk = $body -match '(?m)^\s*AUDIT_ALL_OK\s*$'
    return [pscustomobject]@{ FramingOk = ($allOk -or $fixes.Count -gt 0); AllOk = [bool]$allOk; Fixes = $fixes }
}

# ---------------------------------------------------------------- 2 パス翻訳エンジン（ファイル／テキスト共通）

function Split-YakuBatches {
    param([object[]]$Items, [int]$MaxItems = 50, [int]$MaxChars = 2800)
    $batches = New-Object System.Collections.Generic.List[object]
    $cur = New-Object System.Collections.Generic.List[object]; $chars = 0; $sheet = $null
    foreach ($it in $Items) {
        $len = ([string]$it.Masked).Length
        if ($cur.Count -gt 0 -and ($cur.Count -ge $MaxItems -or ($chars + $len) -gt $MaxChars -or ($null -ne $sheet -and [string]$it.GroupKey -ne $sheet -and $cur.Count -ge [Math]::Max(1, [int]($MaxItems / 2))))) {
            $batches.Add($cur.ToArray()); $cur = New-Object System.Collections.Generic.List[object]; $chars = 0
        }
        $cur.Add($it); $chars += $len; $sheet = [string]$it.GroupKey
    }
    if ($cur.Count -gt 0) { $batches.Add($cur.ToArray()) }
    return ,$batches
}

function Invoke-YakuPass1Batch {
    <#
      1 バッチの Pass 1 と再試行（設計 5-4-A-3）。
        Attempt 1：フレーミング破損時のみ半分割して 1 回再送
        Attempt 2：不合格項目だけを最大 10 件/回のミニバッチで、失敗理由を添えて再送
        Attempt 3：なお不合格の項目をシートあたり最大 5 件まで単一リトライ
      戻り値：@{ id = @{ Text; Status(ok|kept_source|style_fallback); Issues; Attempts } }
    #>
    param($Shared, [object[]]$Batch, [string]$Direction, [string]$UnitMode, [hashtable]$SingleRetryBudget, [scriptblock]$ShouldCancel = $null)
    $results = @{}
    $byId = @{}; foreach ($it in $Batch) { $byId[[string]$it.Id] = $it }
    $runTurn = {
        param([object[]]$items, [string[]]$corr)
        $rid = New-YakuRequestId
        $prompt = New-YakuTranslatePrompt -Items $items -Direction $Direction -UnitMode $UnitMode -RequestId $rid -Corrections $corr
        $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt $prompt -RequestId $rid -Kind 'translate' -Direction $Direction -ShouldCancel $ShouldCancel
        return (ConvertFrom-YakuItemResponse -Text $raw -RequestId $rid)
    }
    $evaluate = {
        param($parsed, [object[]]$items, [int]$attempt)
        $failed = New-Object System.Collections.Generic.List[object]
        foreach ($it in $items) {
            $id = [string]$it.Id
            if ($parsed.Duplicates -contains $id -or -not $parsed.Items.ContainsKey($id)) { $failed.Add([pscustomobject]@{ Item = $it; Reason = "[[ID:$id]] missing or duplicated item"; Audit = $null }); continue }
            $audit = Test-YakuTranslationAudit -MaskedSource $it.Masked -Translation ([string]$parsed.Items[$id]) -Direction $Direction -StyleIds @($it.StyleIds)
            if ($audit.Ok) { $results[$id] = [pscustomobject]@{ Text = $audit.Text; Status = 'ok'; Issues = @(); Attempts = $attempt } }
            else { $failed.Add([pscustomobject]@{ Item = $it; Reason = ("[[ID:$id]] " + (($audit.Issues | ForEach-Object { $_.Message }) -join '; ')); Audit = $audit; Candidate = [string]$parsed.Items[$id] }) }
        }
        return ,$failed
    }
    # Attempt 1
    $parsed = & $runTurn $Batch @()
    if (-not $parsed.FramingOk -and $Batch.Count -gt 1) {
        $half = [int][Math]::Ceiling($Batch.Count / 2)
        $failed = New-Object System.Collections.Generic.List[object]
        foreach ($part in @(@($Batch[0..($half - 1)]), @($Batch[$half..($Batch.Count - 1)]))) {
            $p = & $runTurn $part @()
            foreach ($f in (& $evaluate $p $part 1)) { $failed.Add($f) }
        }
    } else { $failed = & $evaluate $parsed $Batch 1 }
    # Attempt 2：失敗理由つきミニバッチ（最大 10 件）
    $f2 = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $failed.Count; $i += 10) {
        $chunk = @($failed[$i..([Math]::Min($i + 9, $failed.Count - 1))])
        $p = & $runTurn @($chunk | ForEach-Object { $_.Item }) @($chunk | ForEach-Object { $_.Reason })
        foreach ($f in (& $evaluate $p @($chunk | ForEach-Object { $_.Item }) 2)) {
            $prev = $chunk | Where-Object { [string]$_.Item.Id -eq [string]$f.Item.Id } | Select-Object -First 1
            if ($null -eq $f.Audit -and $null -ne $prev.Audit) { $f = $prev }
            $f2.Add($f)
        }
    }
    # Attempt 3：シートあたり最大 5 件の単一リトライ
    $final = New-Object System.Collections.Generic.List[object]
    foreach ($f in $f2) {
        $gk = [string]$f.Item.GroupKey
        if (-not $SingleRetryBudget.ContainsKey($gk)) { $SingleRetryBudget[$gk] = 5 }
        if ([int]$SingleRetryBudget[$gk] -le 0) { $final.Add($f); continue }
        $SingleRetryBudget[$gk] = [int]$SingleRetryBudget[$gk] - 1
        $p = & $runTurn @($f.Item) @($f.Reason)
        foreach ($x in (& $evaluate $p @($f.Item) 3)) { if ($null -eq $x.Audit -and $null -ne $f.Audit) { $x = $f }; $final.Add($x) }
    }
    # ハード打ち切り：数値・符号・未訳が通らなければ原文維持。タグ崩れだけならタグ除去フォールバック。
    foreach ($f in $final) {
        $id = [string]$f.Item.Id
        if ($null -ne $f.Audit -and (Test-YakuNumericSafetyOnly -Audit $f.Audit)) {
            $plain = [regex]::Replace([string]$f.Audit.Text, '⟪/?s\d+⟫', '')
            $results[$id] = [pscustomobject]@{ Text = $plain; Status = 'style_fallback'; Issues = @($f.Audit.Issues); Attempts = 3 }
        } else {
            $results[$id] = [pscustomobject]@{ Text = $null; Status = 'kept_source'; Issues = @($(if ($f.Audit) { $f.Audit.Issues } else { @([pscustomobject]@{ Code = 'missing'; Message = $f.Reason }) })); Attempts = 3 }
        }
    }
    return $results
}

function Test-YakuNeedsPass2 {
    # 数値・符号を含む／否定・条件・比較語を含む／原文 8 文字以上 → Pass 2 対象。
    param($Item)
    $src = [string]$Item.Masked
    if ($src -match '⟦#') { return $true }
    if (Test-YakuHasNegationTrigger $src) { return $true }
    $plain = [regex]::Replace($src, '⟪/?s\d+⟫|\s', '')
    return ($plain.Length -ge 8)
}

function Invoke-YakuPass2Audit {
    <#
      別ターン（Fresh Chat）完全性監査。最大 60 ペア／3,600 文字ずつ。問題なしは AUDIT_ALL_OK。
      [[FIX:n]] は決定論的監査に合格すれば採用（Pass 3 なし）。不合格なら 1 回だけ再要求し、
      なお不合格なら Pass 1 訳を維持して audit_flagged_manual_check を立てる。
      戻り値：@{ id = @{ Text; AutoFixed; Flagged; FixType } }
    #>
    param($Shared, [object[]]$Pairs, [string]$Direction, [int]$MaxPairs = 60, [int]$MaxChars = 3600, [scriptblock]$ShouldCancel = $null)
    $out = @{}
    $batches = New-Object System.Collections.Generic.List[object]
    $cur = New-Object System.Collections.Generic.List[object]; $chars = 0
    foreach ($p in $Pairs) {
        $len = ([string]$p.Masked).Length + ([string]$p.Translation).Length
        if ($cur.Count -gt 0 -and ($cur.Count -ge $MaxPairs -or ($chars + $len) -gt $MaxChars)) { $batches.Add($cur.ToArray()); $cur = New-Object System.Collections.Generic.List[object]; $chars = 0 }
        $cur.Add($p); $chars += $len
    }
    if ($cur.Count -gt 0) { $batches.Add($cur.ToArray()) }
    foreach ($b in $batches) {
        $byId = @{}; foreach ($p in $b) { $byId[[string]$p.Id] = $p }
        $rid = New-YakuRequestId
        $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs $b -RequestId $rid) -RequestId $rid -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
        $parsed = ConvertFrom-YakuAuditResponse -Text $raw -RequestId $rid
        if (-not $parsed.FramingOk) { continue }
        foreach ($id in @($parsed.Fixes.Keys)) {
            if (-not $byId.ContainsKey($id)) { continue }
            $p = $byId[$id]
            $fix = $parsed.Fixes[$id]
            $audit = Test-YakuTranslationAudit -MaskedSource $p.Masked -Translation $fix.Text -Direction $Direction -StyleIds @($p.StyleIds)
            if (-not $audit.Ok) {
                $rid2 = New-YakuRequestId
                $raw2 = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuAuditPrompt -Pairs @($p) -RequestId $rid2) -RequestId $rid2 -Kind 'audit' -Direction $Direction -ShouldCancel $ShouldCancel
                $parsed2 = ConvertFrom-YakuAuditResponse -Text $raw2 -RequestId $rid2
                if ($parsed2.Fixes.ContainsKey($id)) { $audit = Test-YakuTranslationAudit -MaskedSource $p.Masked -Translation $parsed2.Fixes[$id].Text -Direction $Direction -StyleIds @($p.StyleIds) }
                elseif ($parsed2.AllOk) { continue }
            }
            if ($audit.Ok) { $out[$id] = [pscustomobject]@{ Text = $audit.Text; AutoFixed = $true; Flagged = $false; FixType = $fix.Type } }
            else { $out[$id] = [pscustomobject]@{ Text = $null; AutoFixed = $false; Flagged = $true; FixType = $fix.Type; Note = $fix.Text } }
        }
    }
    return $out
}
