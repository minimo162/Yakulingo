# 画面は、起動した検証用ホストを本物の Edge（ヘッドレス）で開いて確かめる。確認の中身は Probe.js にある。
function Copy-BrowserApp([string]$Scenario,[bool]$PublicUpdate,[string]$Book=''){
    $copy="$sandbox\app"
    Copy-Item -LiteralPath $app -Destination $copy -Recurse
    $domSource=[IO.File]::ReadAllText("$app\copilot-bridge\BridgeDom.js")
    $probe='function readBridge(){'+[Environment]::NewLine+$domSource+[Environment]::NewLine+'return {latest,markStaleBanners};}'+[Environment]::NewLine+[IO.File]::ReadAllText("$dev\tests\UiActions.js")+[IO.File]::ReadAllText("$dev\tests\Probe.js")
    $scriptPath="$copy\www\app.js"
    $case=@{scenario=$Scenario;book=$Book}|ConvertTo-Json -Compress
    $watch=@"
'use strict';
const probeCase=$case;
const probeEnabled=$($PublicUpdate|ConvertTo-Json);
const probeRequests=[],probeViolations=[];
document.addEventListener('securitypolicyviolation',event=>probeViolations.push(event.effectiveDirective+' '+event.sourceFile+':'+event.lineNumber));
// 確認を始める前に止められた分も拾う。
new ReportingObserver(list=>{for(const item of list)probeViolations.push('early '+item.body.effectiveDirective);},{types:['csp-violation'],buffered:true}).observe();
window.addEventListener('error',event=>probeViolations.push('error '+event.message));
window.addEventListener('unhandledrejection',event=>probeViolations.push('rejection '+(event.reason?.message||event.reason)));
const probeSend=window.fetch.bind(window);
window.fetch=(input,options)=>{
    const path=new URL(input.url||input,location.href).pathname;
    if(path.startsWith('/api/update/')){
        probeRequests.push(path);
        if(probeEnabled && path==='/api/update/check')return Promise.resolve(Response.json({status:'current',version:'0.0.1'}));
        return Promise.resolve(Response.json({code:'update_disabled'},{status:403}));
    }
    return probeSend(input,options);
};
"@
    [IO.File]::WriteAllText($scriptPath,($watch,[IO.File]::ReadAllText($scriptPath),$probe -join [Environment]::NewLine),[Text.Encoding]::UTF8)
    $copy
}
function Invoke-UiEdge([int]$Width,[int]$Height,[int]$Budget=30000,[int]$Limit=60){
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardOutput=$true
    $start.RedirectStandardError=$true
    $start.FileName=Get-YakuEdge
    $start.Arguments='--headless --no-first-run --disable-background-networking --disable-sync --disable-extensions --disable-gpu --user-data-dir="{0}\profile{1}" --window-size={1},{2} --virtual-time-budget={3} --dump-dom {4}/?token={5}' -f $sandbox,$Width,$Height,$Budget,$base,$info.token
    $child=[Diagnostics.Process]::Start($start)
    $read=$child.StandardOutput.ReadToEndAsync()
    $errors=$child.StandardError.ReadToEndAsync()
    try{
        $null=$child.Handle
        Register-TestProcess $child.Id
        Assert-Phase ($child.WaitForExit($Limit*1000)) 'Edge timeout'
        Assert-Phase ($read.Wait(30000) -and $errors.Wait(30000)) 'browser stream timeout'
        $obs=[regex]::Match($read.Result,'data-observed="([^"]+)"').Groups[1].Value
        Write-Host "Edge $Width $obs"
        Assert-Phase ($obs.StartsWith('PASS ')) "browser $obs"
        $actualWidth=[int]$obs.Split(' ')[1]
        Assert-Phase (($actualWidth -lt 768) -eq ($Width -lt 768)) "unexpected viewport $actualWidth"
    }finally{
        if(!$child.HasExited){$child.Kill();$child.WaitForExit()}
        $child.Dispose()
    }
}
foreach($publicUpdate in $false,$true){
Invoke-Case UI "EdgeSmoke-$publicUpdate" {
    if(!$publicUpdate){$env:YAKULINGO_V0_PUBLIC_UPDATE='0'}
    . "$app\src\Launcher.ps1"
    $copy=Copy-BrowserApp shell $publicUpdate
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check {
        foreach($width in 1100,390){Invoke-UiEdge $width 500 60000 90}
    }
}
}
foreach($scenario in 'translate','lessons','files','settings'){
Invoke-Case UI "Edge-$scenario" {
    . "$app\src\Launcher.ps1"
    $env:YAKU_TEXT_SCENARIO='delay'
    $copy=Copy-BrowserApp $scenario $true
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check {Invoke-UiEdge 1100 800 120000 150}
}
}
Invoke-Case UI 'EdgeWorkbench' {
    # 方眼紙の合成ブックは XlsxLayout.Tests.ps1 と同じ作り方をする。関数の定義だけを取り出し、確認は走らせない。
    $tree=[Management.Automation.Language.Parser]::ParseFile("$dev\tests\XlsxLayout.Tests.ps1",[ref]$null,[ref]$null)
    foreach($part in $tree.FindAll({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -clike '*-Layout*'},$false)){. ([scriptblock]::Create($part.Extent.Text))}
    . "$app\src\Launcher.ps1"
    New-LayoutForm "$sandbox\form.xlsx"
    $copy=Copy-BrowserApp bench $true ([Convert]::ToBase64String([IO.File]::ReadAllBytes("$sandbox\form.xlsx")))
    try{Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check {Invoke-UiEdge 1100 800 400000 300}}
    finally{
        # 検証で起動した非表示の Excel だけを、控えた PID と開始時刻で見分けて終了を待つ。
        if([IO.File]::Exists("$sandbox\excel.txt")){foreach($line in [IO.File]::ReadAllLines("$sandbox\excel.txt")){
            $clock=[Diagnostics.Stopwatch]::StartNew()
            while((Test-LayoutExcel $line) -and $clock.Elapsed.TotalSeconds -lt 60){Start-Sleep -Milliseconds 250}
            Assert-Phase (!(Test-LayoutExcel $line)) 'Excel remains'
        }}
    }
}
