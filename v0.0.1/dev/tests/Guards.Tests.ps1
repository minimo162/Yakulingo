. "$dev\PdfAssets.ps1"
function Test-ExistingAssets {
    $current="$repo\current.txt"
    Assert-Phase ([BitConverter]::ToString([IO.File]::ReadAllBytes($current),0,3) -eq 'EF-BB-BF' -and [IO.File]::ReadAllText($current).Trim() -ceq 'v0.0.1') 'current version or BOM'
    foreach($retired in 'V91.60','V92.00'){
        Assert-Phase (!(Test-Path -LiteralPath "$repo\$retired")) "retired version $retired"
    }
    $extra = @(git -C $repo status --porcelain -uall | Where-Object { $_ -match '^\?\? ' -and $_ -notmatch '^\?\? "?(?:v0\.0\.1|\.takt|out)/' })
    Assert-Phase ($LASTEXITCODE -eq 0 -and !$extra.Count) 'unexpected files outside version'
}
function Assert-DistributionContent($Root) {
    $verified=Get-VerifiedPdfAssets $Root
    foreach ($file in Get-ChildItem $Root -Recurse -Force -File) {
        Assert-Phase ($file.Extension -ne '.exe') 'executable included'
        if($verified.ContainsKey($file.FullName)){continue}
        $body = [IO.File]::ReadAllText($file.FullName)
        if($file.FullName.StartsWith("$Root\app\")){
            Assert-Phase ($file.Name -ne 'TestTranslator.ps1' -and $body -notmatch 'inproc-mock|Invoke-YakuMockTranslator|TestTranslator\.ps1|\$Client\.Turns\.Add') 'test translator in app'
        }
        $blocked = @('[a-z]:[\\/]+Users[\\/]+[^\\/%$<{]', '\bgh[pousr]_[a-z0-9]{20,}', 'Bearer\s+[a-z0-9._-]{20,}', '[\w.+-]+@[\w.-]+\.[a-z]{2,}\b','https?://[\w.-]+\.sharepoint\.com/', ('\b'+[regex]::Escape($env:USERNAME)+'\b'))
        foreach ($pattern in $blocked) {
            Assert-Phase ($body -notmatch $pattern) "sensitive data in $($file.Name)"
        }
    }
}
Invoke-Case Guards 'NoExecutablesOrSecrets' { Assert-DistributionContent $versionRoot }
Invoke-Case Guards 'Encoding' {
    $check = Get-Item "$dev\Check-Encoding.ps1"
    & "$PSHOME\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File $check.FullName
    Assert-Phase ($LASTEXITCODE -eq 0) 'encoding check failed'
}
Invoke-Case Guards 'Readme' {
    $readme = [IO.File]::ReadAllText("$versionRoot\README.md")
    foreach ($pattern in 'SharePoint.*\.zip','Zone\.Identifier.*Unblock-File','展開.*YakuLingo\.cmd','SHA256SUMS\.txt.*署名.*TLS.*許可ホスト','Phase 2.*PDF.*HTML.*印刷.*レイアウト.*(維持しな|維持しません|非対応)','Phase 3.*OCR.*確定前.*Copilot.*画像') {
        Assert-Phase ($readme -match $pattern) "missing distribution guidance $pattern"
    }
}
Invoke-Case Guards 'Launcher' {
    Assert-Phase ([IO.File]::ReadAllText("$app\VERSION").Trim() -ceq '0.0.1') 'wrong version'
    $cmd = [IO.File]::ReadAllText("$versionRoot\YakuLingo.cmd")
    Assert-Phase ($cmd -match '(?im)^\s*@?powershell\.exe\s+-STA\s+-NoProfile\s+-ExecutionPolicy\s+Bypass\s+-File\s+"%~dp0app\\Start-YakuLingo\.ps1"') 'launch command'
}
Invoke-Case Guards 'ProductionEntry' {
    . "$app\src\CopilotClient.ps1"
    $rejected=$false
    try{New-YakuCopilotClient -Transport inproc-mock}catch [Management.Automation.ParameterBindingException]{$rejected=$true}
    Assert-Phase $rejected 'test transport accepted'
    $entry="$app\Start-YakuLingo.ps1"
    $params=(Get-Command $entry).Parameters
    Assert-Phase (!(Compare-Object @('NoBrowser','Transport','Selected') @($params.Keys))) 'update override'
    $process=Start-Process "$PSHOME\powershell.exe" -ArgumentList ('-NonInteractive -NoProfile -ExecutionPolicy Bypass -File "{0}" -NoBrowser -Transport inproc-mock' -f $entry) -WindowStyle Hidden -PassThru -RedirectStandardError "$sandbox\invalid.err"
    try{
        $null=$process.Handle
        Register-TestProcess $process.Id
        Assert-Phase ($process.WaitForExit(10000) -and $process.ExitCode -ne 0 -and ([IO.File]::ReadAllText("$sandbox\invalid.err") -replace '\s','').Contains('ParameterArgumentValidationError')) 'production entry accepted test transport'
    }finally{if(!$process.HasExited){$process.Kill();$process.WaitForExit()};$process.Dispose()}
}
Invoke-Case Guards 'BridgeBytes' {
    $expected = @{
        'ArtifactDirectory.cs' = 'ab056813728a27558c2554b343764b87a99951283a4c435ca99905eb80b7559b'
        'BridgeArtifacts.ps1' = '4fdc90a33c919eca439419e9ba0c61f07f438d3811ad208969d0a352cea2a044'
        'BridgeAttach.ps1' = '9b371bb111629bf0633b7595e7262d7154d5f75039e1652de6f6e712cd7ed8f2'
        'BridgeCdp.ps1' = 'c7212e07cd4e2fa48670173d84eeb72f7fefa275f1e97b7570936049fbcc052d'
        'BridgeCommon.ps1' = '752f490c9c91c3602695e28b05e1c22ee468da093b39c7dfe40d2b268565df84'
        'BridgeCompletion.ps1' = '0ab1b3dadc8124850c78698b27e14b1c24a66e4975a79d2a2f370cba8a7a31d6'
        'BridgeDom.js' = '274c27a01f18f61a1b056cb532c02088a610478bba49c42215a1c1bae1252268'
        'BridgeDownload.ps1' = '3e72ce62621488ab972b17ecf298afa0b9857a9c71a55242ff1a6d21938b6f99'
        'BridgeHttp.cs' = '766a1df9910dfa6fe993cab79e67ed3172ba9ad0cd9301d4e5569466d7bd19af'
        'BridgeRequest.ps1' = '25032429924286f18bcba244eccb72a398ea73418c90a91b920a4cdccd9f9713'
        'BridgeWorker.ps1' = '49c69d75730d1ddc10ae28cd577cc690209ea864f5161d4634058c4b19686e86'
        'CopilotBridgeClient.ps1' = '138da5ce539fd6255c6a520937fdef1a4392fa4573556d0930d60414d2fd866f'
        'CopilotBridgeServer.ps1' = '69076827815cf57441f0d2b9aaeff2b8afaba65d97434bf1d88271c8a33780b7'
        'CopilotCdpWorker.ps1' = '046560c920ba726c4223074cd482d40e275dc21aa178dcd989d46b288561dd71'
        'CopilotMockTransport.ps1' = 'cb8bb0f766d5ca206d2dc2fd7ae7f18a841628ae027d66014fe36a3a5b687ba9'
        'JobObject.cs' = 'e7acd1bbaf9d7de04f4bbae5fdf774d4124ef3bbaa853fcc726d31b9c000c03c'
        'Start-CopilotBridge.ps1' = '60984cfdd3ce68be3cbc41b90b0ccbb26fc6614f19ea0db01bf7a4ca93c0b6c4'
    }
    $dir = "$app\copilot-bridge"
    $lines = [IO.File]::ReadAllLines("$dir\COPILOT_BRIDGE.SOURCE.txt")
    Assert-Phase ($lines -ccontains 'copilot-bridge v0.3.3' -and $lines -ccontains 'commit df873490a4c9ca15623d7b698295a227bd267c7b') 'bridge revision'
    $files = @(Get-ChildItem $dir -Recurse -File -Force | Where-Object Name -cne 'COPILOT_BRIDGE.SOURCE.txt')
    Assert-Phase ($files.Count -eq 17 -and $lines.Count -eq 19) 'bridge set size'
    foreach ($name in $expected.Keys) {
        $hash = (Get-FileHash -LiteralPath "$dir\$name").Hash.ToLowerInvariant()
        $record = '^' + $hash + '\s+(?:src/)?' + [regex]::Escape($name) + '$'
        Assert-Phase ($hash -ceq $expected[$name] -and @($lines -cmatch $record).Count -eq 1) "bridge mismatch $name"
        Write-Host "$name $hash"
    }
}
