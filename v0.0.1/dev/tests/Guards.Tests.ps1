. "$dev\PdfAssets.ps1"
function Test-ExistingAssets {
    $changed = @(git -C $repo diff --name-only -- V91.60 V92.00 current.txt bootstrap.ps1 New-YakuUploadFolder.ps1)
    Assert-Phase ($LASTEXITCODE -eq 0 -and !$changed.Count) 'protected assets changed'
    $outside = @(git -C $repo diff --name-only HEAD -- . ':(exclude)v0.0.1')
    Assert-Phase ($LASTEXITCODE -eq 0 -and !$outside.Count) 'changes outside version'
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
        'BridgeAttach.ps1' = 'e59245cc9b9a0e49b4d2575240af1c3739a2378183b4f526781ab52a49cc3b96'
        'BridgeCdp.ps1' = '0ac69502c4031bed91c8616be14f85f21500834f2ac886013dbd495ffca8b2b4'
        'BridgeCommon.ps1' = '43055e3f0801af714d7ade5e63de1709bc7158792a55a5512e21312a820edc8c'
        'BridgeCompletion.ps1' = '0ab1b3dadc8124850c78698b27e14b1c24a66e4975a79d2a2f370cba8a7a31d6'
        'BridgeDom.js' = '6ba4037e4f7840ec1aaf706544601dee29adbcffbf1c8fd7a8fd0db7768a030e'
        'BridgeDownload.ps1' = '3e72ce62621488ab972b17ecf298afa0b9857a9c71a55242ff1a6d21938b6f99'
        'BridgeHttp.cs' = '766a1df9910dfa6fe993cab79e67ed3172ba9ad0cd9301d4e5569466d7bd19af'
        'BridgeRequest.ps1' = 'e69e3d1eb4af6ac623734ff5865d2047fa7a3fcd777cd0f5cfbcf5ef0229a96f'
        'BridgeWorker.ps1' = '4ef5e496c0efdefb43d496d233b4641f72c298b31c051e425123341b880b64cf'
        'CopilotBridgeClient.ps1' = 'a7a094a95e38f070924be171c4878cbfceeb5658568a4a9452ec23f298893773'
        'CopilotBridgeServer.ps1' = '6e7c9add94876382491df04831ad4730b534016fe084eef3554668ab99dd9857'
        'CopilotCdpWorker.ps1' = '0e1ac36a4e04e535fb526187901fb28e900998577d2bbb6151a638e16610fecd'
        'CopilotMockTransport.ps1' = '5fa94b20268e58701768852483bb62e63c3f79a3bce59f69a5f5eb699d4dc0a3'
        'JobObject.cs' = 'e7acd1bbaf9d7de04f4bbae5fdf774d4124ef3bbaa853fcc726d31b9c000c03c'
        'Start-CopilotBridge.ps1' = '3d2c007e2667e232e6de67576efd64127e55306b70e501d45bc1f66a6f3c0dc7'
    }
    $dir = "$app\copilot-bridge"
    $lines = [IO.File]::ReadAllLines("$dir\COPILOT_BRIDGE.SOURCE.txt")
    Assert-Phase ($lines -ccontains 'copilot-bridge v0.2.14' -and $lines -ccontains 'commit d2c24947affe88fc7b054e5154d65d0e38afdeec') 'bridge revision'
    $files = @(Get-ChildItem $dir -Recurse -File -Force | Where-Object Name -cne 'COPILOT_BRIDGE.SOURCE.txt')
    Assert-Phase ($files.Count -eq 17 -and $lines.Count -eq 19) 'bridge set size'
    foreach ($name in $expected.Keys) {
        $hash = (Get-FileHash -LiteralPath "$dir\$name").Hash.ToLowerInvariant()
        $record = '^' + $hash + '\s+(?:src/)?' + [regex]::Escape($name) + '$'
        Assert-Phase ($hash -ceq $expected[$name] -and @($lines -cmatch $record).Count -eq 1) "bridge mismatch $name"
        Write-Host "$name $hash"
    }
}
