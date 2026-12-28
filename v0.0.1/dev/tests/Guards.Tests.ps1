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
        'BridgeApi.ps1' = '237d6f7d424823551efec6b22091e6dad2bec2abfdd0bce5153ff453110fcdc1'
        'BridgeArtifacts.ps1' = '4fdc90a33c919eca439419e9ba0c61f07f438d3811ad208969d0a352cea2a044'
        'BridgeAttach.ps1' = '9b371bb111629bf0633b7595e7262d7154d5f75039e1652de6f6e712cd7ed8f2'
        'BridgeCdp.ps1' = '4e2ecb089d9eb049aa44e26c2bbcfa9e372b2b886e59df564ee7b8ab8c8542e3'
        'BridgeCommon.ps1' = '24737a49982b58502841b1e4383d307177e4c531fa433b9782bc6917bf4f7b28'
        'BridgeCompletion.ps1' = 'e99f49ff42a996cbc00c826213c8a5bff13ce31ec30830ca8d2f8752b18df499'
        'BridgeDom.js' = 'eb003fa06f573e14f5fea72bb981edf3e2bd308a1cf3c2037504fe494be1b678'
        'BridgeDownload.ps1' = '3e72ce62621488ab972b17ecf298afa0b9857a9c71a55242ff1a6d21938b6f99'
        'BridgeHttp.cs' = '3a3cdefe7698c5abdc380fc33f9e5dbd24cd0b3f0837ac1f18b093f74f4945a2'
        'BridgeJson.cs' = '343f2a7095c20c0b05461e6618f5d2548640ac6619f7c3679e89f36fe9e277d7'
        'BridgeMessages.ps1' = '68eef77db7a0b06164e3d0aa188b6bc50c23fa2e869956d64d89c75315977ed5'
        'BridgeRequest.ps1' = '55367431a4a925a274f7030df2e00e94878f2546d8097362f296bc590793f10d'
        'BridgeWorker.ps1' = '9cb9266b9e2fa10ba431796093f6c26b8e4b9ee9983bf168a8f8d49060da4a0b'
        'CopilotBridgeClient.ps1' = '9b85a9d0e9faae0e26629bb45e1dc4f531682dba82ff4eccb25719efa5728a38'
        'CopilotBridgeServer.ps1' = 'eb0d0d3eb0da1fba6d2770c8ad2599fc60d58dce21bbfec9a51bc11a4208f636'
        'CopilotCdpWorker.ps1' = 'aa6ef1fc548e5ac6b12125b504e59eaa1c3356548f688569a733ec2fa087d136'
        'CopilotMockTransport.ps1' = 'a74fc93faf644190c0af7c1546f8ae1f4476d9858d1df986fcb5e98d2a80b3df'
        'Get-CopilotBridgeEndpoint.ps1' = '94b2a9c04b6dae513bf334f8b2a6979fa7e61f4fd3ab5cd269c1abba82bfef24'
        'JobObject.cs' = '3e82d95784e20b8bff1338a8d5bc4eda4adc5dbf256d1fb98679fde69cf26383'
        'Start-CopilotBridge.ps1' = '204388b71a55d6963ae9e75d3adb8744848c5ba7ba6d7dc5d478a622f57b80bf'
    }
    $dir = "$app\copilot-bridge"
    $lines = [IO.File]::ReadAllLines("$dir\COPILOT_BRIDGE.SOURCE.txt")
    Assert-Phase ($lines -ccontains 'copilot-bridge v0.4.1' -and $lines -ccontains 'commit 006dd2aefbf98d537e844503eb67e179fd2f3f97') 'bridge revision'
    $files = @(Get-ChildItem $dir -Recurse -File -Force | Where-Object Name -cne 'COPILOT_BRIDGE.SOURCE.txt')
    Assert-Phase ($files.Count -eq 21 -and $lines.Count -eq 23) 'bridge set size'
    foreach ($name in $expected.Keys) {
        $hash = (Get-FileHash -LiteralPath "$dir\$name").Hash.ToLowerInvariant()
        $record = '^' + $hash + '\s+(?:src/)?' + [regex]::Escape($name) + '$'
        Assert-Phase ($hash -ceq $expected[$name] -and @($lines -cmatch $record).Count -eq 1) "bridge mismatch $name"
        Write-Host "$name $hash"
    }
}
