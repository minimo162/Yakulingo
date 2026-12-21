foreach($force in $false,$true){
    Invoke-Case Server "JobCleanup-$force" {
        $env:YAKULINGO_V0_PUBLIC_UPDATE='1'
        $env:COPILOT_BRIDGE_MOCK_SCENARIO='echo-input'
        $children=[Collections.Generic.List[Diagnostics.Process]]::new()
        $dir="$env:YAKULINGO_V0_DATA_ROOT\bridge\state"
        $canary=[guid]::NewGuid().ToString('N')
        Invoke-TestHost "$app\Start-YakuLingo.ps1" -ForceExit:$force -Check {
            $payload=@{direction='ja_to_en';unitMode='oku';name='sample.csv';data=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("売上$canary,利益"))}
            $id=(Send-TestHttp /api/jobs/file POST $payload $headers).body|ConvertFrom-Json
            Assert-Phase ($id.id -match '^[a-f0-9]{32}$') 'job creation'
            $block=Send-TestHttp /api/update/apply POST @{confirm=$true;version='0.0.2'} $headers
            Assert-Phase ($block.status -eq 409 -and ($block.body|ConvertFrom-Json).code -ceq 'UPDATE_BLOCKED_JOB') 'job guard'
            $watch=[Diagnostics.Stopwatch]::StartNew()
            $events="$dir\mock-events.jsonl"
            while(!(Test-Path $events) -or !([IO.File]::ReadAllText($events) -match '"child"')){
                if($watch.Elapsed.TotalSeconds -gt 25){throw 'no mock child'}
                Start-Sleep -Milliseconds 50
            }
            $mock=@(Get-Content $events -Encoding UTF8|ForEach-Object {$_|ConvertFrom-Json}|Where-Object op -eq child)[0]
            $bridgeInfo=[IO.File]::ReadAllText("$dir\bridge.json")|ConvertFrom-Json
            Register-TestProcess $bridgeInfo.pid
            foreach($childId in $bridgeInfo.pid,$mock.childPid){
                $child=Get-Process -Id $childId
                $null=$child.Handle
                $children.Add($child)
            }
        }
        Assert-Phase ($children.Count -eq 2) 'child count'
        foreach($child in $children){
            try{Assert-Phase ($child.WaitForExit(10000)) 'orphan process'}finally{$child.Dispose()}
        }
        if($force){
            Invoke-TestHost "$app\Start-YakuLingo.ps1" {
                Assert-Phase ((Send-TestHttp /api/ready GET $null $headers).status -eq 200) 'restart'
            }
        }
        foreach($file in Get-ChildItem $sandbox -File -Recurse -Force){
            Assert-Phase (![IO.File]::ReadAllText($file.FullName).Contains($canary)) 'translation remains'
        }
        Write-Host "force=$force bridge=0 mock child=0 canary=0"
    }
}
