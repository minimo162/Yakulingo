function Wait-OcrFile($Path,$Pattern,$Socket){
    $watch=[Diagnostics.Stopwatch]::StartNew()
    while($true){
        if([IO.File]::Exists($Path)){
            try{
                $reader=[IO.StreamReader]::new([IO.File]::Open($Path,'Open','Read',[IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
                try{if($reader.ReadToEnd() -match $Pattern){return}}finally{$reader.Dispose()}
            }catch [IO.IOException]{
                if(($_.Exception.HResult -band 0xffff) -notin 2,32){throw}
            }
        }
        if($Socket -and $Socket.Available){throw 'capture returned before child startup'}
        if($watch.Elapsed.TotalSeconds -gt 15){throw 'worker checkpoint timeout'}
        Start-Sleep -Milliseconds 50
    }
}
Invoke-Case OcrJobs 'SharedCheckpoint' {
    $path="$sandbox\checkpoint.txt"
    $writer=[IO.File]::Open($path,'Append','Write','Read')
    try{
        $writer.WriteByte(65)
        $writer.Flush()
        Wait-OcrFile $path '^A$'
        $writer.WriteByte(66)
    }finally{$writer.Dispose()}
    Assert-Phase ([IO.File]::ReadAllText($path) -ceq 'AB') 'checkpoint append failed'
}
function Assert-ActiveImage($Route,$Image){
    $root="$env:YAKULINGO_V0_DATA_ROOT\tmp\ocr"
    $items=@(Get-ChildItem $root -Recurse -Force)
    $file="$root\$($Route.Split('/')[-1])\capture.png"
    Assert-Phase ($items.Count -eq 2 -and [Convert]::ToBase64String([IO.File]::ReadAllBytes($file)) -ceq $Image) 'active PNG path, count or bytes'
}
function Set-OcrReply($Source,$Target){
    $env:COPILOT_BRIDGE_MOCK_REPLY="[[SOURCE]]`n$Source`n[[TRANSLATION]]`n$Target"
}
Invoke-Case OcrJobs 'ConfirmationSettings' {
    $file="$env:YAKULINGO_V0_DATA_ROOT\settings.json"
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        Assert-Phase (((Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json).ocrConfirm -ceq 'on') 'default'
        foreach($change in @{ocrConfirm='off'},@{theme='dark'}){
            $r=Send-TestHttp /api/settings POST $change $headers
            Assert-Phase ($r.status -eq 200 -and ($r.body|ConvertFrom-Json).ocrConfirm -ceq 'off') 'partial save'
        }
        $before=(Get-FileHash $file).Hash
        foreach($value in 'x','OFF','',$false){
            $r=Send-TestHttp /api/settings POST @{ocrConfirm=$value} $headers
            Assert-Phase ($r.status -eq 400 -and (Get-FileHash $file).Hash -eq $before) 'invalid setting changed file'
        }
    }
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $saved=(Send-TestHttp /api/settings GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($saved.ocrConfirm -ceq 'off' -and $saved.theme -ceq 'dark') 'restore'
        $r=Send-TestHttp /api/settings POST @{ocrConfirm='on'} $headers
        Assert-Phase (($r.body|ConvertFrom-Json).ocrConfirm -ceq 'on') 'reenable confirmation'
    }
}
Invoke-Case OcrJobs 'CaptureResponse' {
    $image=New-OcrImage
    $env:YAKU_OCR_CAPTURE=@{width=720;height=64;image=$image}|ConvertTo-Json -Compress
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $r=Send-TestHttp $ocrCapture POST @{} $headers
        Assert-Phase ($r.status -eq 200) "capture HTTP $($r.status)"
        $data=$r.body|ConvertFrom-Json
        Assert-Phase ($data.width -eq 720 -and $data.height -eq 64 -and $data.image -ceq $image) 'capture changed'
        Assert-NoOcrTemp
    }
    Assert-OcrPrivacy $image
}
Invoke-Case OcrJobs 'CaptureBoxes' {
    $sample=@{width=720;height=64;image=New-OcrImage;boxes=@(@{x=4;y=6;w=300;h=22;text='Sales -12.5%'},@{x=320;y=7;w=200;h=21;text='Total'})}
    foreach($found in $true,$false){
        if(!$found){$sample.Remove('boxes')}
        $env:YAKU_OCR_CAPTURE=$sample|ConvertTo-Json -Depth 4 -Compress
        Invoke-TestHost $ocrHost -TestApp $app -Check {
            $r=Send-TestHttp $ocrCapture POST @{} $headers
            $data=$r.body|ConvertFrom-Json
            Assert-Phase ($r.status -eq 200 -and $data.PSObject.Properties['boxes']) 'boxes missing from the response'
            $boxes=@($data.boxes | ForEach-Object {'{0},{1},{2},{3},{4}' -f $_.x,$_.y,$_.w,$_.h,$_.text}) -join '|'
            Assert-Phase ($boxes -ceq $(if($found){'4,6,300,22,Sales -12.5%|320,7,200,21,Total'}else{''})) "boxes changed: $boxes"
        }
    }
}
Invoke-Case OcrJobs 'CaptureDimensions' {
    $env:YAKU_OCR_CAPTURE=@{width=719;height=64;image=New-OcrImage}|ConvertTo-Json -Compress
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $r=Send-TestHttp $ocrCapture POST @{} $headers
        $data=$r.body|ConvertFrom-Json
        Assert-Phase ($data.code -ceq 'capture_failed' -and !$data.PSObject.Properties['image']) 'inconsistent dimensions'
        Assert-NoOcrTemp
    }
}
Invoke-Case OcrJobs 'CaptureTimeout' {
    $env:YAKU_OCR_CAPTURE='delay'
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $r=Send-TestHttp $ocrCapture POST @{} $headers
        Assert-Phase (($r.body|ConvertFrom-Json).code -eq 'capture_timeout') 'capture timeout classification'
        $childId=[int][IO.File]::ReadAllText("$sandbox\capture.pid")
        Assert-Phase (!(Get-Process -Id $childId -ErrorAction SilentlyContinue)) 'timed out child remains'
    }
}
Invoke-Case OcrJobs 'ShutdownDuringCapture' {
    $env:YAKU_OCR_CAPTURE='delay'
    $pending=@{}
    try{
        Invoke-TestHost $ocrHost -TestApp $app -Check {
            $pending.socket=[Net.Sockets.TcpClient]::new('127.0.0.1',[int]$port)
            $lines=@("POST $ocrCapture HTTP/1.1","Host: 127.0.0.1:$port",'Content-Length: 2')
            foreach($key in $headers.Keys){$lines+="$key`: $($headers[$key])"}
            $payload=[Text.Encoding]::ASCII.GetBytes(($lines -join "`r`n")+"`r`n`r`n{}")
            $pending.socket.GetStream().Write($payload,0,$payload.Length)
            $pidFile="$sandbox\capture.pid"
            Wait-OcrFile $pidFile '^\d+$' -Socket $pending.socket
            $pending.child=Get-Process -Id ([int][IO.File]::ReadAllText($pidFile))
            $null=$pending.child.Handle
            Register-TestProcess $pending.child.Id
            foreach($endpoint in $ocrCapture,$ocrJob){
                $r=Send-TestHttp $endpoint POST @{} $headers
                Assert-Phase ($r.status -eq 409 -and ($r.body|ConvertFrom-Json).code -ceq 'busy') 'capture slot not exclusive'
            }
            Assert-Phase (!$pending.child.HasExited) 'capture ended before shutdown'
        }
        Assert-Phase ($pending.child.WaitForExit(5000)) 'capture survived shutdown'
    }finally{
        if($pending.ContainsKey('socket')){$pending.socket.Dispose()}
        if($pending.ContainsKey('child')){$pending.child.Dispose()}
    }
}
Invoke-Case OcrJobs 'Authorization' {
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        foreach($route in $ocrCapture,$ocrJob){
            foreach($key in 'Origin','Referer','X-Yaku-Session'){
                $incomplete=$headers.Clone()
                $incomplete.Remove($key)
                $r=Send-TestHttp $route POST @{} $incomplete
                Assert-Phase ($r.status -in 401,403) "$route missing $key"
            }
        }
    }
}
Invoke-Case OcrJobs 'RejectInvalidRequests' {
    $request=New-OcrRequest
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $bytes=[Convert]::FromBase64String($request.image)
        foreach($item in @(
            @{path='..\external.png'},@{attachments=@('x.png')},@{unknown=1},
            @{direction='x'},@{unitMode='x'},@{style='x'},@{image='??'},@{image='bm90cG5n'},
            @{image=[Convert]::ToBase64String($bytes,0,24)},@{image=New-OcrImage 7 20},@{image=New-OcrImage 20 7}
        )){
            $invalid=$request.Clone()
            foreach($key in $item.Keys){$invalid[$key]=$item[$key]}
            $r=Send-TestHttp $ocrJob POST $invalid $headers
            Assert-Phase ($r.status -eq 400 -and $r.body -notmatch '"id"\s*:') "invalid $key HTTP $($r.status)"
        }
        Assert-NoOcrTemp
    }
}
Invoke-Case OcrJobs 'BodyLimits' {
    Set-OcrReply $ocrSource $ocrTarget
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $tcp=[Net.Sockets.TcpClient]::new('127.0.0.1',[int]$port)
        try{
            $tcp.ReceiveTimeout=10000
            $stream=$tcp.GetStream()
            $lines=@("POST $ocrJob HTTP/1.1","Host: 127.0.0.1:$port",'Expect: 100-continue','Content-Length: 67108865')
            foreach($key in $headers.Keys){$lines+="$key`: $($headers[$key])"}
            $bytes=[Text.Encoding]::ASCII.GetBytes(($lines -join "`r`n")+"`r`n`r`n")
            $stream.Write($bytes,0,$bytes.Length)
            $reader=[IO.StreamReader]::new($stream)
            try{Assert-Phase ($reader.ReadLine() -match '^HTTP/1.1 400 ') 'oversize accepted'}finally{$reader.Dispose()}
        }finally{$tcp.Dispose()}
        $tcp=[Net.Sockets.TcpClient]::new('127.0.0.1',[int]$port)
        try{
            $tcp.ReceiveTimeout=30000
            $tcp.SendTimeout=30000
            $stream=$tcp.GetStream()
            $lines=@("POST $ocrJob HTTP/1.1","Host: 127.0.0.1:$port",'Expect: 100-continue','Content-Length: 67108864')
            foreach($key in $headers.Keys){$lines+="$key`: $($headers[$key])"}
            $head=[Text.Encoding]::ASCII.GetBytes(($lines -join "`r`n")+"`r`n`r`n")
            $stream.Write($head,0,$head.Length)
            $interim=[IO.StreamReader]::new($stream,[Text.Encoding]::ASCII,$false,1024,$true)
            try{
                Assert-Phase ($interim.ReadLine() -match '^HTTP/1.1 100 ' -and $interim.ReadLine() -eq '') '64 MiB rejected before body'
            }finally{$interim.Dispose()}
            $json=[Text.Encoding]::UTF8.GetBytes(((New-OcrRequest)|ConvertTo-Json -Compress))
            $stream.Write($json,0,$json.Length)
            $padding=[Text.Encoding]::ASCII.GetBytes(' '*65536)
            for($left=64MB-$json.Length;$left -gt 0;$left-=$padding.Length){
                $stream.Write($padding,0,[Math]::Min($padding.Length,$left))
            }
            $reader=[IO.StreamReader]::new($stream)
            try{$response=$reader.ReadToEnd() -split "`r`n`r`n",2}finally{$reader.Dispose()}
            Assert-Phase ($response[0] -match '^HTTP/1.1 200 ') '64 MiB rejected'
            $route='/api/jobs/'+($response[1]|ConvertFrom-Json).id
            Assert-Phase ((Wait-OcrResult $route).status -eq 'succeeded') '64 MiB job'
        }finally{$tcp.Dispose()}
    }
}
Invoke-Case OcrJobs 'AttachmentLifetime' {
    $env:YAKULINGO_V0_PUBLIC_UPDATE='1'
    $request=New-OcrRequest
    Set-OcrReply $ocrSource $ocrTarget
    $env:YAKU_OCR_SCENARIO='delay'
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $route=Start-OcrTestJob $request
        Wait-OcrFile "$sandbox\ocr-turns.txt" '\S'
        Assert-ActiveImage $route $request.image
        foreach($endpoint in $ocrJob,$ocrCapture,'/api/update/apply'){
            $r=Send-TestHttp $endpoint POST @{} $headers
            $expected=if($endpoint -eq '/api/update/apply'){'UPDATE_BLOCKED_JOB'}else{'busy'}
            Assert-Phase ($r.status -eq 409 -and ($r.body|ConvertFrom-Json).code -ceq $expected) "busy $endpoint"
        }
        [IO.File]::WriteAllText("$sandbox\release",'ok')
        $pair=Wait-OcrResult $route
        Assert-Phase ($pair.status -eq 'succeeded' -and !$pair.warnings.Count) 'job failed or false warning'
        Assert-OcrPair $pair
        Assert-Phase ([IO.File]::ReadAllLines("$sandbox\ocr-turns.txt").Count -eq 1) 'extra turn'
        Assert-NoOcrTemp
    }
    Assert-OcrPrivacy $request.image
}
Invoke-Case OcrJobs 'Overlays' {
    $null=[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
    $available=@([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages).Count -gt 0
    $request=New-OcrRequest
    Set-OcrReply $ocrSource $ocrTarget
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $pair=Wait-OcrResult (Start-OcrTestJob $request)
        Assert-Phase ($pair.status -eq 'succeeded' -and $pair.PSObject.Properties['overlays']) 'overlays missing from the result'
        Assert-OcrPair $pair
        $overlays=@($pair.overlays)
        Assert-Phase ($overlays.Count -eq $(if($available){1}else{0})) "overlays $($overlays.Count)"
        foreach($item in $overlays){
            Assert-OcrPair $item
            Assert-Phase ($item.x -ge 0 -and $item.y -ge 0 -and $item.x+$item.w -le 720 -and $item.y+$item.h -le 64 -and $item.w -gt 360 -and $item.h -ge 12) 'overlay is not on the text'
        }
        Assert-Phase ([IO.File]::ReadAllLines("$sandbox\ocr-turns.txt").Count -eq 1) 'positions cost an extra turn'
        Assert-NoOcrTemp
    }
    Assert-OcrPrivacy $request.image
}
Invoke-Case OcrJobs 'InlineEndMarker' {
    Set-OcrReply '売上 YAKULINGO_END:abc' 'Sales'
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        foreach($n in 1,2){
            $pair=Wait-OcrResult (Start-OcrTestJob (New-OcrRequest))
            Assert-Phase ($pair.source -ceq '売上 YAKULINGO_END:abc') 'inline marker removed'
            Assert-NoOcrTemp
        }
        $ids=[IO.File]::ReadAllLines("$sandbox\ocr-turns.txt")
        Assert-Phase ($ids.Count -eq 2 -and $ids[0] -ne $ids[1]) 'request ID reused'
    }
}
Invoke-Case OcrJobs 'WarningResult' {
    Set-OcrReply $ocrSource 'Sales 13% met the target'
    Invoke-TestHost $ocrHost -TestApp $app -Check {
        $r=Wait-OcrResult (Start-OcrTestJob (New-OcrRequest))
        Assert-Phase ($r.status -eq 'succeeded' -and $r.warnings -contains 'numbers' -and $r.warnings -contains 'negation') 'warning lost'
        Assert-NoOcrTemp
    }
}
Invoke-Case OcrJobs 'InvalidHeadings' {
    foreach($bad in $ocrInvalidReplies){
        $env:COPILOT_BRIDGE_MOCK_REPLY=$bad
        Invoke-TestHost $ocrHost -TestApp $app -Check {
            $r=Wait-OcrResult (Start-OcrTestJob (New-OcrRequest))
            Assert-Phase ($r.code -eq 'invalid_ocr_output') 'malformed output not classified'
            Assert-NoOcrTemp
        }
    }
}
foreach($scenario in 'truncated','timeout','stall_timeout','signin_required'){
    Invoke-Case OcrJobs "Failure-$scenario" {
        $env:YAKU_OCR_SCENARIO=$scenario
        $request=New-OcrRequest
        Invoke-TestHost $ocrHost -TestApp $app -Check {
            $r=Wait-OcrResult (Start-OcrTestJob $request)
            Assert-Phase ($r.code -ceq $scenario) "lost $scenario"
            Assert-NoOcrTemp
        }
        Assert-OcrPrivacy $request.image
    }
}
foreach($termination in 'Cancel','ForceExit'){
    Invoke-Case OcrJobs "Delayed-$termination" {
        $env:YAKU_OCR_SCENARIO='delay'
        $request=New-OcrRequest
        Invoke-TestHost $ocrHost -TestApp $app -ForceExit:($termination -eq 'ForceExit') -Check {
            $route=Start-OcrTestJob $request
            Wait-OcrFile "$sandbox\ocr-turns.txt" '\S'
            Assert-ActiveImage $route $request.image
            if($termination -eq 'Cancel'){
                Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel rejected'
                Assert-Phase ((Wait-OcrResult $route).status -eq 'cancelled') 'cancel lost'
                Assert-NoOcrTemp
            }
        }
        if($termination -eq 'ForceExit'){
            Invoke-TestHost $ocrHost -TestApp $app -Check {Assert-NoOcrTemp}
        }
        Assert-OcrPrivacy $request.image
    }
}
Invoke-Case OcrJobs 'ModelLimit' {
    $env:COPILOT_BRIDGE_MOCK_SCENARIO='model-family'
    $env:COPILOT_BRIDGE_MOCK_LIMITED='Sonnet 5.5,Auto'
    $request=New-OcrRequest
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $r=Wait-OcrResult (Start-OcrTestJob $request)
        Assert-Phase ($r.status -eq 'model_limit') 'limit classification'
        Assert-NoOcrTemp
    }
    Assert-OcrPrivacy $request.image
}
Invoke-Case OcrJobs 'BridgeCancel' {
    $env:COPILOT_BRIDGE_MOCK_NEWCHAT_MS='20000'
    $request=New-OcrRequest
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $route=Start-OcrTestJob $request
        $events="$env:YAKULINGO_V0_DATA_ROOT\bridge\state\mock-events.jsonl"
        Wait-OcrFile $events '"newChat"'
        Register-TestProcess $proc.Id
        Assert-ActiveImage $route $request.image
        $clock=[Diagnostics.Stopwatch]::StartNew()
        Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel rejected'
        Assert-Phase ((Wait-OcrResult $route).status -eq 'cancelled' -and $clock.Elapsed.TotalSeconds -lt 12) 'bridge not interrupted'
        $records=Get-Content $events -Encoding UTF8 | ForEach-Object {$_|ConvertFrom-Json}
        Assert-Phase (@($records|Where-Object {$_.op -eq 'newChat' -and $_.jobId}).Count -eq 1 -and
            !@($records|Where-Object op -eq submit).Count) 'submit after cancel'
        Assert-NoOcrTemp
    }
    Assert-OcrPrivacy $request.image
}
