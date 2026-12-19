function Send-PdfRaw($Path,[int]$Length=0,[string]$Content){
    $tcp=[Net.Sockets.TcpClient]::new('127.0.0.1',[int]$port)
    $buffer=[IO.MemoryStream]::new()
    try{
        $tcp.ReceiveTimeout=30000
        $tcp.SendTimeout=10000
        $stream=$tcp.GetStream()
        $method=if($Length){'POST'}else{'GET'}
        $lines=@("$method $Path HTTP/1.1","Host: 127.0.0.1:$port","Content-Length: $Length")
        # A rejected length must not receive 100 Continue and then fail on a body timeout.
        if($Length -and !$Content){$lines+='Expect: 100-continue'}
        if($Length){foreach($key in $headers.Keys){$lines+="$key`: $($headers[$key])"}}
        $bytes=[Text.Encoding]::ASCII.GetBytes(($lines -join "`r`n")+"`r`n`r`n")
        $stream.Write($bytes,0,$bytes.Length)
        if($Content){
            $data=[Text.Encoding]::UTF8.GetBytes($Content)
            $stream.Write($data,0,$data.Length)
            $pad=[Text.Encoding]::ASCII.GetBytes(' '*65536)
            for($left=$Length-$data.Length;$left -gt 0;$left-=$pad.Length){
                $stream.Write($pad,0,[Math]::Min($left,$pad.Length))
            }
        }
        $stream.CopyTo($buffer)
        $response=$buffer.ToArray()
        $wire=[Text.Encoding]::GetEncoding(28591).GetString($response)
        $parts=$wire -split "`r`n`r`n",2
        Assert-Phase ($parts.Count -eq 2 -and $parts[0] -match '^HTTP/1.1 (\d+) ') 'invalid HTTP response'
        @{status=[int]$Matches[1];head=$parts[0];body=$parts[1]}
    }finally{$tcp.Dispose();$buffer.Dispose()}
}
Invoke-Case PdfAssets 'StaticBytes' {
    Invoke-TestHost "$app\Start-YakuLingo.ps1" {
        $types=[ordered]@{
            'vendor/pdfjs/cmaps/UniJIS-UCS2-H.bcmap'='application/octet-stream'
            'vendor/pdfjs/wasm/openjpeg.wasm'='application/wasm'
            'vendor/pdfjs/build/pdf.worker.compat.mjs'='application/javascript'
            'pdf-ui.js'='application/javascript'
            'pdf-text-reconstruct.mjs'='application/javascript'
            'styles.css'='text/css'
        }
        foreach($path in $types.Keys){
            $r=Send-PdfRaw "/$path"
            Assert-Phase ($r.status -eq 200) "$path HTTP $($r.status)"
            Assert-Phase ($r.head -match "(?im)^Content-Type: $($types[$path])(?:;|\s)" -and $r.head -match 'X-Content-Type-Options: nosniff') "MIME $path"
            if($path.StartsWith('vendor/')){
                $expected=[Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes("$app\www\$path"))
                Assert-Phase ([string]::Equals($expected,$r.body,[StringComparison]::Ordinal)) "bytes $path"
            }
            $csp=([regex]::Match($r.head,'(?i)Content-Security-Policy: ([^\r\n]+)').Groups[1].Value -split ';').Trim()
            foreach($rule in "default-src 'self'","base-uri 'none'","frame-ancestors 'none'","object-src 'none'","form-action 'none'"){
                Assert-Phase ($csp -contains $rule) "CSP $rule"
            }
            foreach($rule in $csp){
                Assert-Phase ($rule -match "^((default|script|worker|img)-src( ('self'|'wasm-unsafe-eval'|data:|blob:))+|(base-uri|frame-ancestors|object-src|form-action) 'none')$") "CSP $rule"
            }
        }
    }
}
Invoke-Case PdfAssets 'RejectTraversal' {
    $copy="$sandbox\app"
    Copy-Item $app $copy -Recurse
    $outside=[IO.Directory]::CreateDirectory("$sandbox\outside").FullName
    [IO.File]::WriteAllText("$outside\x.mjs",'OUTSIDE_CANARY')
    [IO.File]::AppendAllText("$copy\www\app.js",'APP_CANARY')
    $build=[IO.Directory]::CreateDirectory("$copy\www\vendor\pdfjs\build").FullName
    $sample='pdf.worker.compat.mjs'
    $link=New-Item -ItemType Junction -Path "$build\link" -Target $outside
    try{
        Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $copy -Check {
            Assert-Phase ((Send-PdfRaw /app.js).body.Contains('APP_CANARY')) 'control app.js'
            $control=Send-PdfRaw "/vendor/pdfjs/build/$sample"
            Assert-Phase ($control.status -eq 200 -and $control.body.Length -gt 0) 'vendor control'
            foreach($suffix in '../app.js','../../app.js','build/%2e%2e/x','build\..\x','/build/pdf.min.mjs','build/link/x.mjs'){
                $r=Send-PdfRaw "/vendor/pdfjs/$suffix"
                Assert-Phase ($r.status -ne 200 -and $r.body -notmatch 'OUTSIDE_CANARY|APP_CANARY') "unsafe $suffix"
            }
        }
    }finally{[IO.Directory]::Delete($link.FullName)}
}
Invoke-Case PdfAssets 'BodyLimits' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $body=New-PdfRequest @((New-PdfImagePage 1))
        $route=Start-PdfTestJob $body
        Assert-Phase ((Wait-PdfJob $route).status -eq 'succeeded') 'small PDF'
        foreach($test in @(@('/api/jobs/pdf',67108865),@('/api/settings',1048577))){
            $r=Send-PdfRaw $test[0] $test[1]
            Assert-Phase ($r.status -ge 400 -and $r.body -notmatch '"id"') 'oversize request'
        }
        $r=Send-PdfRaw /api/jobs/pdf 67108864 ($body|ConvertTo-Json -Compress -Depth 8)
        Assert-Phase ($r.status -eq 200 -and ($r.body|ConvertFrom-Json).id) '64 MiB PDF'
        Assert-Phase ((Wait-PdfJob "/api/jobs/$(($r.body|ConvertFrom-Json).id)").status -eq 'succeeded') 'large PDF'
    }
}
Invoke-Case PdfAssets 'ReleaseContents' {
    & "$dev\Build-Release.ps1" -OutputDir "$sandbox\dist"
    [IO.Compression.ZipFile]::ExtractToDirectory("$sandbox\dist\YakuLingo-v0.0.1.zip","$sandbox\unzip")
    $root="$sandbox\unzip\YakuLingo-v0.0.1"
    $lines=[IO.File]::ReadAllLines("$sandbox\dist\update-files.txt")
    foreach($path in 'app/www/vendor/pdfjs','licenses/pdfjs'){
        $files=@(Get-ChildItem "$root\$path" -File -Recurse)
        $count=if($path.StartsWith('app')){183}else{7}
        Assert-Phase ($files.Count -eq $count) "ZIP $path $($files.Count)"
        foreach($file in $files){
            $rel=$file.FullName.Substring($root.Length+1).Replace('\','/')
            $hash=(Get-FileHash $file.FullName).Hash
            Assert-Phase ($lines -contains "$hash  $rel" -and (Get-FileHash "$versionRoot\$rel").Hash -eq $hash) "digest $rel"
        }
    }
}
Invoke-Case PdfAssets 'IntegrityFailures' {
    $copy="$sandbox\version"
    Copy-Item -LiteralPath $versionRoot -Destination $copy -Recurse
    $worker="$copy\app\www\vendor\pdfjs\build\pdf.worker.compat.mjs"
    Assert-Phase (Test-Path $worker -PathType Leaf) 'worker absent'
    function Test-CopyEncoding {
        $child=Start-Process "$PSHOME\powershell.exe" -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}\dev\Check-Encoding.ps1"' -f $copy) -WindowStyle Hidden -RedirectStandardError "$sandbox\check.err" -PassThru
        try{
            $null=$child.Handle
            Register-TestProcess $child.Id
            Assert-Phase ($child.WaitForExit(30000)) 'encoding timeout'
            $child.ExitCode
        }finally{
            if(!$child.HasExited){$child.Kill();$child.WaitForExit()}
            $child.Dispose()
        }

    }
    Assert-Phase ((Test-CopyEncoding) -eq 0) 'clean copy'
    $original=[IO.File]::ReadAllBytes($worker)
    $modified=$original.Clone()
    $modified[0]=$modified[0] -bxor 1
    [IO.File]::WriteAllBytes($worker,$modified)
    Assert-Phase ((Test-CopyEncoding) -ne 0) 'modified worker accepted'
    [IO.File]::WriteAllBytes($worker,$original)
    [IO.File]::WriteAllText("$copy\app\www\vendor\pdfjs\extra.js",'extra')
    Assert-Phase ((Test-CopyEncoding) -ne 0) 'unlisted unencoded asset accepted'
}
Invoke-Case PdfAssets 'CustomScriptGuard' {
    $parent=[IO.Directory]::CreateDirectory("$sandbox\repo").FullName
    $copy="$parent\version"
    Copy-Item -LiteralPath $versionRoot -Destination $copy -Recurse
    Assert-DistributionContent $copy
    [IO.File]::AppendAllText("$copy\app\www\app.js",("// synthetic"+'@'+"example.invalid`r`n"),[Text.Encoding]::UTF8)
    $blocked=$false
    try{Assert-DistributionContent $copy}catch{$blocked=$_.Exception.Message -match 'sensitive data in app\.js'}
    Assert-Phase $blocked 'custom JS secret accepted'
    $rejected=$false
    try{& "$copy\dev\Build-Release.ps1" -OutputDir "$sandbox\dist"}
    catch{if($_.Exception.Message -notmatch 'sensitive_data app\.js'){throw};$rejected=$true}
    Assert-Phase $rejected 'build accepted custom JS secret'
}
