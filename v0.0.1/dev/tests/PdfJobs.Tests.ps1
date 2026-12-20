function New-PdfTextJob {
    New-PdfRequest @(
        @{page=1;mode='text';paragraphs=@(@{id='p1-1';text='Sales 12.5%'},@{id='p1-2';text='Operating Profit -37'})}
        @{page=2;mode='text';paragraphs=@(@{id='p2-1';text='Sales 91'})}
    )
}
function Assert-PdfRejected($Request){
    $r=Send-TestHttp /api/jobs/pdf POST $Request $headers
    Assert-Phase ($r.status -eq 400 -and $r.body -notmatch '"id"\s*:') "invalid PDF accepted or wrong HTTP $($r.status)"
    Assert-NoPdfTemp
}
Invoke-Case PdfJobs 'ParagraphOrder' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $result=Wait-PdfJob (Start-PdfTestJob (New-PdfTextJob))
        Assert-Phase ($result.status -eq 'succeeded') 'text job'
        $items=@($result.pages | ForEach-Object {$_.paragraphs})
        Assert-Phase (($items.id -join ',') -ceq 'p1-1,p1-2,p2-1' -and $result.audit.inputParagraphs -eq 3 -and $result.audit.outputParagraphs -eq 3) 'paragraph identity/count'
        foreach($i in 0..2){
            Assert-Phase ($items[$i].translation.Contains(@('12.5%','-37','91')[$i]) -and !$items[$i].issues.Count) "numeric audit $i"
        }
        Assert-Phase ($items[0].translation.Contains('売上')) 'untranslated sales'
    }
}
Invoke-Case PdfJobs 'AuditContinues' {
    $env:YAKU_PDF_SCENARIO='drop-number'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $body=New-PdfTextJob
        $body.pages[0].paragraphs[0].text='DropCanary Sales 12.5%'
        $r=Wait-PdfJob (Start-PdfTestJob $body)
        Assert-Phase ($r.status -eq 'succeeded' -and $r.pages[0].paragraphs[0].issues.Count -gt 0 -and $r.pages[1].paragraphs[0].translation.Contains('91')) 'audit lost or interrupted later page'
    }
}
Invoke-Case PdfJobs 'RejectParagraphIds' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        foreach($id in 'p1-1','p2-2','p99999999999-1','pX-1'){
            $body=New-PdfTextJob
            $body.pages[0].paragraphs[1].id=$id
            Assert-PdfRejected $body
        }
        $body=New-PdfTextJob
        $body.pages[1].paragraphs[0].id='p1-1'
        Assert-PdfRejected $body
    }
}
Invoke-Case PdfJobs 'RejectImageInput' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        foreach($number in 0,'3'){Assert-PdfRejected (New-PdfRequest @((New-PdfImagePage $number)))}
        foreach($number in 2,1){Assert-PdfRejected (New-PdfRequest @((New-PdfImagePage 2),(New-PdfImagePage $number)))}
        $page=New-PdfImagePage 1
        $page.path='..\external.png'
        Assert-PdfRejected (New-PdfRequest @($page))
        foreach($invalid in 'bm90cG5n','..\external.png'){
            $page=New-PdfImagePage 1
            $page.image=$invalid
            Assert-PdfRejected (New-PdfRequest @($page))
        }
    }
}
Invoke-Case PdfJobs 'InlineMarker' {
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $r=Wait-PdfJob (Start-PdfTestJob (New-PdfRequest @((New-PdfImagePage 3))))
        $items=$r.pages[0].paragraphs
        Assert-Phase (($items.id -join ',') -ceq 'p3-1,p3-2' -and $items[1].source -ceq '注記 [[P:9]] を参照') 'inline paragraph marker split'
        Assert-NoPdfTemp
    }
}
foreach($scenario in 'wrong','none','partial'){
    Invoke-Case PdfJobs "MissingPage-$scenario" {
        $env:YAKU_PDF_SCENARIO=$scenario
        Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
            $r=Wait-PdfJob (Start-PdfTestJob (New-PdfRequest @((New-PdfImagePage 3))))
            Assert-Phase (($r.audit.missingPages -join ',') -eq '3' -and !@($r.pages | Where-Object {$_.page -ne 3 -or $_.paragraphs.Count}).Count) 'misattributed OCR response'
            Assert-NoPdfTemp
        }
    }
}
Invoke-Case PdfJobs 'ImageOrder' {
    $env:YAKU_PDF_SCENARIO='order'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $r=Wait-PdfJob (Start-PdfTestJob (New-PdfRequest @(2,4,5|ForEach-Object {New-PdfImagePage $_})))
        Assert-Phase (($r.pages.page -join ',') -eq '2,4,5' -and !$r.audit.missingPages.Count) 'page order'
        Assert-Phase (($r.pages.paragraphs.source -join ',') -ceq 'Sales 22,Sales 44,Sales 55') 'page alignment'
        Assert-NoPdfTemp
    }
}
Invoke-Case PdfJobs 'CancelThirdPage' {
    $env:YAKU_PDF_SCENARIO='delay'
    Invoke-TestHost "$dev\tests\Start-TestHost.ps1" -TestApp $app -Check {
        $route=Start-PdfTestJob (New-PdfRequest @(1..6|ForEach-Object {New-PdfImagePage $_}))
        $file="$sandbox\pdf-turns.txt"
        $timer=[Diagnostics.Stopwatch]::StartNew()
        while(!(Test-Path $file) -or [IO.File]::ReadAllLines($file).Length -lt 3){
            if($timer.Elapsed.TotalSeconds -gt 15){throw 'third page not reached'}
            Start-Sleep -Milliseconds 40
        }
        $progress=(Send-TestHttp $route GET $null $headers).body|ConvertFrom-Json
        Assert-Phase ($progress.pdf.page -eq 3 -and $progress.pdf.pages -eq 6 -and $progress.pdf.done -gt 0) 'job progress'
        Assert-Phase ((Send-TestHttp "$route/cancel" POST @{} $headers).status -eq 200) 'cancel request'
        $cancelled=Wait-PdfJob $route
        Assert-Phase (($cancelled.partial.page -join ',') -eq '1,2' -and $cancelled.partial[1].paragraphs[0].translation) 'completed PDF pages'
        Assert-Phase ($cancelled.status -eq 'cancelled' -and ([IO.File]::ReadAllLines($file) -join ',') -eq '1,2,3') 'continued after cancellation'
        Assert-NoPdfTemp
        Assert-Phase ((Wait-PdfJob (Start-PdfTestJob (New-PdfTextJob))).status -eq 'succeeded') 'busy after cancellation'
    }
}
