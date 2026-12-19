Invoke-Case PdfUnit 'AssetTypes' {
    if(!('YakuV0.UiHttp' -as [type])){Add-Type -Path "$app\src\UiHttp.cs"}
    $files=@(Get-ChildItem "$app\www\vendor\pdfjs" -Recurse -File)
    Assert-Phase ($files.Count -eq 183) 'asset count'
    foreach($file in $files){
        $route=$file.FullName.Substring("$app\www".Length).Replace('\','/')
        Assert-Phase (![string]::IsNullOrEmpty([YakuV0.UiHttp]::AssetType($route))) "asset $route"
    }
    foreach($path in '/vendor/pdfjs/build/../x.js','/vendor/pdfjs/build/a.js:stream','/vendor/pdfjs/build/a%20b.js','/vendor/pdfjs/build/x.exe'){
        Assert-Phase ($null -eq [YakuV0.UiHttp]::AssetType($path)) 'invalid static URL'
    }
}
Invoke-Case PdfUnit 'TranscriptBoundaries' {
    . "$app\src\PdfPipeline.ps1"
    $parts=@(Read-YakuPdfTranscript "[[PAGE:2]]`n[[P:1]] line one`ncontinued`n[[P:2]] line two" 2)
    Assert-Phase ($parts.Count -eq 2 -and $parts[0].text -eq "line one`r`ncontinued" -and $parts[1].id -eq 'p2-2') 'multiline OCR'
    foreach($end in '[[P:3]] gap','[[P:1]] duplicate','[[PAGE:3]]','[[P:2]] '){
        Assert-Phase (@(Read-YakuPdfTranscript "[[PAGE:2]]`n[[P:1]] text`n$end" 2).Count -eq 0) "partial transcript accepted $end"
    }
}
Invoke-Case PdfUnit 'IncompletePngCleanup' {
    . "$app\src\Paths.ps1"
    . "$app\src\Prompts.ps1"
    . "$app\src\PdfPipeline.ps1"
    . "$dev\tests\TestTranslator.ps1"
    $body=New-PdfRequest @((New-PdfImagePage 1)) | ConvertTo-Json -Depth 6 | ConvertFrom-Json
    Assert-YakuPdfJob $body
    $env:YAKU_PDF_SCENARIO='incomplete'
    $client=New-YakuCopilotClient mock
    $code=''
    try{$null=Invoke-YakuPdfTranslation @{id=[guid]::NewGuid().ToString('N')} $client $body}
    catch{$code=$_.Exception.Message}
    Assert-Phase ($code -eq 'truncated' -and [IO.File]::ReadAllText("$sandbox\pdf-turns.txt").Trim() -eq '1') "expected incomplete turn $code"
    Assert-NoPdfTemp
}
Invoke-Case PdfUnit 'TextOptions' {
    foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','TextTsvPipeline','CopilotClient','PdfPipeline'){. "$app\src\$module.ps1"}
    . "$dev\tests\TestTranslator.ps1"
    $client=New-YakuCopilotClient mock
    $request=New-PdfRequest @(@{page=1;mode='text';paragraphs=@(@{id='p1-1';text='営業利益は15億円を超えない';uncertain=$true})})
    $request.direction='ja_to_en'
    $request.style='brief'
    $request.unitMode='bn'
    $body=$request|ConvertTo-Json -Depth 8|ConvertFrom-Json
    Assert-YakuPdfJob $body
    $result=Invoke-YakuPdfTranslation @{id=[guid]::NewGuid().ToString('N')} $client $body
    $part=$result.pages[0].paragraphs[0]
    Assert-Phase ($part.translation -match 'OP.*1\.5bn' -and $part.issues -contains 'order') "brief bn order $($part.translation)"
}
