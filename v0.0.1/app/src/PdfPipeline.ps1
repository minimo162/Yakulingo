function Assert-YakuPdfJob($Body){
    if($Body.pages -isnot [array] -or !$Body.pages.Count -or $Body.style -isnot [string] -or
        $Body.style -cnotin 'full','brief' -or $Body.name -isnot [string] -or $Body.name -notmatch '\.pdf\z' -or
        $Body.direction -isnot [string] -or $Body.unitMode -isnot [string]){throw 'invalid_pdf'}
    $last=0
    foreach($page in $Body.pages){
        $n=$page.page
        if(($n -isnot [int] -and $n -isnot [long]) -or $n -le $last -or $n -gt 9999 -or $page.mode -isnot [string]){throw 'invalid_page'}
        $last=$n
        if($page.PSObject.Properties['path'] -or $page.PSObject.Properties['attachments']){throw 'invalid_path'}
        if($page.mode -ceq 'image'){
            if($page.image -isnot [string] -or $page.PSObject.Properties['paragraphs']){throw 'invalid_image'}
            $bytes=[Convert]::FromBase64String($page.image)
            if($bytes.Length -le 8 -or [BitConverter]::ToString($bytes,0,8) -ne '89-50-4E-47-0D-0A-1A-0A'){throw 'invalid_image'}
            $page.image=$bytes
        }elseif($page.mode -ceq 'text'){
            if($page.paragraphs -isnot [array] -or !$page.paragraphs.Count -or $page.PSObject.Properties['image']){throw 'invalid_paragraphs'}
            $ids=[Collections.Generic.HashSet[string]]::new()
            foreach($part in $page.paragraphs){
                if($part.id -isnot [string] -or $part.id -cnotmatch "\Ap$n-[1-9][0-9]{0,3}\z" -or !$ids.Add($part.id) -or
                    $part.text -isnot [string] -or !$part.text.Trim()){throw 'invalid_paragraph'}
            }
        }else{throw 'invalid_mode'}
    }
}

function Read-YakuPdfTranscript([string]$Reply,[int]$Page){
    $lines=$Reply.Trim() -split '\r?\n'
    if($lines[0].TrimEnd() -cne "[[PAGE:$Page]]"){return}
    $parts=[Collections.Generic.List[object]]::new()
    foreach($line in $lines | Select-Object -Skip 1){
        if($line -cmatch '^\[\[P:([1-9][0-9]{0,3})\]\]\s*(.*)$'){
            if([int]$Matches[1] -ne $parts.Count+1){return}
            $parts.Add(@{id="p$Page-$($Matches[1])";text=$Matches[2]})
        }elseif($line -match '^\[\[(PAGE|P):'){return}
        elseif($parts.Count){$parts[-1].text+=[Environment]::NewLine+$line}
        elseif($line.Trim()){return}
    }
    foreach($part in $parts){
        $part.text=$part.text.Trim()
        if(!$part.text){return}
    }
    $parts.ToArray()
}

function Invoke-YakuPdfImage($Client,$Page,$Directory){
    $n=$Page.page
    $file=[IO.Path]::GetFullPath((Join-Path $Directory ('page-{0:D4}.png' -f $n)))
    if([IO.Path]::GetDirectoryName($file) -ne $Directory){throw 'invalid_path'}
    Assert-YakuPlainPath $Directory
    $stream=[IO.File]::Open($file,'CreateNew','Write','None')
    try{
        try{$stream.Write($Page.image,0,$Page.image.Length)}finally{$stream.Dispose()}
        $id=[guid]::NewGuid().ToString('N')
        $prompt=(Get-YakuPromptTemplate pdf_page_transcribe).Replace('{{PAGE}}',[string]$n).Replace('{{REQUEST_ID}}',$id)
        $reply=Invoke-YakuTranslatorTurn $Client $prompt $id -Attachments @($file)
        Read-YakuPdfTranscript $reply $n
    }finally{[IO.File]::Delete($file)}
}

function Invoke-YakuPdfTranslation($State,$Client,$Body){
    $folder=[IO.Path]::GetFullPath((Join-Path (Get-YakuDataDir) "tmp\pdf\$($State.id)"))
    $missing=[Collections.Generic.List[int]]::new()
    $pages=[Collections.Generic.List[object]]::new()
    # Only EndInvoke's failure path consumes this list, after the worker has stopped.
    $State.pdfPages=$pages
    $inputCount=0
    $outputCount=0
    $ownsFolder=$false
    $options=@{Direction=$Body.direction;UnitMode=$Body.unitMode;Style=$Body.style}
    try{
        foreach($page in $Body.pages){
            if($Client.Cancel){throw 'cancelled'}
            $State.pdf=@{page=$page.page;pages=$Body.pages.Count;done=$outputCount;total=$inputCount}
            if($page.mode -eq 'image'){
                if(!$ownsFolder){
                    Assert-YakuPlainPath $folder
                    if([IO.Directory]::Exists($folder)){throw 'invalid_path'}
                    [void][IO.Directory]::CreateDirectory($folder)
                    $ownsFolder=$true
                }
                $parts=@(Invoke-YakuPdfImage $Client $page $folder)
                if(!$parts.Count){$missing.Add($page.page)}
            }else{$parts=$page.paragraphs}
            $inputCount+=$parts.Count
            $items=[Collections.Generic.List[object]]::new()
            foreach($part in $parts){
                if($Client.Cancel){throw 'cancelled'}
                $State.pdf=@{page=$page.page;pages=$Body.pages.Count;done=$outputCount;total=$inputCount}
                $issues=@()
                if($page.mode -eq 'text' -and $part.PSObject.Properties['uncertain'] -and $part.uncertain -eq $true){$issues+='order'}
                $translation=''
                try{
                    $translation=(Invoke-YakuTextTranslation -Client $Client -Text $part.text @options).displayText
                }catch{
                    $code=$_.Exception.GetBaseException().Message
                    if($code -notin 'translation_audit','shorten_logic','shorten_audit','invalid_item_ids'){throw}
                    $issues+=$code
                }
                $outputCount++
                $items.Add(@{id=$part.id;source=$part.text;translation=$translation;issues=$issues})
            }
            $pages.Add(@{page=$page.page;mode=$page.mode;paragraphs=$items.ToArray()})
        }
        if($Client.Cancel){throw 'cancelled'}
        @{status='succeeded';pages=$pages.ToArray();audit=@{inputParagraphs=$inputCount;outputParagraphs=$outputCount;missingPages=$missing.ToArray()}}
    }finally{
        if($ownsFolder){
            Assert-YakuPlainPath $folder
            [IO.Directory]::Delete($folder)
        }
    }
}
