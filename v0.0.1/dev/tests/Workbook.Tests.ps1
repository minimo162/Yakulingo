function New-WorkbookFixture($source,$macro,[switch]$Batch) {
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $rels = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
    $bookType = "$mime.sheet.main+xml"
    $macroType = ''
    $macroRel = ''
    if ($macro) {
        $bookType = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
        $macroType = '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        $macroRel = '<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
    }
    $parts = @{
        '[Content_Types].xml' = @"
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="$bookType"/>
<Override PartName="/xl/styles.xml" ContentType="$mime.styles+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="$mime.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="$mime.worksheet+xml"/>
$macroType</Types>
"@
        '_rels/.rels' = @"
<Relationships xmlns="$rels"><Relationship Id="rId1" Type="$rel/officeDocument" Target="xl/workbook.xml"/></Relationships>
"@
        'xl/workbook.xml' = @"
<workbook xmlns="$main" xmlns:r="$rel"><sheets>
<sheet name="表" sheetId="1" r:id="rId1"/>
<sheet name="控え" sheetId="2" state="hidden" r:id="rId2"/>
</sheets></workbook>
"@
        'xl/_rels/workbook.xml.rels' = @"
<Relationships xmlns="$rels">
<Relationship Id="rId1" Type="$rel/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="$rel/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="$rel/styles" Target="styles.xml"/>
$macroRel</Relationships>
"@
        'xl/styles.xml' = @"
<styleSheet xmlns="$main"><fonts count="2"><font/><font><b/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>
"@
        'xl/worksheets/sheet1.xml' = @"
<worksheet xmlns="$main"><sheetData>
<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>営業利益は15億円を超えない</t></is></c></row>
<row r="2"><c r="A2" t="inlineStr"><is><t>00123</t></is></c><c r="B2"><f>2+3</f><v>5</v></c></row>
</sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>
"@
        'xl/worksheets/sheet2.xml' = @"
<worksheet xmlns="$main"><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>
"@
    }
    if($Batch){
        $rows='<row r="3"><c r="A3" t="inlineStr"><is><t>合成語</t></is></c><c r="B3" t="inlineStr"><is><t>売上 35</t></is></c><c r="C3" t="inlineStr"><is><t>売上 35</t></is></c></row>'
        $parts['xl/worksheets/sheet1.xml']=$parts['xl/worksheets/sheet1.xml'].Replace('</sheetData>',"$rows</sheetData>")
    }
    $archive = [IO.Compression.ZipFile]::Open($source,'Create')
    try {
        foreach ($name in $parts.Keys) {
            $writer = [IO.StreamWriter]::new($archive.CreateEntry($name).Open())
            try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
        }
        if ($macro) {
            $stream = $archive.CreateEntry('xl/vbaProject.bin').Open()
            try { $stream.Write([byte[]](0..255),0,256) } finally { $stream.Dispose() }
        }
    } finally { $archive.Dispose() }
}
foreach ($extension in 'xlsx','xlsm') {
    Invoke-Case Files "Workbook-$extension" {
        $source = "$sandbox\original.$extension"
        $output = "$sandbox\translated.$extension"
        New-WorkbookFixture $source ($extension -eq 'xlsm')
        $hash = (Get-FileHash $source).Hash
        [IO.Compression.ZipFile]::ExtractToDirectory($source,"$sandbox\before")
        $original = [xml][IO.File]::ReadAllText("$sandbox\before\xl\worksheets\sheet1.xml")
        $cells = $original.worksheet.sheetData.row
        Write-Host "$extension fixture $($cells[0].c.is.t) $($cells[1].c[0].is.t) $($cells[1].c[1].f)"
        if ($extension -eq 'xlsm') {
            $originalMacro = (Get-FileHash "$sandbox\before\xl\vbaProject.bin").Hash
            Write-Host "fixture VBA SHA256=$originalMacro"
        }
        . "$app\src\XlsxPipeline.ps1"
        . $loadText
        . "$app\src\Audit.ps1"
        . "$app\src\CopilotClient.ps1"
        . "$dev\tests\TestTranslator.ps1"
        $client = New-YakuCopilotClient -Transport mock
        $result = Invoke-YakuXlsxTranslation -Source $source -Destination $output -Client $client
        Assert-Phase ((Get-FileHash $source).Hash -ceq $hash) 'source changed'
        Write-Host "$extension source SHA256=$hash"
        $short="$sandbox\brief.$extension"
        $null=Invoke-YakuXlsxTranslation -Source $source -Destination $short -Client $client -Style brief -UnitMode bn
        [IO.Compression.ZipFile]::ExtractToDirectory($short,"$sandbox\short")
        $briefSheet=[xml][IO.File]::ReadAllText("$sandbox\short\xl\worksheets\sheet1.xml")
        $briefText=$briefSheet.worksheet.sheetData.row[0].c.is.t
        Assert-Phase ($briefText -ceq 'OP does not exceed 1.5bn') "brief workbook $briefText"
        Write-Host "$extension brief $briefText"
        Assert-Phase ($result.pass2.checked -gt 0 -and $result.pass2.issues.Count -eq 0) 'pass 2 audit'
        [IO.Compression.ZipFile]::ExtractToDirectory($output,"$sandbox\after")
        $xl = "$sandbox\after\xl"
        $sheet = [xml][IO.File]::ReadAllText("$xl\worksheets\sheet1.xml")
        $book = [xml][IO.File]::ReadAllText("$xl\workbook.xml")
        $rows = $sheet.worksheet.sheetData.row
        Assert-Phase ($rows[0].c.is.t -match '15' -and $rows[0].c.is.t -match '[A-Za-z]' -and $rows[0].c.s -eq '1') 'translated cell and style'
        Assert-Phase ($rows[1].c[0].is.t -ceq '00123' -and $rows[1].c[1].f -ceq '2+3') 'leading zero or formula'
        Assert-Phase ($sheet.worksheet.mergeCells.mergeCell.ref -ceq 'A1:B1') 'merged range'
        Assert-Phase ($book.workbook.sheets.sheet[1].state -ceq 'hidden') 'hidden sheet'
        Assert-Phase ((Get-FileHash "$xl\styles.xml").Hash -ceq (Get-FileHash "$sandbox\before\xl\styles.xml").Hash) 'styles changed'
        if ($extension -eq 'xlsm') {
            $macroHash = (Get-FileHash "$xl\vbaProject.bin").Hash
            Assert-Phase ($macroHash -ceq $originalMacro) 'VBA changed'
            Write-Host "VBA SHA256=$macroHash"
        }
    }
}
$loadBatch={
    . $loadText
    foreach($name in 'Audit','CopilotClient','CsvPipeline','XlsxPipeline'){. "$app\src\$name.ps1"}
    . "$dev\tests\TestTranslator.ps1"
    Set-YakuUserTerm POST '合成語' 'Synthetic'
    $client=New-YakuCopilotClient -Transport mock
    function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
        if(!$Prompt.Contains("YAKULINGO_END:$RequestId")){throw 'missing terminator'}
        if($Client.Cancel){throw 'turn after cancellation'}
        if($Prompt -match '(?m)^PAIRS\r?$'){
            $Client.Turns.Add(@{Kind='audit';Prompt=$Prompt})
            if($Client.Fault -eq 'audit'){return 'invalid'}
            return 'AUDIT_ALL_OK'
        }
        $items=[regex]::Matches($Prompt,'(?m)^(\[\[ID:\d+\]\]) \[[^\r\n]*?\] ([^\r\n]+)')
        if(!$items.Count){throw 'missing items'}
        $Client.Turns.Add(@{Kind='translate';Prompt=$Prompt;Items=$items})
        if($Client.Fault -eq 'cancel'){$Client.Cancel=$true}
        $lines=foreach($item in $items){
            $value=$item.Groups[2].Value
            if($value -match '35|15億'){throw 'unmasked amount'}
            if($value.StartsWith('売上') -and ($Client.Fault -eq 'missing' -or ($Client.Fault -eq 'retry' -and $items.Count -gt 1))){continue}
            $text=$value.Replace('合成語','Synthetic').Replace('営業利益は','Operating Profit does not exceed ').Replace('を超えない','').Replace('売上','Sales').Replace('利益','Profit')
            $item.Groups[1].Value+' '+$text
        }
        if(!$lines){return 'missing'}
        $lines -join "`n"
    }
    $client.Fault=''
}
Invoke-Case Files 'CsvBatch' {
    . $loadBatch
    Set-YakuUserTerm POST '合成式' '=SUM(A1)'
    $csv="合成語,売上 35,00123`r`n合成式,売上 35,[[FIX:123]] 利益"
    [IO.File]::WriteAllText("$sandbox\in.csv",$csv,[Text.Encoding]::UTF8)
    $dest="$sandbox\out.csv"
    Invoke-YakuCsvTranslation -Source "$sandbox\in.csv" -Destination $dest -Client $client -Direction ja_to_en
    $actual=[IO.File]::ReadAllText($dest)
    Write-Host "CSV turns=$($client.Turns.Count) $actual"
    Assert-Phase ($client.Turns.Count -eq 1 -and $client.Turns[0].Items.Count -eq 2 -and ($client.Turns[0].Items.Value -join ' ') -notmatch '合成語|合成式|123') 'CSV exact, duplicate or FIX leak'
    Assert-Phase ($actual -ceq "Synthetic,Sales 35,00123`r`n'=SUM(A1),Sales 35,[[FIX:123]] Profit") 'CSV restore and formula'
    Assert-Phase ([BitConverter]::ToString([IO.File]::ReadAllBytes($dest),0,3) -eq 'EF-BB-BF') 'CSV BOM'
}
foreach($fault in 'none','retry','missing','audit'){
    Invoke-Case Files "WorkbookBatch-$fault" {
        . $loadBatch
        $client.Fault=$fault
        $source="$sandbox\in.xlsx"
        $dest="$sandbox\out.xlsx"
        New-WorkbookFixture $source $false -Batch
        $reason=''
        try{$result=Invoke-YakuXlsxTranslation $source $dest $client}catch{$reason=$_.Exception.GetBaseException().Message}
        $turns=@($client.Turns|Where-Object Kind -eq translate)
        $audits=@($client.Turns|Where-Object Kind -eq audit)
        Write-Host "XLSX translate=$($turns.Count) audit=$($audits.Count) error=$reason"
        Assert-Phase ($turns.Count -gt 0 -and $turns[0].Items.Count -eq 2 -and $turns[0].Prompt -notmatch '\] 合成語') 'expected two distinct items'
        if($fault -in 'retry','missing'){
            Assert-Phase ($turns.Count -eq 2 -and $turns[1].Items.Count -eq 1 -and $turns[1].Items[0].Groups[2].Value.StartsWith('売上')) 'retry only missing item'
        }else{Assert-Phase ($turns.Count -eq 1) 'unexpected retry'}
        if($fault -in 'missing','audit'){
            $expected=if($fault -eq 'missing'){'invalid_item_ids'}else{'pass2_issues'}
            Assert-Phase ($reason -ceq $expected -and !(Test-Path $dest)) "unsafe publication or wrong failure $reason"
            if($fault -eq 'audit'){
                Assert-Phase ($audits.Count -ge 2 -and [regex]::Matches($audits[1].Prompt,'(?m)^\[\[ID:\d+\]\] SOURCE:').Count -eq 1) 'missing single audit retry'
            }
            return
        }
        Assert-Phase (!$reason -and $result.integrity.ok) "workbook failure $reason"
        if($fault -eq 'none'){
            Assert-Phase ($audits.Count -eq 1 -and [regex]::Matches($audits[0].Prompt,'(?m)^\[\[ID:\d+\]\] SOURCE:').Count -eq 2) 'pass 2 batch'
        }
        [IO.Compression.ZipFile]::ExtractToDirectory($dest,"$sandbox\after")
        [IO.Compression.ZipFile]::ExtractToDirectory($source,"$sandbox\before")
        $sheet=[xml][IO.File]::ReadAllText("$sandbox\after\xl\worksheets\sheet1.xml")
        $rows=$sheet.worksheet.sheetData.row
        $values=($rows[2].c|ForEach-Object {$_.is.t}) -join ','
        Write-Host "$($rows[0].c.is.t) / $values"
        Assert-Phase ($values -ceq 'Synthetic,Sales 35,Sales 35' -and $rows[0].c.is.t -ceq 'Operating Profit does not exceed 15 oku') 'wrong cell values'
        Assert-Phase ($rows[0].c.s -eq '1' -and $rows[1].c[1].f -eq '2+3' -and (Get-FileHash "$sandbox\before\xl\styles.xml").Hash -eq (Get-FileHash "$sandbox\after\xl\styles.xml").Hash) 'style or formula'
    }
}
Invoke-Case Files 'BatchCancellation' {
    . $loadBatch
    $client.Fault='cancel'
    $csv=(1..51|ForEach-Object {"売上 $($_+100)"}) -join ','
    [IO.File]::WriteAllText("$sandbox\in.csv",$csv)
    $reason=''
    try{Invoke-YakuCsvTranslation -Source "$sandbox\in.csv" -Destination "$sandbox\out.csv" -Client $client}catch{$reason=$_.Exception.GetBaseException().Message}
    Assert-Phase ($reason -eq 'cancelled' -and $client.Turns.Count -eq 1 -and !(Test-Path "$sandbox\out.csv")) "cancelled batch $reason"
}
Invoke-Case Files 'BatchBoundaries' {
    . $loadBatch
    $cells=@(foreach($sheet in 'Alpha','Beta'){
        foreach($value in '売上 21','売上 22','売上 21'){
            @{text=$value;role='table_label';sheet=$sheet;address='';ctx='';styleIds=@();layer=0;textLinkSource=$false}
        }
    })
    $answers=@(Invoke-YakuBatchTranslation $client $cells ja_to_en oku full ([pscustomobject]@{}))
    Assert-Phase (($answers -join ',') -ceq 'Sales 21,Sales 22,Sales 21,Sales 21,Sales 22,Sales 21') 'sheet or mask mapping'
    Assert-Phase (($client.Turns.Kind -join ',') -eq 'translate,audit,translate,audit') 'sheet boundary'
    $client.Turns.Clear()
    $answers=@(Invoke-YakuBatchTranslation $client @(@{text='合成語';sheet='';layer=0;styleIds=@();textLinkSource=$false}) ja_to_en oku full $null)
    Assert-Phase (!$client.Turns.Count -and $answers[0] -ceq 'Synthetic') 'exact match sent'
}
Invoke-Case Files 'BatchAuditFix' {
    . $loadBatch
    function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId,[string[]]$Attachments=@()){
        if(!$Prompt.Contains("YAKULINGO_END:$RequestId")){throw 'missing audit marker'}
        '[[FIX:2]] type=missing || correction'
    }
    $errorCode=''
    try{Invoke-YakuAuditBatch $client @(@{Id=1;Masked='売上';Translation='Sales'},@{Id=2;Masked='利益';Translation='Profit'})}
    catch{$errorCode=$_.Exception.Message}
    Assert-Phase ($errorCode -eq 'pass2_issues') 'audit fix must stop publication'
}
Invoke-Case Files 'BatchStyleTags' {
    . $loadBatch
    $entry=@{Cell=@{text='⟪s1⟫売上⟪/s1⟫ 12';styleIds=@('s1');role='body';address='A1';sheet='Alpha';ctx=''};Value=$null}
    Invoke-YakuFileBatch $client @($entry) ja_to_en oku full $true
    Assert-Phase ($entry.Value -ceq '⟪s1⟫Sales⟪/s1⟫ 12' -and $client.Turns.Count -eq 2) 'rich text tags lost'
}
