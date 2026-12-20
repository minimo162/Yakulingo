function New-WorkbookFixture($source,$macro) {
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
