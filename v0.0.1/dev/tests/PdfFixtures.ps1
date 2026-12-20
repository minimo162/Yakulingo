function New-PdfFixture([ValidateSet('mixed','layout','encrypted','broken','zero','six')]$Kind){
    if($Kind -eq 'broken'){return ,([Text.Encoding]::ASCII.GetBytes("%PDF-1.4 INVALID"))}
    function New-PdfStream($Content,$Attributes){
        "<< $Attributes /Length $($Content.Length) >>`nstream`n$Content`nendstream"
    }
    $jp='売上 <b>15</b>%'
    $hex=([BitConverter]::ToString([Text.Encoding]::BigEndianUnicode.GetBytes($jp))).Replace('-','')
    $maps=foreach($char in ($jp.ToCharArray()|Sort-Object -Unique)){
        '<{0:X4}> <{0:X4}>' -f [int]$char
    }
    $cmap="/CIDInit /ProcSet findresource begin 12 dict begin begincmap
/CMapName /Synthetic def /CMapType 2 def
1 begincodespacerange <0000> <FFFF> endcodespacerange
$($maps.Count) beginbfchar
$($maps -join "`n")
endbfchar endcmap CMapName currentdict /CMap defineresource pop end end"
    $objects=[Collections.Generic.List[string]]::new()
    $objects.Add('<< /Type /Catalog /Pages 2 0 R >>')
    $objects.Add('')
    $objects.Add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>')
    $objects.Add('<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiMin-W3 /Encoding /Identity-H /DescendantFonts [5 0 R] /ToUnicode 6 0 R >>')
    $objects.Add('<< /Type /Font /Subtype /CIDFontType0 /FontDescriptor << /Type /FontDescriptor /FontName /HeiseiMin-W3 /Flags 4 /FontBBox [0 -200 1000 900] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >> /BaseFont /HeiseiMin-W3 /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> >>')
    $objects.Add((New-PdfStream $cmap ''))
    $objects.Add((New-PdfStream ' ~~~  ~  ~~  ~  ' '/Type /XObject /Subtype /Image /Width 4 /Height 4 /ColorSpace /DeviceGray /BitsPerComponent 8'))
    $scan='q 420 0 0 500 40 100 cm /Scan Do Q'
    $pages=switch($Kind){
        mixed {
            "BT /F 12 Tf 40 765 Td (Sales SOURCECANARY 12.5%) Tj 0 -80 Td (Operating Profit -37) Tj ET"
            "BT /J 14 Tf 40 720 Td <$hex> Tj ET"
            $scan
            'BT /F 12 Tf 40 720 Td (?) Tj ET'
        }
        six {1..6 | ForEach-Object {$scan}}
        layout {
            (1..10 | ForEach-Object {
                $y=680-16*$_
                "BT /F 11 Tf 40 $y Td (Left$_ The annual sales were stable.) Tj ET BT /F 11 Tf 330 $y Td (Right$_ Demand increased again.) Tj ET"
            }) -join "`n"
            (1..4 | ForEach-Object {
                $y=680-20*$_
                "BT /F 11 Tf 40 $y Td (Item$_) Tj 130 0 Td (Price$_) Tj 130 0 Td (Total$_) Tj ET"
            }) -join "`n"
        }
        encrypted {$scan}
    }
    $kids=foreach($content in $pages){
        $id=$objects.Count+1
        "$id 0 R"
        $objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F 3 0 R /J 4 0 R >> /XObject << /Scan 7 0 R >> >> /Contents $($id+1) 0 R >>")
        $objects.Add((New-PdfStream $content ''))
    }
    $objects[1]="<< /Type /Pages /Kids [$($kids -join ' ')] /Count $(@($pages | Where-Object {$_}).Count) >>"
    $encrypt=''
    if($Kind -eq 'encrypted'){
        $objects.Add("<< /Filter /Standard /V 1 /R 2 /P -4 /O <$('01'*32)> /U <$('02'*32)> >>")
        $encrypt="/Encrypt $($objects.Count) 0 R /ID [<$('03'*16)> <$('03'*16)>]"
    }
    # All stream data is ASCII so character offsets are byte offsets.
    $doc="%PDF-1.4`n"
    $xref="xref`n0 $($objects.Count+1)`n0000000000 65535 f `n"
    for($i=0;$i -lt $objects.Count;$i++){
        $xref+=("{0:D10} 00000 n `n" -f $doc.Length)
        $doc+="$($i+1) 0 obj`n$($objects[$i])`nendobj`n"
    }
    $doc+="$xref"+"trailer`n<< /Size $($objects.Count+1) /Root 1 0 R $encrypt >>`nstartxref`n$($doc.Length)`n%%EOF`n"
    return ,([Text.Encoding]::ASCII.GetBytes($doc))
}
function New-PdfImagePage($Number){
    @{page=$Number;mode='image';image='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='}
}
function New-PdfRequest([object[]]$Pages){
    @{name='sample.pdf';direction='en_to_ja';unitMode='oku';style='full';pages=$Pages}
}
function Assert-NoPdfTemp {
    $folder="$env:YAKULINGO_V0_DATA_ROOT\tmp\pdf"
    Assert-Phase (!(Test-Path $folder) -or !(Get-ChildItem $folder -Recurse -Force)) 'PDF temporary files remain'
}
function Start-PdfTestJob($Body){
    $response=Send-TestHttp /api/jobs/pdf POST $Body $headers
    Assert-Phase ($response.status -eq 200) "PDF start HTTP $($response.status)"
    $id=($response.body|ConvertFrom-Json).id
    Assert-Phase ($id -cmatch '^[a-f0-9]{32}$') 'missing job id'
    "/api/jobs/$id"
}
function Wait-PdfJob($Route){
    $watch=[Diagnostics.Stopwatch]::StartNew()
    do{
        $result=(Send-TestHttp $Route GET $null $headers).body|ConvertFrom-Json
        if($result.status -ne 'running'){return $result}
        Start-Sleep -Milliseconds 60
    }while($watch.Elapsed.TotalSeconds -lt 30)
    throw 'PDF job timeout'
}
