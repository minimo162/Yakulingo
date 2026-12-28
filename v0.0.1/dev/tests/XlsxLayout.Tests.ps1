$layoutHost="$dev\tests\Start-TestHost.ps1"
# 実行前から開いている Excel と、テストが起動した Excel（PID と開始時刻）。最後に見比べる。
$layoutExcel=@(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object {$null=$_.Handle;$_})
$layoutOwn=[Collections.Generic.List[string]]::new()
$layoutModules={
    foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','TextTsvPipeline','CopilotClient','CustomStyles','JobRequests','CsvPipeline','XlsxPipeline','XlsxLayoutEngine','OcrLines'){. "$app\src\$module.ps1"}
    . "$dev\tests\TestTranslator.ps1"
    Initialize-YakuOpenXml
}
function Test-LayoutExcel([string]$Line){
    # 控えた PID と開始時刻が両方とも合う Excel が、まだ残っているか。終わりかけのプロセスは開けないことがあるので、一覧の値だけで見る。
    $id,$ticks=$Line.Split(' ')
    foreach($found in Get-CimInstance Win32_Process -Filter "ProcessId=$id AND Name='EXCEL.EXE'"){if([Math]::Abs($found.CreationDate.Ticks-[long]$ticks) -lt 10000){return $true}}
    $false
}
function Invoke-LayoutCase([string]$Name,[scriptblock]$Check){
    try{Invoke-Case Layout $Name {
        try{& $Check}finally{
            if([IO.File]::Exists("$sandbox\excel.txt")){foreach($line in [IO.File]::ReadAllLines("$sandbox\excel.txt")){
                $layoutOwn.Add($line)
                # PC が忙しいと、終えた Excel が消えきるまで 10 秒以上かかる。待ってから一時フォルダーを消す。それでも残れば ExcelProcesses が失敗にする。
                $clock=[Diagnostics.Stopwatch]::StartNew()
                while((Test-LayoutExcel $line) -and $clock.Elapsed.TotalSeconds -lt 60){Start-Sleep -Milliseconds 250}
            }}
        }
    }}finally{$env:YAKU_GRID_SCENARIO=$null}
}

# ---- 合成した方眼紙のブック
function Get-LayoutColumn([int]$Number){
    $name=''
    for($n=$Number;$n -gt 0;$n=[int][Math]::Floor(($n-1)/26)){$name=[string][char](65+($n-1)%26)+$name}
    $name
}
function New-LayoutSheet([string]$Name,[object[]]$Columns,[hashtable]$More=@{}){
    # Columns は @(先頭列,最終列,幅) の並び。More は rows（行高）・area（印刷範囲）・page・header・drawing・fit。
    @{name=$Name;cols=$Columns;more=$More;cells=[Collections.Generic.List[object]]::new();merges=[Collections.Generic.List[string]]::new()}
}
function Add-LayoutCell($Sheet,[int]$Row,[int]$Column,[int]$Style,[hashtable]$Value=@{},[int]$LastRow=$Row,[int]$LastColumn=$Column){
    # Value は @{t=文字列}・@{v=数値}・@{f=数式;v=値}。LastRow・LastColumn を付けると結合する。
    for($r=$Row;$r -le $LastRow;$r++){for($c=$Column;$c -le $LastColumn;$c++){
        $cell=@{r=$r;c=$c;s=$Style}
        if($r -eq $Row -and $c -eq $Column){$cell+=$Value}
        $Sheet.cells.Add($cell)
    }}
    if($LastRow -gt $Row -or $LastColumn -gt $Column){$Sheet.merges.Add("$(Get-LayoutColumn $Column)${Row}:$(Get-LayoutColumn $LastColumn)$LastRow")}
}
function New-LayoutBook([string]$Path,[object[]]$Sheets,[string]$BookType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'){
    # 書式の番号：1 見出し 2 枠・中央 3 枠・左 4 枠・数値 5 枠なし 6 小さい字 7 枠・折返し・上 8 枠・縦書き 9 枠・縮小 10 左だけ罫線 11 中央 12 右 13 折返し
    $looks=@(
        @{size=14;bold=$true;align='horizontal="center" vertical="center"'},@{line='lrtb';align='horizontal="center" vertical="center"'},@{line='lrtb';align='vertical="center"'},
        @{line='lrtb';align='horizontal="right" vertical="center"';format=3},@{},@{size=9},@{size=10;line='lrtb';align='vertical="top" wrapText="1"'},
        @{line='lrtb';align='horizontal="center" vertical="center" textRotation="255"'},@{line='lrtb';align='vertical="center" shrinkToFit="1"'},
        @{line='l'},@{align='horizontal="center"'},@{align='horizontal="right"'},@{align='wrapText="1"'}
    )
    $main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $package='http://schemas.openxmlformats.org/package/2006'
    $mime='application/vnd.openxmlformats-officedocument'
    $head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $escape={param($text) [Security.SecurityElement]::Escape($text)}
    $font={param($size,$bold) '<font>'+$(if($bold){'<b/>'})+"<sz val=`"$size`"/><name val=`"ＭＳ Ｐゴシック`"/><family val=`"3`"/><charset val=`"128`"/></font>"}
    $fonts=& $font 11
    $borders='<border><left/><right/><top/><bottom/><diagonal/></border>'
    $formats='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    for($i=1;$i -le $looks.Count;$i++){
        $look=$looks[$i-1]
        $fonts+=& $font $(if($look['size']){$look.size}else{11}) $look['bold']
        $borders+='<border>'+(-join @(foreach($side in 'left','right','top','bottom'){if($look['line'] -and $look.line.Contains($side.Substring(0,1))){"<$side style=`"thin`"><color auto=`"1`"/></$side>"}else{"<$side/>"}}))+'<diagonal/></border>'
        $formats+="<xf numFmtId=`"$([int]$look['format'])`" fontId=`"$i`" fillId=`"0`" borderId=`"$i`" xfId=`"0`" applyNumberFormat=`"1`" applyFont=`"1`" applyBorder=`"1`" applyAlignment=`"1`"><alignment $($look['align'])/></xf>"
    }
    $count=$looks.Count+1
    $parts=[ordered]@{'xl/styles.xml'="$head<styleSheet xmlns=`"$main`"><fonts count=`"$count`">$fonts</fonts><fills count=`"2`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill></fills><borders count=`"$count`">$borders</borders><cellStyleXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`"/></cellStyleXfs><cellXfs count=`"$count`">$formats</cellXfs><cellStyles count=`"1`"><cellStyle name=`"標準`" xfId=`"0`" builtinId=`"0`"/></cellStyles></styleSheet>"}
    $types="<Override PartName=`"/xl/workbook.xml`" ContentType=`"$BookType`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"$mime.spreadsheetml.styles+xml`"/><Override PartName=`"/xl/sharedStrings.xml`" ContentType=`"$mime.spreadsheetml.sharedStrings+xml`"/>"
    $strings=[Collections.Generic.List[string]]::new()
    $list=$links=$names=''
    for($n=1;$n -le $Sheets.Count;$n++){
        $sheet=$Sheets[$n-1]
        $more=$sheet.more
        $heights=if($more['rows']){$more.rows}else{@{}}
        $xml="$head<worksheet xmlns=`"$main`" xmlns:r=`"$rel`">"+$(if($more['fit']){'<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'})+
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="13.5"/><cols>'+
            (-join @(foreach($col in $sheet.cols){"<col min=`"$($col[0])`" max=`"$($col[1])`" width=`"$($col[2])`" customWidth=`"1`"/>"}))+'</cols><sheetData>'
        $rows=@{}
        foreach($cell in $sheet.cells){if(!$rows.ContainsKey($cell.r)){$rows[$cell.r]=[Collections.Generic.List[object]]::new()};$rows[$cell.r].Add($cell)}
        foreach($r in @($rows.Keys)+@($heights.Keys) | Sort-Object -Unique){
            $xml+="<row r=`"$r`""+$(if($heights.ContainsKey($r)){" ht=`"$($heights[$r])`" customHeight=`"1`""})+'>'
            if($rows.ContainsKey($r)){foreach($cell in $rows[$r] | Sort-Object {$_.c}){
                $start="<c r=`"$(Get-LayoutColumn $cell.c)$r`" s=`"$($cell.s)`""
                $xml+=if($cell.ContainsKey('t')){$strings.Add($cell.t);"$start t=`"s`"><v>$($strings.Count-1)</v></c>"}
                    elseif($cell.ContainsKey('v')){"$start>"+$(if($cell.ContainsKey('f')){"<f>$($cell.f)</f>"})+"<v>$($cell.v)</v></c>"}
                    else{"$start/>"}
            }}
            $xml+='</row>'
        }
        $xml+='</sheetData>'
        if($sheet.merges.Count){$xml+="<mergeCells count=`"$($sheet.merges.Count)`">"+(-join @(foreach($range in $sheet.merges){"<mergeCell ref=`"$range`"/>"}))+'</mergeCells>'}
        $xml+='<pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>'+$(if($more['page']){$more.page}else{'<pageSetup paperSize="9" orientation="portrait"/>'})+$more['header']
        if($more['drawing']){
            $xml+='<drawing r:id="rId1"/>'
            $parts["xl/worksheets/_rels/sheet$n.xml.rels"]="$head<Relationships xmlns=`"$package/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/drawing`" Target=`"../drawings/drawing$n.xml`"/></Relationships>"
            $parts["xl/drawings/drawing$n.xml"]=$head+$more.drawing
            $types+="<Override PartName=`"/xl/drawings/drawing$n.xml`" ContentType=`"$mime.drawing+xml`"/>"
        }
        $parts["xl/worksheets/sheet$n.xml"]="$xml</worksheet>"
        $types+="<Override PartName=`"/xl/worksheets/sheet$n.xml`" ContentType=`"$mime.spreadsheetml.worksheet+xml`"/>"
        $list+="<sheet name=`"$($sheet.name)`" sheetId=`"$n`" r:id=`"rId$n`"/>"
        $links+="<Relationship Id=`"rId$n`" Type=`"$rel/worksheet`" Target=`"worksheets/sheet$n.xml`"/>"
        if($more['area']){$names+="<definedName name=`"_xlnm.Print_Area`" localSheetId=`"$($n-1)`">'$($sheet.name)'!$($more.area)</definedName>"}
    }
    $parts['xl/sharedStrings.xml']="$head<sst xmlns=`"$main`" count=`"$($strings.Count)`" uniqueCount=`"$($strings.Count)`">"+(-join @(foreach($text in $strings){"<si><t xml:space=`"preserve`">$(& $escape $text)</t></si>"}))+'</sst>'
    $parts['xl/workbook.xml']="$head<workbook xmlns=`"$main`" xmlns:r=`"$rel`"><bookViews><workbookView/></bookViews><sheets>$list</sheets>"+$(if($names){"<definedNames>$names</definedNames>"})+'</workbook>'
    $parts['xl/_rels/workbook.xml.rels']="$head<Relationships xmlns=`"$package/relationships`">$links<Relationship Id=`"rId901`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId902`" Type=`"$rel/sharedStrings`" Target=`"sharedStrings.xml`"/></Relationships>"
    $parts['_rels/.rels']="$head<Relationships xmlns=`"$package/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
    $parts['[Content_Types].xml']="$head<Types xmlns=`"$package/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/>$types</Types>"
    $zip=[IO.Compression.ZipFile]::Open($Path,'Create')
    try{foreach($name in $parts.Keys){
        $writer=[IO.StreamWriter]::new($zip.CreateEntry($name).Open())
        try{$writer.Write($parts[$name])}finally{$writer.Dispose()}
    }}finally{$zip.Dispose()}
}
function Read-LayoutPart([string]$Path,[string]$Name){
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try{
        $reader=[IO.StreamReader]::new($zip.GetEntry($Name).Open())
        try{$reader.ReadToEnd()}finally{$reader.Dispose()}
    }finally{$zip.Dispose()}
}
function Copy-LayoutBook([string]$From,[string]$To,[string]$Name,[string]$Old,[string]$New){
    # 部品の並びを変えずに、Name の中の Old だけを New に書き換えた写しを作る。
    $source=[IO.Compression.ZipFile]::OpenRead($From)
    $target=[IO.Compression.ZipFile]::Open($To,'Create')
    try{foreach($entry in $source.Entries){
        $reader=[IO.StreamReader]::new($entry.Open())
        try{$text=$reader.ReadToEnd()}finally{$reader.Dispose()}
        if($entry.FullName -ceq $Name){
            Assert-Phase ($text.Contains($Old)) "text not found: $Old"
            $text=$text.Replace($Old,$New)
        }
        $writer=[IO.StreamWriter]::new($target.CreateEntry($entry.FullName).Open())
        try{$writer.Write($text)}finally{$writer.Dispose()}
    }}finally{$target.Dispose();$source.Dispose()}
}
function New-LayoutShapes([object[]]$Shapes,[string]$Font){
    # Shapes は @(名前,種類,左の列,上の行,右の列,下の行,文字の大きさ,文字) の並び。列と行は 0 から数えた枠線の位置。種類の後ろに「 つまみ=値」を付けられる。
    $xml='<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    $corner={param($tag,$column,$row) "<xdr:$tag><xdr:col>$column</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:$tag>"}
    $look=if($Font){"><a:latin typeface=`"$Font`"/><a:ea typeface=`"$Font`"/></a:rPr>"}else{'/>'}
    $id=1
    foreach($s in $Shapes){
        $id++
        $kind,$knobs=$s[1].Split(' ')
        $knobs=-join @(foreach($knob in $knobs){$pair=$knob.Split('=');"<a:gd name=`"$($pair[0])`" fmla=`"val $($pair[1])`"/>"})
        $xml+='<xdr:twoCellAnchor>'+(& $corner from $s[2] $s[3])+(& $corner to $s[4] $s[5])+"<xdr:sp macro=`"`" textlink=`"`"><xdr:nvSpPr><xdr:cNvPr id=`"$id`" name=`"$($s[0])`"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=`"0`" y=`"0`"/><a:ext cx=`"1676400`" cy=`"514350`"/></a:xfrm><a:prstGeom prst=`"$kind`"><a:avLst>$knobs</a:avLst></a:prstGeom><a:solidFill><a:srgbClr val=`"FFFFFF`"/></a:solidFill><a:ln w=`"9525`"><a:solidFill><a:srgbClr val=`"000000`"/></a:solidFill></a:ln></xdr:spPr>"+
            "<xdr:txBody><a:bodyPr vertOverflow=`"clip`" horzOverflow=`"clip`" wrap=`"square`" anchor=`"ctr`"/><a:lstStyle/><a:p><a:r><a:rPr lang=`"ja-JP`" altLang=`"en-US`" sz=`"$($s[6]*100)`"$look<a:t>$($s[7])</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"
    }
    "$xml</xdr:wsDr>"
}
$layoutAmounts='1234567','4567890','1234500','987600','345000','7134990'
function New-LayoutForm([string]$Path){
    # 1 ページの申請書。英語にすると、隣の枠・紙の右端・縦の枠からあふれる。
    $rows=@{}
    foreach($r in 1..30){$rows[$r]=18}
    $sheet=New-LayoutSheet '申請書' @(,@(1,46,2)) @{rows=$rows}
    Add-LayoutCell $sheet 2 10 1 @{t='設備投資計画申請書'} 3 36
    Add-LayoutCell $sheet 5 2 2 @{t='申請部署'} 5 7
    Add-LayoutCell $sheet 5 8 3 @{t='生産技術部 設備計画グループ'} 5 23
    Add-LayoutCell $sheet 5 24 2 @{t='申請日'} 5 29
    Add-LayoutCell $sheet 5 30 3 @{t='2026年12月25日'} 5 45
    Add-LayoutCell $sheet 6 2 2 @{t='投資区分'} 6 7
    Add-LayoutCell $sheet 6 8 3 @{t='老朽設備の更新および能力増強'} 6 23
    Add-LayoutCell $sheet 6 24 2 @{t='承認番号'} 6 29
    Add-LayoutCell $sheet 6 30 4 @{v=1234567} 6 45
    Add-LayoutCell $sheet 8 2 5 @{t='１．投資の目的および期待される効果について'}
    Add-LayoutCell $sheet 9 2 7 @{t="老朽化した塗装設備を更新し、年間1,250百万円の生産損失を回避する。`n更新により不良率を3.5%から1.2%まで低減し、営業利益を約320億円改善する見込みである。ただし、為替が145円を超えた場合は再評価する。"} 14 45
    Add-LayoutCell $sheet 16 2 8 @{t='費用内訳'} 25 3
    $r=16
    foreach($row in @('塗装ロボット本体および制御装置一式',4567890),@('据付工事費および試運転調整費',1234500),@('既存設備の撤去費用および産業廃棄物処理費',987600),@('予備品購入費',345000),@('合計',7134990)){
        Add-LayoutCell $sheet $r 4 3 @{t=$row[0]} ($r+1) 22
        Add-LayoutCell $sheet $r 23 4 @{v=$row[1]} ($r+1) 30
        Add-LayoutCell $sheet $r 31 9 @{t='当初予算の範囲内で対応する'} ($r+1) 45
        $r+=2
    }
    Add-LayoutCell $sheet 27 2 6 @{t='※ 上記の金額には消費税および地方消費税を含まない。詳細な見積書は別紙を参照のこと。'}
    Add-LayoutCell $sheet 28 41 6 @{t='経理部受付'}
    New-LayoutBook $Path @(,$sheet)
}
function New-LayoutReport([string]$Path){
    # 2 ページのシート（印刷範囲・数式・図形）と、横向きで幅を合わせるシート（ヘッダー・フッター）。
    $drawing=New-LayoutShapes @(,@('メモ','rect',26,83,38,86,11,'原材料価格の上昇を販売価格へ転嫁できなかったため'))
    $first=New-LayoutSheet '業績サマリ' @(,@(1,46,2)) @{area='$A$1:$AT$88';drawing=$drawing}
    Add-LayoutCell $first 2 10 1 @{t='月次業績報告書'} 3 36
    Add-LayoutCell $first 5 2 2 @{t='報告部門'} 5 8
    Add-LayoutCell $first 5 9 3 @{t='海外営業統括部'} 5 26
    Add-LayoutCell $first 5 27 2 @{t='確認欄'} 5 33
    Add-LayoutCell $first 5 34 3 @{} 5 45
    foreach($k in 1..12){
        $r=1+6*$k
        $c=2
        foreach($label in @('項目',14),@('当月実績',24),@('当月計画',34),@('差異',45)){Add-LayoutCell $first $r $c 2 @{t=$label[0]} $r $label[1];$c=$label[1]+1}
        foreach($n in 1..3){
            $q=$r+$n
            Add-LayoutCell $first $q 2 3 @{t="原材料費 第${n}工場"} $q 14
            Add-LayoutCell $first $q 15 4 @{v=1000*$k+$n} $q 24
            Add-LayoutCell $first $q 25 4 @{v=900*$k+$n} $q 34
            Add-LayoutCell $first $q 35 4 @{f="O$q-Y$q";v=100*$k} $q 45
        }
    }
    Add-LayoutCell $first 78 2 5 @{t='差異の主な要因および今後の対応方針'}
    Add-LayoutCell $first 79 2 7 @{t="原材料価格の上昇を販売価格へ転嫁できなかったため`n次回の報告では、在庫の削減状況をあわせて報告すること。"} 82 45
    $second=New-LayoutSheet '製品別内訳' @(@(1,1,18),@(2,4,14),@(5,5,40)) @{
        fit=$true;page='<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>';header='<headerFooter><oddHeader>&amp;C月次業績報告書</oddHeader><oddFooter>&amp;P / &amp;N ページ</oddFooter></headerFooter>'
        rows=@{4=30;5=30;6=30;7=15;8=15;9=15;10=30}}
    Add-LayoutCell $second 1 1 1 @{t='海外営業統括部'}
    $c=1
    foreach($label in '項目','当月実績','当月計画','差異','確認欄'){Add-LayoutCell $second 3 $c 2 @{t=$label};$c++}
    foreach($r in 4..10){
        Add-LayoutCell $second $r 1 3 @{t="製品群 第$($r-3)号"}
        Add-LayoutCell $second $r 2 4 @{v=1000+$r}
        Add-LayoutCell $second $r 3 4 @{v=900+$r}
        Add-LayoutCell $second $r 4 4 @{f="B$r-C$r";v=100}
        Add-LayoutCell $second $r 5 7 @{t='次回の報告では、在庫の削減状況をあわせて報告すること。'}
    }
    New-LayoutBook $Path @($first,$second)
}

# ---- 依頼と確認
function New-LayoutRequest([string]$Path,[hashtable]$More=@{}){
    $request=@{name=[IO.Path]::GetFileName($Path);data=[Convert]::ToBase64String([IO.File]::ReadAllBytes($Path));direction='ja_to_en';unitMode='oku'}
    foreach($key in $More.Keys){$request[$key]=$More[$key]}
    $request
}
function Start-LayoutJob([string]$Route,$Payload){
    $reply=Send-TestHttp $Route POST $Payload $headers
    Assert-Phase ($reply.status -eq 200) "$Route HTTP $($reply.status) $($reply.body)"
    "/api/jobs/$(($reply.body|ConvertFrom-Json).id)"
}
function Wait-LayoutJob([string]$Route,[string]$Expected='completed'){
    $clock=[Diagnostics.Stopwatch]::StartNew()
    while($true){
        $body=(Send-TestHttp $Route GET $null $headers).body
        if($body -cnotmatch '\A\{[^{]*"status":"running"' -and !($body.Length -lt 4000 -and ($body|ConvertFrom-Json).status -eq 'running')){break}
        if($clock.Elapsed.TotalSeconds -gt 180){throw 'layout job timeout'}
        Start-Sleep -Milliseconds 150
    }
    Assert-Phase (!$body.Contains('⟦')) 'mask in the reply'
    $state=$body|ConvertFrom-Json
    Assert-Phase ($state.status -ceq $Expected) "layout job $($state.status), expected $Expected"
    $state
}
function Read-LayoutPdf([string]$Data){
    # 紙面に実際に出ている文字。空白とカンマは読み違えやすいので除いて比べる。文字認識の無い PC では空。
    $reader=Get-YakuOcrReader
    $text=@(foreach($png in ConvertTo-YakuPdfPng ([Convert]::FromBase64String($Data)) 200){foreach($row in $reader::Read($png,'ja')){$row.Text}}) -join '|'
    $text -replace '[ ,.]',''
}
function Get-LayoutPages([string[]]$Files,[string[]]$Names){
    # 出力した Excel ファイルを、別に起動した Excel で開き直して印刷ページ数を数える。Excel が答えるシートごとのページ数はまれに 1 ずれるので、PDF にして数える。
    $excel=Open-YakuExcel
    Assert-Phase ($null -ne $excel) 'isolated Excel did not start'
    try{foreach($file in $Files){
        $null=Export-YakuExcelPdf $excel $file "$sandbox\pages.pdf" $null
        $pages=Read-YakuSheetPages $excel $file $Names
        Assert-Phase (@($Names | Where-Object {$pages[$_] -ge 1}).Count -eq $Names.Count) "sheet pages of $([IO.Path]::GetFileName($file))"
        Get-YakuPdfPageCount ([IO.File]::ReadAllBytes("$sandbox\pages.pdf"))
    }}finally{Close-YakuExcel $excel}
}
function Assert-LayoutWarnings($State,[string[]]$Places){
    $warnings=@($State.layoutReport.warnings)
    $expected=if($Places.Count){'大幅な短縮（意味の省略がないか確認）: '+($Places -join '、')}else{''}
    Assert-Phase ($warnings.Count -eq [int]($Places.Count -gt 0) -and ($warnings -join '') -ceq [string]$expected) "warnings $($warnings -join ' / ')"
    $marked=@(foreach($sheet in $State.preview.sheets){
        foreach($cell in $sheet.cells){
            if($cell.PSObject.Properties['heavyShortened'] -and $cell.heavyShortened){
                Assert-Phase ($cell.shortened -eq $true) 'heavy item missing shortened flag'
                $sheet.name+'!'+$cell.addr
            }
        }
    })
    Assert-Phase (($marked -join ',') -ceq ($Places -join ',')) "shortening flags $($marked -join ',')"
}
function Assert-LayoutFit($State,[int]$Pages,[string[]]$Places=@()){
    $report=$State.layoutReport
    Write-Host "pages=$($report.origPages)->$($report.finalPages) adjusted=$($report.adjustedCells) shortened=$($report.shortenedItems) min=$($report.minEffectiveFontPt) scale=$($report.printScalePercent) vision=$($report.visionChecked)"
    Assert-Phase ($State.pdfEngine -ceq 'excel_com') "engine $($State.pdfEngine)"
    Assert-Phase ($report.origPages -eq $Pages -and $report.finalPages -eq $Pages) "pages $($report.origPages) $($report.finalPages)"
    Assert-Phase ($report.adjustedCells -gt 0 -and $report.shortenedItems -gt 0 -and $report.minEffectiveFontPt -ge 6.5 -and $report.printScalePercent -ge 85) 'layout report'
    Assert-Phase (!@($report.overflowItems).Count -and !@($report.untranslatedItems).Count) "warnings $($report.warnings -join ' / ')"
    Assert-LayoutWarnings $State $Places
    Assert-Phase ($State.preview.origPagesPng.Count -eq $Pages -and $State.preview.finalPagesPng.Count -eq $Pages) 'page images'
    foreach($data in $State.origPdfData,$State.pdfData){Assert-Phase ([Text.Encoding]::ASCII.GetString([Convert]::FromBase64String($data),0,5) -ceq '%PDF-') 'PDF header'}
}

Invoke-LayoutCase 'VisualBox' {
    # 空いた隣・罫線の壁・値のあるセル・結合・印刷範囲・左右対称・折返し。
    . $layoutModules
    $sheet=New-LayoutSheet '枠' @(,@(1,24,2)) @{area='$A$1:$T$20';rows=@{2=18;6=18;7=18}}
    foreach($cell in @(2,2,5,'罫線の手前まで'),@(3,2,5,'値の手前まで'),@(4,6,5,'左'),@(4,10,11,'左右対称'),@(4,18,5,'右'),@(5,15,12,'左へ'),@(8,2,5,'結合の手前'),@(9,18,5,'印刷範囲まで'),@(10,2,13,'折り返す枠')){
        Add-LayoutCell $sheet $cell[0] $cell[1] $cell[2] @{t=$cell[3]}
    }
    Add-LayoutCell $sheet 2 8 10
    Add-LayoutCell $sheet 3 6 5 @{v=5}
    Add-LayoutCell $sheet 5 11 5 @{v=7}
    Add-LayoutCell $sheet 6 4 5 @{t='結合した枠'} 7 11
    Add-LayoutCell $sheet 8 6 5 @{t='別の枠'} 8 8
    New-LayoutBook "$sandbox\box.xlsx" @(,$sheet)
    $items=@{}
    foreach($item in ([YakuV0.Api]::ExtractLayout("$sandbox\box.xlsx",'{"cells":false,"direction":"ja_to_en"}')|ConvertFrom-Json).items){$items[$item.address]=$item}
    $expected=@{B2=6;B3=4;F4=4;J4=7;R4=3;O5=4;D6=8;B8=4;F8=3;R9=3;B10=1}
    foreach($address in $expected.Keys){
        $item=$items[$address]
        Assert-Phase ($item.effectiveColSpan -eq $expected[$address] -and $item.effectiveWidthPt -eq 12*$expected[$address]) "$address span=$($item.effectiveColSpan) width=$($item.effectiveWidthPt)"
    }
    Assert-Phase ($items.D6.effectiveHeightPt -eq 36 -and $items.B2.effectiveHeightPt -eq 18 -and $items.D6.charBudget -gt $items.B2.charBudget -and $items.B2.charBudget -gt $items.B3.charBudget -and $items.B10.charBudget -ge 1) 'height or budget'
}
Invoke-LayoutCase 'LongTableLabel' {
    . $layoutModules
    $sheet=New-LayoutSheet '狭列' @(,@(1,2,13)) @{rows=@{1=15}}
    Add-LayoutCell $sheet 1 1 3 @{t='操作マニュアル作成（日本語・英語）'}
    Add-LayoutCell $sheet 1 2 4 @{v=1}
    New-LayoutBook "$sandbox\label.xlsx" @(,$sheet)
    $request=@{direction='ja_to_en';items=@(@{itemId='狭列::cell::A1';text='Prepare User Manual (JP/EN)'})}
    foreach($fixed in $false,$true){
        $request.fixedRows=@(if($fixed){'狭列'})
        $source=([YakuV0.Api]::ExtractLayout("$sandbox\label.xlsx",($request|ConvertTo-Json -Depth 4 -Compress))|ConvertFrom-Json).items[0]
        if(!$fixed){$expanded=$source.charBudget}
        else{Assert-Phase ($expanded -eq [Math]::Min(36,3*[int]$source.charBudget) -and $expanded -gt $source.charBudget) "label budget $expanded vs $($source.charBudget)"}
        $parts=[YakuV0.Api]::WriteLayout("$sandbox\label.xlsx","$sandbox\label-$fixed.xlsx",($request|ConvertTo-Json -Depth 4 -Compress))
        $fit=($parts[0]|ConvertFrom-Json).layout.items[0]
        if($fixed){Assert-Phase (!$fit.grown -and $fit.effectiveHeightPt -eq 15) 'fixed row expanded'}
        else{Assert-Phase ($fit.wrap -and $fit.grown -and $fit.lines -in 2,3 -and !$fit.overflow -and $fit.effectiveHeightPt -gt 15) "label $($fit|ConvertTo-Json -Compress)"}
    }
}
Invoke-LayoutCase 'QuotationB9' {
    . $layoutModules
    # 2 枚目は同じ文を余裕のある高さで印刷する画像比較用の基準。
    $sheet=New-LayoutSheet 'Quote' @(,@(1,2,8)) @{area='$A$1:$B$10'}
    $ref=New-LayoutSheet 'Reference' @(,@(1,2,8)) @{area='$A$1:$B$10';rows=@{9=40}}
    foreach($page in $sheet,$ref){Add-LayoutCell $page 9 2 6 @{t='翻訳ワークフロー設定'}}
    $src="$sandbox\quote.xlsx"; $out="$sandbox\english.xlsx"
    New-LayoutBook "$sandbox\base.xlsx" @($sheet,$ref)
    Copy-LayoutBook "$sandbox\base.xlsx" $src 'xl/styles.xml' '<sz val="9"/><name val="ＭＳ Ｐゴシック"/>' '<sz val="6.65"/><name val="游ゴシック"/>'
    $part='xl/worksheets/sheet1.xml'
    Assert-Phase ((Read-LayoutPart $src $part).Contains('<row r="9">')) 'input row already sized'
    $request=@{direction='ja_to_en';items=@(
        @{itemId='Quote::cell::B9';text='Trans. WF Setup'},
        @{itemId='Reference::cell::B9';text='Trans. WF Setup';wrap=$true}
    )}
    foreach($fixed in $true,$false){
        $request.fixedRows=@(if($fixed){'Quote'})
        $file=if($fixed){"$sandbox\fixed.xlsx"}else{$out}
        $parts=[YakuV0.Api]::WriteLayout($src,$file,($request|ConvertTo-Json -Depth 4 -Compress))
        $fit=($parts[0]|ConvertFrom-Json).layout.items[0]
        Write-Host ($fit|ConvertTo-Json -Compress)
        Assert-Phase ($fit.effectiveWidthPt -eq 48 -and $fit.originalFontSizePt -eq 6.65) 'B9 geometry'
        if($fixed){
            Assert-Phase (!$fit.wrap -and $fit.lines -eq 1 -and $fit.overflow -and $fit.maxChars -lt 15) 'B9 needs a single-line rewrite'
        }else{
            Assert-Phase ($fit.fontSizePt -eq 6.65 -and $fit.wrap -and $fit.grown -and $fit.lines -eq 2 -and !$fit.overflow) 'B9 did not wrap'
        }
    }
    $row=([xml](Read-LayoutPart $out $part)).worksheet.sheetData.row
    Assert-Phase ($row.customHeight -eq '1' -and [double]$row.ht -ge 25) 'B9 row height'
    Assert-Phase ([YakuV0.Api]::Verify($src,$out,$true)|ConvertFrom-Json).ok 'B9 format'
    $excel=Open-YakuExcel
    Assert-Phase ($null -ne $excel) 'isolated Excel did not start'
    try{
        foreach($file in $src,$out){
            $pdf="$file.pdf"
            $null=Export-YakuExcelPdf $excel $file $pdf $null
            $bytes=[IO.File]::ReadAllBytes($pdf)
            Assert-Phase ((Get-YakuPdfPageCount $bytes) -eq 2) 'quotation page count'
        }
    }finally{Close-YakuExcel $excel}
    # 罫線も他の文字もない範囲で各行のインクの高さ・幅・画素数を測る。
    Add-Type -AssemblyName System.Drawing
    $bands=@(foreach($png in ConvertTo-YakuPdfPng $bytes 200){
        $stream=[IO.MemoryStream]::new($png)
        $bmp=[Drawing.Bitmap]::new($stream)
        try{
            $ink=0
            for($y=240;$y -le 540;$y++){
                $count=0
                for($x=180;$x -le 430;$x++){
                    if($bmp.GetPixel($x,$y).R -ge 160){continue}
                    if(!$ink){$top=$y;$left=$right=$x}
                    $left=[Math]::Min($left,$x);$right=[Math]::Max($right,$x)
                    $count++;$ink++
                }
                if(!$count -and $ink){
                    [pscustomobject]@{Height=$y-$top;Width=$right-$left+1;Ink=$ink}
                    $ink=0
                }
            }
        }finally{$bmp.Dispose();$stream.Dispose()}
    })
    Write-Host "B9 200dpi $($bands|ConvertTo-Json -Compress)"
    Assert-Phase ($bands.Count -eq 4) 'expected two lines on each page'
    foreach($i in 0,1){
        $actual=$bands[$i];$full=$bands[$i+2]
        Assert-Phase ($full.Height -ge 10 -and $full.Width -ge 38 -and [Math]::Abs($actual.Height-$full.Height) -le 1 -and [Math]::Abs($actual.Width-$full.Width) -le 1 -and $actual.Ink -ge 0.9*$full.Ink) "B9 clipped line $($i+1)"
    }
}
Invoke-LayoutCase 'QuotationGrid' {
    . $layoutModules
    $src="$sandbox\sample_quotation.xlsx"
    if($env:YAKU_TEST_QUOTATION){
        Copy-Item -LiteralPath $env:YAKU_TEST_QUOTATION -Destination $src
    }else{
        # 見積書の自動行高・既定列幅・右隣の数値と数式・横に長い注記を再現する。
        $q=New-LayoutSheet '見積書' @(,@(1,6,8.75))
        $s=New-LayoutSheet 'スケジュール' @(,@(1,4,8.75))
        Add-LayoutCell $s 1 1 0 @{t='日程'}
        Add-LayoutCell $q 1 1 1 @{t='御見積書'}
        Add-LayoutCell $q 7 2 0 @{t='品目・作業内容'}
        foreach($r in 8..10){
            Add-LayoutCell $q $r 1 0 @{v=1}
            Add-LayoutCell $q $r 2 0 @{t=@('要件定義および画面設計','翻訳ワークフロー連携モジュール設定','操作マニュアル作成（日本語・英語）')[$r-8]}
            Add-LayoutCell $q $r 3 0 @{v=1}
            Add-LayoutCell $q $r 4 0 @{v=180000}
            Add-LayoutCell $q $r 5 0 @{f="C$r*D$r";v=180000}
            Add-LayoutCell $q $r 6 0 @{t='テスト環境での検証込'}
        }
        Add-LayoutCell $q 12 4 0 @{t='合計（税抜）'}
        Add-LayoutCell $q 12 5 0 @{f='SUM(E8:E10)';v=540000}
        Add-LayoutCell $q 14 1 0 @{t='特記事項：納品後30日以内の軽微な文言修正は無償にて対応いたします。'}
        New-LayoutBook "$sandbox\base.xlsx" @($q,$s)
        Copy-LayoutBook "$sandbox\base.xlsx" $src 'xl/styles.xml' 'ＭＳ Ｐゴシック' 'Calibri'
    }
    # 翻訳応答だけ固定し、原本計測・収め込み・PDF 出力は実際の grid_pdf_fit を通す。
    function Invoke-YakuBatchTranslation($Client,$Items,$Direction,$UnitMode,$Style,$SheetTexts,$Options){
        foreach($i in $Items | Where-Object {$_.sheet -eq '見積書' -and $_.address -in 'B9','D12'}){
            $limit=$Options.Limits[$i.sheet+'|'+(Get-YakuCellKey $i)]
            Assert-Phase ($limit -ge 15) "initial $($i.address) budget $limit"
        }
        $labels=@{B8='Req. & UI Design';B9='Trans. WF Setup';B10='JP/EN Ops Manual';D12='Total excl. tax'
            F9='Includes verification in the test environment'
            A14='Special notes: Minor wording revisions requested within 30 days after delivery will be provided free of charge.'}
        foreach($i in $Items){
            $v=if($i.sheet -eq '見積書' -and $labels.ContainsKey($i.address)){$labels[$i.address]}else{'Item'}
            @{Value=$v;Translated=$v;Item=$null;Failed=$false;Exact=$false;Doubt=$null}
        }
    }
    function Invoke-YakuShortenFit($Client,$Items) {
        $Client.targets=$Items
        @{}
    }
    $state=@{id=[guid]::NewGuid().ToString('N')}
    $body=New-LayoutRequest $src @{layoutMode='grid_pdf_fit'}
    $result=(Invoke-YakuXlsxGridTranslation $state @{Cancel=$false} ([pscustomobject]$body)).json|ConvertFrom-Json
    $report=$result.layoutReport
    Write-Host "Quotation $($result.pdfEngine) $($report.origPages)->$($report.finalPages) scale=$($report.printScalePercent)"
    Assert-Phase ($result.pdfEngine -eq 'excel_com' -and $report.origPages -eq 2 -and $report.finalPages -eq 2) 'quotation grid pages'
    foreach($addr in 'B8','B9','B10','D12'){
        $fit=$state.workbench.layout.items | Where-Object itemId -eq "見積書::cell::$addr"
        Write-Host "$addr $($fit|ConvertTo-Json -Compress)"
        Assert-Phase ($fit.wrap -and $fit.lines -in 2,3 -and $fit.grown -and !$fit.overflow) "$addr wrap"
    }
    # 同じ訳文で行高を固定すると、初回 27 字を 1 行の予算に戻して短縮へ渡す。
    $bench=$state.workbench
    $req=@{direction='ja_to_en';geometry=$bench.geometry;fixedRows=@('見積書');items=@(@{itemId='見積書::cell::B9';text='Trans. WF Setup'})}
    $reqJson=$req|ConvertTo-Json -Depth 8 -Compress
    $parts=[YakuV0.Api]::WriteLayout($src,"$sandbox\dense.xlsx",$reqJson)
    $bench.layout=($parts[0]|ConvertFrom-Json).layout
    $bench.client=@{Cancel=$false}
    $bench.excel=$null
    $one=$bench.layout.items[0]
    $targets=@(Get-YakuOverflowTargets $bench)
    Write-Host "fixed B9 $($one|ConvertTo-Json -Compress)"
    Assert-Phase (!$one.wrap -and $one.overflow -and $one.maxChars -eq $one.charBudget -and $one.maxChars -lt 15 -and $targets.Count -eq 1) 'fixed B9 overflow'
    $null=Invoke-YakuShortenRound $bench $targets
    Assert-Phase ($bench.client.targets[0].MaxChars -eq $one.charBudget) 'single-line max did not reach shortening'
    Write-Host "B9 single-line max=$($one.maxChars)"
    $bytes=[Convert]::FromBase64String($result.pdfData)
    $pdf="$sandbox\grid.pdf"
    [IO.File]::WriteAllBytes($pdf,$bytes)
    $words=[xml]((& pdftotext.exe -f 1 -l 1 -bbox $pdf -) -join '')
    $all=$words.GetElementsByTagName('word')
    $trans,$wf,$setup,$total,$tax=foreach($word in 'Trans.','WF','Setup','Total','tax'){
        $all | Where-Object InnerText -ceq $word | Select-Object -First 1
    }
    Assert-Phase ($trans -and $wf -and $setup -and $total -and $tax -and $trans.yMin -eq $wf.yMin -and [double]$setup.yMin -gt [double]$wf.yMin -and $setup.xMin -eq $trans.xMin) 'PDF text: Trans. WF / Setup and Total / tax'
    Add-Type -AssemblyName System.Drawing
    $png=@(ConvertTo-YakuPdfPng $bytes 200)[0]
    $stream=[IO.MemoryStream]::new($png)
    $bmp=[Drawing.Bitmap]::new($stream)
    try{
        $ratio=$bmp.Width/[double]$words.GetElementsByTagName('page')[0].width
        foreach($w in $trans,$wf,$setup,$total,$tax){
            $x0=[int]([double]$w.xMin*$ratio);$x1=[int]([double]$w.xMax*$ratio)
            $y0=[int]([double]$w.yMin*$ratio);$y1=[int]([double]$w.yMax*$ratio)
            $left=$x1;$right=$x0;$top=$y1;$bottom=$y0
            for($y=$y0;$y -le $y1;$y++){for($x=$x0;$x -le $x1;$x++){
                if($bmp.GetPixel($x,$y).R -ge 160){continue}
                $left=[Math]::Min($left,$x);$right=[Math]::Max($right,$x)
                $top=[Math]::Min($top,$y);$bottom=[Math]::Max($bottom,$y)
            }}
            Write-Host "200dpi $($w.InnerText) ink=$($right-$left+1)x$($bottom-$top+1)"
            Assert-Phase ($right-$left+1 -ge 0.85*($x1-$x0) -and $bottom-$top+1 -ge 0.5*($y1-$y0)) "clipped $($w.InnerText)"
        }
    }finally{$bmp.Dispose();$stream.Dispose()}
}
Invoke-LayoutCase 'ShapeRoom' {
    # 図形の中で文字を置ける広さは、種類・角の丸み・矢印の太さで違う。行の印刷比は、行の高さの既定値を変えたシートでも、標準フォントの本来の行の高さから決める。
    . $layoutModules
    $expected=[ordered]@{'rect'=153.6,67.8;'roundRect'=146.28,60.48;'roundRect adj=40000'=136.03,50.23;'ellipse'=104.39,45.83;'flowChartDecision'=69.6,30.3;'rightArrow adj1=80000 adj2=30000'=135.6,52.8;'downArrow'=69.6,49.05}
    $rows=@{}
    foreach($r in 1..42){$rows[$r]=15}
    $list=@(foreach($kind in $expected.Keys){$top=6*@($expected.Keys).IndexOf($kind);,@($kind,$kind,0,$top,14,($top+5),10,'在庫の削減状況')})
    New-LayoutBook "$sandbox\shapes.xlsx" @(,(New-LayoutSheet '図形' @(,@(1,46,2)) @{rows=$rows;drawing=(New-LayoutShapes $list 'ＭＳ Ｐゴシック')}))
    foreach($case in @('"stdRow":13,"fontRow":12.2633',1),@('"stdRow":9,"fontRow":13',0.9433),@('"stdRow":20',0.9)){
        $items=([YakuV0.Api]::ExtractLayout("$sandbox\shapes.xlsx",('{"cells":false,"direction":"ja_to_en","geometry":{"図形":{'+$case[0]+'}}}'))|ConvertFrom-Json).items
        Assert-Phase (@($items).Count -eq $expected.Count) 'shape items'
        foreach($item in $items){
            if($case[1] -ne 1 -and $item.address -cne 'rect'){continue}
            $room=$expected[$item.address]
            $height=($room[1]+7.2)*$case[1]-7.2
            Assert-Phase ([Math]::Abs($item.effectiveWidthPt*1.03-$room[0]) -lt 0.3 -and [Math]::Abs($item.effectiveHeightPt-$height) -lt 0.3) "$($item.address) $($case[0]) $($item.effectiveWidthPt*1.03) x $($item.effectiveHeightPt), expected $($room[0]) x $height"
        }
    }
}
Invoke-LayoutCase 'EnglishDates' {
    . $layoutModules
    $sheet=New-LayoutSheet '表' @(,@(1,3,26))
    $serial=[int]([datetime]::new(2027,10,1)).ToOADate()
    Add-LayoutCell $sheet 1 1 4 @{v=$serial}
    Add-LayoutCell $sheet 2 1 5 @{v=$serial}
    Add-LayoutCell $sheet 3 1 6 @{v=([datetime]::new(2027,4,12)).ToOADate()}
    New-LayoutBook "$sandbox\base.xlsx" @(,$sheet)
    $styles='xl/styles.xml'
    $codes='<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;m&quot;月&quot;"/><numFmt numFmtId="165" formatCode="[$-411]ggge&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/></numFmts>'
    Copy-LayoutBook "$sandbox\base.xlsx" "$sandbox\a.xlsx" $styles '<fonts count=' ($codes+'<fonts count=')
    Copy-LayoutBook "$sandbox\a.xlsx" "$sandbox\b.xlsx" $styles 'numFmtId="3" fontId="4"' 'numFmtId="164" fontId="4"'
    Copy-LayoutBook "$sandbox\b.xlsx" "$sandbox\c.xlsx" $styles 'numFmtId="0" fontId="5"' 'numFmtId="55" fontId="5"'
    $src="$sandbox\in.xlsx"
    $out="$sandbox\out.xlsx"
    Copy-LayoutBook "$sandbox\c.xlsx" $src $styles 'numFmtId="0" fontId="6"' 'numFmtId="165" fontId="6"'
    $parts=[YakuV0.Api]::WriteLayout($src,$out,'{"direction":"ja_to_en","preview":true,"html":true,"geometry":{"表":{"texts":{"1,1":"2027年10月","2,1":"2027年10月","3,1":"2027年4月12日"}}}}')
    Assert-Phase (([YakuV0.Api]::Verify($src,$out,$true)|ConvertFrom-Json).ok) 'English dates rejected'
    Assert-Phase (!([YakuV0.Api]::Verify($src,$out,$true,'en_to_ja')|ConvertFrom-Json).ok) 'wrong direction accepted'
    $xml=Read-LayoutPart $out 'xl/worksheets/sheet1.xml'
    Assert-Phase ([regex]::Matches($xml,"<v>$serial</v>").Count -eq 2) 'date serial changed'
    foreach($text in $parts[1],$parts[2]){
        Assert-Phase ([regex]::Matches($text,'Oct 2027').Count -eq 2 -and $text.Contains('Apr 12, 2027') -and $text -notmatch '[年月]') 'preview or HTML date'
    }
    $null=[YakuV0.Api]::WriteLayout($src,"$sandbox\ja.xlsx",'{"direction":"en_to_ja"}')
    $null=[YakuV0.Api]::Write($src,"$sandbox\keep.xlsx",'{"direction":"ja_to_en","layoutMode":"preserve"}')
    foreach($name in 'ja','keep'){Assert-Phase ((Read-LayoutPart "$sandbox\$name.xlsx" $styles) -ceq (Read-LayoutPart $src $styles)) 'unexpected localization'}
    Copy-LayoutBook $out "$sandbox\bad.xlsx" $styles '[$-409]mmm yyyy' '0.00%'
    Assert-Phase (!([YakuV0.Api]::Verify($src,"$sandbox\bad.xlsx",$true)|ConvertFrom-Json).ok) 'date replaced by percent'
    $excel=Open-YakuExcel
    Assert-Phase ($null -ne $excel) 'isolated Excel did not start'
    try{$null=Export-YakuExcelPdf $excel $out "$sandbox\dates.pdf" $null}finally{Close-YakuExcel $excel}
    if(Get-Command pdftotext.exe -ErrorAction SilentlyContinue){
        $text=(& pdftotext.exe -enc UTF-8 "$sandbox\dates.pdf" -) -join ' '
        Assert-Phase ([regex]::Matches($text,'Oct\s+2027').Count -eq 2 -and $text -match 'Apr\s+12,\s+2027' -and $text -notmatch '[年月]') 'Excel PDF date'
    }else{
        $text=Read-LayoutPdf ([Convert]::ToBase64String([IO.File]::ReadAllBytes("$sandbox\dates.pdf")))
        Assert-Phase ($text -match 'Oct2027' -and $text -notmatch '[年月]') 'Excel PDF date (OCR)'
    }
}
Invoke-LayoutCase 'VerifyRules' {
    # 書式と 85% 以上の印刷倍率だけを許し、値・数式・結合・小さすぎる倍率は許さない。引数 2 つの検査は、倍率の変更も許さない。
    . $layoutModules
    $sheet=New-LayoutSheet '表' @(,@(1,6,8)) @{rows=@{2=14}}
    Add-LayoutCell $sheet 1 1 5 @{t='月次業績報告書'} 1 3
    Add-LayoutCell $sheet 2 1 3 @{t='海外営業統括部'}
    Add-LayoutCell $sheet 2 2 4 @{v=1234}
    Add-LayoutCell $sheet 2 3 4 @{f='B2*2';v=2468}
    New-LayoutBook "$sandbox\unsorted.xlsx" @(,$sheet)
    # openpyxl と同じ順。縮小でフォントを複製すると color が name の前へ移動する。
    Copy-LayoutBook "$sandbox\unsorted.xlsx" "$sandbox\in.xlsx" 'xl/styles.xml' '<sz val="11"/><name val="ＭＳ Ｐゴシック"/><family val="3"/><charset val="128"/>' '<name val="ＭＳ Ｐゴシック"/><family val="3"/><color rgb="FF123456"/><sz val="11"/><scheme val="minor"/>'
    $request='{"direction":"ja_to_en","items":[{"itemId":"表::cell::A1","text":"Monthly Business Performance Report"},{"itemId":"表::cell::A2","text":"Overseas Sales Management Division"}]}'
    $result=[YakuV0.Api]::WriteLayout("$sandbox\in.xlsx","$sandbox\out.xlsx",$request)[0]|ConvertFrom-Json
    Assert-Phase ($result.ok -and $result.layout.adjustedCells -gt 0) 'nothing adjusted'
    Assert-Phase (([YakuV0.Api]::Verify("$sandbox\in.xlsx","$sandbox\out.xlsx",$true)|ConvertFrom-Json).ok) 'layout change rejected'
    $page='paperSize="9"'
    foreach($change in @($page,"$page scale=`"90`"",$true),@($page,"$page scale=`"60`"",$false),@($page,'paperSize="8"',$false),@('<v>1234</v>','<v>1235</v>',$false),@('<f>B2*2</f>','<f>B2*3</f>',$false),@('A1:C1','A1:D1',$false)){
        [IO.File]::Delete("$sandbox\changed.xlsx")
        Copy-LayoutBook "$sandbox\out.xlsx" "$sandbox\changed.xlsx" 'xl/worksheets/sheet1.xml' $change[0] $change[1]
        $adjusted=[YakuV0.Api]::Verify("$sandbox\in.xlsx","$sandbox\changed.xlsx",$true)|ConvertFrom-Json
        $strict=[YakuV0.Api]::Verify("$sandbox\in.xlsx","$sandbox\changed.xlsx")|ConvertFrom-Json
        Assert-Phase ($adjusted.ok -eq $change[2] -and !$strict.ok) "change $($change[1]) adjusted=$($adjusted.ok) strict=$($strict.ok) $($adjusted.reasons -join ' / ')"
    }
}
Invoke-LayoutCase 'InspectionCopy' {
    # 画像チェックに使うコピーは、本文・数値・数式の値・図形・フッターのどれも、数字が 8 だけになる。
    . $layoutModules
    New-LayoutReport "$sandbox\in.xlsx"
    [YakuV0.Api]::WriteInspectionCopy("$sandbox\in.xlsx","$sandbox\copy.xlsx")
    $strings=@(([xml](Read-LayoutPart "$sandbox\copy.xlsx" 'xl/sharedStrings.xml')).sst.si | ForEach-Object {$_.InnerText})
    $digits=0
    foreach($n in 1,2){
        $sheet=[xml](Read-LayoutPart "$sandbox\copy.xlsx" "xl/worksheets/sheet$n.xml")
        foreach($cell in $sheet.GetElementsByTagName('c')){
            $value=if($cell.GetAttribute('t') -eq 's'){$strings[[int]$cell.v]}else{$cell.InnerText}
            Assert-Phase ($value -notmatch '[0-79０-７９]') "digit left in sheet $n $($cell.r): $value"
            $digits+=[regex]::Matches($value,'8|８').Count
        }
        foreach($formula in $sheet.GetElementsByTagName('f')){Assert-Phase ($formula.InnerText -cnotmatch '[A-Z]') 'formula would be recalculated'}
    }
    Assert-Phase ($digits -gt 300 -and (Read-LayoutPart "$sandbox\in.xlsx" 'xl/worksheets/sheet1.xml').Contains('<v>1001</v>')) "digits $digits"
    Assert-Phase ([regex]::Match((Read-LayoutPart "$sandbox\copy.xlsx" 'xl/drawings/drawing1.xml'),'<a:t>([^<]*)</a:t>').Groups[1].Value -notmatch '[0-79]') 'digit left in a shape'

    # 表示形式の文字・印刷するコメント・ボタンの見出し・グラフの見出しと、その上に描いた図形。
    $types='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $names='xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"'
    $link={param($type,$target) "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$types/$type`" Target=`"$target`"/></Relationships>"}
    $word='<a:p><a:r><a:t>予算 1250</a:t></a:r></a:p>'
    Copy-LayoutBook "$sandbox\in.xlsx" "$sandbox\a.xlsx" 'xl/styles.xml' '<fonts count=' '<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;予算1250&quot;#,##0.00"/></numFmts><fonts count='
    Copy-LayoutBook "$sandbox\a.xlsx" "$sandbox\b.xlsx" 'xl/worksheets/sheet1.xml' '<pageSetup ' '<pageSetup cellComments="asDisplayed" '
    Copy-LayoutBook "$sandbox\b.xlsx" "$sandbox\full.xlsx" 'xl/worksheets/_rels/sheet1.xml.rels' '</Relationships>' "<Relationship Id=`"rId2`" Type=`"$types/vmlDrawing`" Target=`"../drawings/vmlDrawing1.vml`"/></Relationships>"
    $added=[ordered]@{
        'xl/drawings/vmlDrawing1.vml'='<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="b1"><v:textbox style="width:90pt"><div>予算 1250</div></v:textbox></v:shape></xml>'
        'xl/drawings/_rels/drawing1.xml.rels'=& $link chart '../charts/chart1.xml'
        'xl/charts/chart1.xml'="<c:chartSpace $names><c:chart><c:title><c:tx><c:rich>$word</c:rich></c:tx></c:title><c:plotArea><c:v>1250</c:v></c:plotArea></c:chart></c:chartSpace>"
        'xl/charts/_rels/chart1.xml.rels'=& $link chartUserShapes '../drawings/drawing9.xml'
        'xl/drawings/drawing9.xml'="<c:userShapes $names><cdr:relSizeAnchor><cdr:sp><cdr:spPr><a:blipFill/></cdr:spPr><cdr:txBody>$word</cdr:txBody></cdr:sp></cdr:relSizeAnchor><cdr:relSizeAnchor><cdr:pic/></cdr:relSizeAnchor></c:userShapes>"
    }
    $zip=[IO.Compression.ZipFile]::Open("$sandbox\full.xlsx",'Update')
    try{foreach($name in $added.Keys){
        $writer=[IO.StreamWriter]::new($zip.CreateEntry($name).Open())
        try{$writer.Write($added[$name])}finally{$writer.Dispose()}
    }}finally{$zip.Dispose()}
    [YakuV0.Api]::WriteInspectionCopy("$sandbox\full.xlsx","$sandbox\clean.xlsx")
    foreach($name in @($added.Keys)+@('xl/styles.xml','xl/worksheets/sheet1.xml')){
        $text=Read-LayoutPart "$sandbox\clean.xlsx" $name
        Assert-Phase ($text -notmatch '1250|cellComments|blipFill|<cdr:pic') "left in $name"
        if($name -match 'styles|vml|charts/chart|drawing9'){Assert-Phase ($text.Contains('8888')) "not replaced in $name"}
    }

    # Excel で測った表示文字は実数値なので、Edge で作る検査用の画像にも渡さない。
    function Export-YakuEdgePdf($Html,$Pdf,$Folder){$script:layoutHtml=$Html;$false}
    $run=@{client=(New-YakuCopilotClient -Transport mock);folder=$sandbox;ext='.xlsx';output="$sandbox\in.xlsx";engine='edge_html';direction='ja_to_en';visionChecked=$true;visionFailed=$false
        geometry=@{'業績サマリ'=@{cols=@{};rows=@{};texts=@{'8,15'='1,001'};stdRow=13.5}}}
    $null=Invoke-YakuLayoutCheck $run
    $shown=@([regex]::Matches($script:layoutHtml,'<span>([^<]*)</span>') | ForEach-Object {$_.Groups[1].Value})
    Assert-Phase ($run.visionFailed -and $shown.Count -gt 100 -and !@($shown | Where-Object {$_ -match '[0-79０-７９]'}).Count) 'measured text in the inspection page'
}
Invoke-LayoutCase 'PageRemedies' {
    # Excel のページ分けが計算と違ったときの進み方：行の拡張をやめる → 幅を控える → 言い直し → 倍率を 85% まで → 戻らなければ元の倍率で警告。
    . $layoutModules
    $script:layoutTries=[Collections.Generic.List[string]]::new()
    function Write-YakuLayout($Run){
        $script:layoutTries.Add("$(@($Run.fixedRows).Count)/$($Run.tight.Count)/$($Run.rounds)/$($Run.pageScale['表'])")
        $Run.pages=if($Run.pageScale['表'] -and $Run.pageScale['表'] -le $script:layoutFits){1}else{2}
    }
    function Export-YakuLayout($Run){}
    function Invoke-YakuShortenRound($Run,$Targets){$true}
    foreach($case in @(90,1,'0/0/0/ 1/0/0/ 1/1/0/ 1/1/1/ 1/1/2/ 1/1/2/95 1/1/2/90'),@(10,2,'0/0/0/ 1/0/0/ 1/1/0/ 1/1/1/ 1/1/2/ 1/1/2/95 1/1/2/90 1/1/2/85 1/1/2/')){
        $script:layoutTries.Clear()
        $script:layoutFits=$case[0]
        $record=@{id='表::cell::A1';sheet='表';address='A1';value='A long sentence';role='body';source='x';locked=$false;edited=$false;failed=$false;doubt=$null;plain=$false;shortened=$false;flagged=$false}
        $run=@{client=@{Cancel=$false};engine='excel_com';sheets=@{'表'=[pscustomobject]@{fitToPage=$false;scale=100}};layout=[pscustomobject]@{grownSheets=@('表');overflow=@();belowMinimum=0;items=@([pscustomobject]@{itemId='表::cell::A1';overflow=$false;fontSizePt=11;originalFontSizePt=11;charBudget=10})}
            geometry=@{};fixedRows=@();tight=@{};pageScale=@{};grownSheets=@();items=@($record);rounds=0;origPages=1;pages=0;vision=$false;visionFailed=$false;shortenFailed=$false;scaleFailed=$false;truncated=$false;pending=@()}
        Invoke-YakuFitLoop $run
        Assert-Phase (($script:layoutTries -join ' ') -ceq $case[2]) "order $($script:layoutTries -join ' ')"
        Assert-Phase ($run.pages -eq $case[1] -and [bool]@(Get-YakuLayoutWarnings $run | Where-Object {$_ -match '^翻訳後のページ数が原本より増えました'}).Count -eq ($case[1] -eq 2)) 'page warning'
    }
}
Invoke-LayoutCase 'OnePageForm' {
    New-LayoutForm "$sandbox\form.xlsx"
    Invoke-TestHost $layoutHost -TestApp $app -Check {
        . $layoutModules
        # layoutMode を省いた依頼は、これまでどおりの形で返る。
        $plain=Wait-LayoutJob (Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\form.xlsx")) succeeded
        [IO.File]::WriteAllBytes("$sandbox\preserve.xlsx",[Convert]::FromBase64String($plain.data))
        $state=Wait-LayoutJob (Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\form.xlsx" @{layoutMode='grid_pdf_fit'}))
        Assert-LayoutFit $state 1
        Assert-Phase ($state.layoutReport.visionChecked -and [IO.File]::ReadAllText("$sandbox\grid-turns.txt") -match 'vision images=1') 'image check skipped'
        [IO.File]::WriteAllBytes("$sandbox\fit.xlsx",[Convert]::FromBase64String($state.data))
        # 同じ訳でも、体裁を調整しないと 2 ページになる。
        $pages=@(Get-LayoutPages "$sandbox\form.xlsx","$sandbox\preserve.xlsx","$sandbox\fit.xlsx" '申請書')
        Assert-Phase (($pages -join ',') -ceq '1,2,1') "printed pages $($pages -join ',')"
        # 日英どちらの PDF も、画像チェック用の 8 ではなく実際の金額。
        foreach($data in $state.origPdfData,$state.pdfData){
            $text=Read-LayoutPdf $data
            if(!$text){Write-Host 'no text recognition on this PC';continue}
            foreach($amount in $layoutAmounts){Assert-Phase ($text.Contains($amount)) "amount $amount not printed"}
            Assert-Phase (!$text.Contains('8888')) 'inspection digits printed'
        }
        $strings=Read-LayoutPart "$sandbox\fit.xlsx" 'xl/sharedStrings.xml'
        Assert-Phase ($strings -match '1,250 ' -and $strings -match '3\.5%' -and $strings -match '320 oku' -and $strings -notmatch '⟦|⟪') 'numbers in the workbook'
        $sheet=$state.preview.sheets[0]
        Assert-Phase ($sheet.name -ceq '申請書' -and $sheet.colsPt.Count -ge 45 -and @($sheet.cells | Where-Object {$_.addr -ceq 'H5' -and $_.cs -eq 16 -and $_.source -ceq '生産技術部 設備計画グループ' -and $_.text}).Count -eq 1) 'grid preview'

        # 手直しの再反映：訳文・文字の大きさ・行の高さ → 言い直し → 元に戻す。
        $id=$state.workbenchId
        Assert-Phase ($id -cmatch '^[a-f0-9]{32}$') 'workbench id'
        $edited=Wait-LayoutJob (Start-LayoutJob /api/jobs/xlsx-apply @{workbenchId=$id;edits=@(@{itemId='申請書::cell::B27';text='* Tax is excluded.';fontSizePt=8.5},@{itemId='申請書::cell::AE24';rowHeightPt=30},@{itemId='申請書::cell::D16';wrap=$false;shrinkToFit=$true})})
        Assert-Phase ($edited.workbenchId -ceq $id -and $edited.pdfEngine -ceq 'excel_com' -and $edited.layoutReport.finalPages -eq 1 -and $edited.origPdfData -ceq $state.origPdfData -and $edited.pdfData -cne $state.pdfData) 'edited result'
        $cells=@{}
        foreach($cell in $edited.preview.sheets[0].cells){$cells[$cell.addr]=$cell}
        Assert-Phase ($cells.B27.text -ceq '* Tax is excluded.' -and $cells.B27.sizePt -eq 8.5 -and $edited.preview.sheets[0].rowsPt[23] -eq 30 -and $cells.D16.shrinkToFit) 'edits not written'
        $text=Read-LayoutPdf $edited.pdfData
        if($text){Assert-Phase ($text -match 'Tax[il]sexc[lI]uded' -and $text.Contains('7134990')) 'edit not printed'}
        $asked=Wait-LayoutJob (Start-LayoutJob /api/jobs/xlsx-apply @{workbenchId=$id;aiAction=@{itemId='申請書::cell::D18';mode='shorter'}})
        $short=@($asked.preview.sheets[0].cells | Where-Object {$_.addr -ceq 'D18'})[0].text
        Assert-Phase ($short -ceq 'Installation and Commissioning' -and @($asked.preview.sheets[0].cells | Where-Object {$_.addr -ceq 'B27'})[0].text -ceq '* Tax is excluded.') "shorter $short"
        $asked=Wait-LayoutJob (Start-LayoutJob /api/jobs/xlsx-apply @{workbenchId=$id;edits=@(@{itemId='申請書::cell::B27';text=$null;fontSizePt=$null});aiAction=@{itemId='申請書::cell::B9';mode='custom';instruction='3行以内で、145円の条件を先に'}})
        $texts=@{}
        foreach($cell in $asked.preview.sheets[0].cells){$texts[$cell.addr]=$cell.text}
        Assert-Phase ($texts.B27 -clike '`* The amounts above*' -and $texts.B9 -clike 'Revised *' -and $texts.B9.Contains('145')) "restored $($texts.B27) / $($texts.B9)"
        # 依頼の誤りと期限切れ。
        foreach($bad in @(@{workbenchId='0'*32;edits=@()},409,'workbench_expired'),@(@{workbenchId=$id;edits=@(@{itemId='申請書::cell::B27';fontSizePt=500})},400,'invalid_input'),@(@{workbenchId=$id;aiAction=@{itemId='申請書::cell::B27';mode='custom'}},400,'invalid_input')){
            $reply=Send-TestHttp /api/jobs/xlsx-apply POST $bad[0] $headers
            Assert-Phase ($reply.status -eq $bad[1] -and ($reply.body|ConvertFrom-Json).code -ceq $bad[2]) "apply expected $($bad[2]) $($reply.body)"
        }
        $null=Wait-LayoutJob (Start-LayoutJob /api/jobs/xlsx-apply @{workbenchId=$id;edits=@(@{itemId='申請書::cell::ZZ1';text='x'})}) invalid_input
        $null=Wait-LayoutJob (Start-LayoutJob /api/jobs/file @{name='bad.xlsx';data='AAAA';direction='auto';unitMode='oku';layoutMode='grid_pdf_fit'}) invalid_workbook
    }
    # 控えはメモリだけ。原文も金額も、データの置き場所に残らない。
    Assert-Phase (!@(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -Recurse -File).Count) 'temporary file remains'
    foreach($file in Get-ChildItem $env:YAKULINGO_V0_DATA_ROOT -File -Recurse){Assert-Phase ([IO.File]::ReadAllText($file.FullName) -notmatch '設備投資|1234567|Capital Expenditure') "document text stored in $($file.Name)"}
}
Invoke-LayoutCase 'UnlistedForm' {
    # テスト翻訳器の定型文に 1 つも無い文字列だけの 1 ページ帳票。右端の結合しない見出しと表の長文があり、体裁を調整しないと 2 ページになる。
    . $layoutModules
    $title='保養研修施設の利用願兼旅費精算書';$edge='保管用の控え';$heading='研修の狙いと当日の進め方に関する全体説明'
    $body="若手社員の対話力を高めるため、合宿形式の演習を行う。昨年度の参加者は145名で、満足度は92%であった。`n今年度は会場を高原の研修所へ移し、運営費を3,200百万円から2,500百万円へ圧縮する見込みである。"
    $remark='所属課の年間予算から支出する';$foot='※ 各金額は税込で表示している。領収証の原本は後日まとめて提出する。';$stamp='受領印欄'
    $head='所属課','人材開発室 教育推進チーム','起票年月','利用区分','新任管理職向け合宿研修の実施','整理番号','経費の明細'
    $lines=@('会場の借上料と音響機器一式の手配代金',2345678),@('往復の貸切バス運賃と高速道路の通行料金',876500),@('外部講師への謝礼金ならびに宿泊の実費',654300),@('配布冊子の印刷製本と郵送の手数料',123400),@('支払総額',3999878)
    $all=@($title,$edge,$heading,$body,$remark,$foot,$stamp)+$head+@($lines | ForEach-Object {$_[0]})
    foreach($form in $script:YakuTestForms){Assert-Phase (!@($all | Where-Object {$_.Contains($form[0])}).Count) "listed phrase $($form[0])"}
    $rows=@{}
    foreach($r in 1..30){$rows[$r]=18}
    $sheet=New-LayoutSheet '利用願' @(,@(1,46,2)) @{rows=$rows}
    Add-LayoutCell $sheet 1 39 5 @{t=$edge}
    Add-LayoutCell $sheet 2 8 1 @{t=$title} 3 38
    Add-LayoutCell $sheet 5 2 2 @{t=$head[0]} 5 7
    Add-LayoutCell $sheet 5 8 3 @{t=$head[1]} 5 23
    Add-LayoutCell $sheet 5 24 2 @{t=$head[2]} 5 29
    Add-LayoutCell $sheet 5 30 3 @{t='2026年11月4日'} 5 45
    Add-LayoutCell $sheet 6 2 2 @{t=$head[3]} 6 7
    Add-LayoutCell $sheet 6 8 3 @{t=$head[4]} 6 23
    Add-LayoutCell $sheet 6 24 2 @{t=$head[5]} 6 29
    Add-LayoutCell $sheet 6 30 4 @{v=7654321} 6 45
    Add-LayoutCell $sheet 8 2 5 @{t=$heading}
    Add-LayoutCell $sheet 9 2 7 @{t=$body} 14 45
    Add-LayoutCell $sheet 16 2 8 @{t=$head[6]} 25 3
    $r=16
    foreach($line in $lines){
        Add-LayoutCell $sheet $r 4 3 @{t=$line[0]} ($r+1) 22
        Add-LayoutCell $sheet $r 23 4 @{v=$line[1]} ($r+1) 30
        Add-LayoutCell $sheet $r 31 3 @{t=$remark} ($r+1) 45
        $r+=2
    }
    Add-LayoutCell $sheet 27 2 6 @{t=$foot}
    Add-LayoutCell $sheet 28 41 6 @{t=$stamp}
    New-LayoutBook "$sandbox\form.xlsx" @(,$sheet)

    # 体裁を調整しない経路（preserve）。定型文に無いブックは、同じ汎用の置き換え訳を項目ごとに返して作る。
    function Invoke-YakuTranslatorTurn($Client,$Prompt,$RequestId){
        if($Prompt -cmatch '(?m)^PAIRS\r?$'){return 'AUDIT_ALL_OK'}
        @(foreach($row in [regex]::Matches($Prompt,'(?ms)^(\[\[ID:\d+\]\]) \[sheet=[^\r\n]*?\] (.+?)(?=\r?\n\[\[ID:|\r?\n\r?\n(?:OUTPUT FORMAT|出力形式))')){$row.Groups[1].Value+' '+(ConvertTo-YakuTestEnglish $row.Groups[2].Value)}) -join "`n"
    }
    $null=Invoke-YakuXlsxTranslation "$sandbox\form.xlsx" "$sandbox\preserve.xlsx" -Client (New-YakuCopilotClient -Transport mock)
    Invoke-TestHost $layoutHost -TestApp $app -Check {
        . $layoutModules
        $state=Wait-LayoutJob (Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\form.xlsx" @{layoutMode='grid_pdf_fit'}))
        Assert-LayoutFit $state 1
        [IO.File]::WriteAllBytes("$sandbox\fit.xlsx",[Convert]::FromBase64String($state.data))
        $pages=@(Get-LayoutPages "$sandbox\form.xlsx","$sandbox\preserve.xlsx","$sandbox\fit.xlsx" '利用願')
        Write-Host "unlisted form pages original,preserve,fit=$($pages -join ',')"
        Assert-Phase (($pages -join ',') -ceq '1,2,1') "printed pages $($pages -join ',')"
        foreach($data in $state.origPdfData,$state.pdfData){
            $text=Read-LayoutPdf $data
            if(!$text){Write-Host 'no text recognition on this PC';continue}
            foreach($amount in '2345678','876500','654300','123400','3999878','7654321'){Assert-Phase ($text.Contains($amount)) "amount $amount not printed"}
            Assert-Phase (!$text.Contains('8888')) 'inspection digits printed'
        }
        $strings=Read-LayoutPart "$sandbox\fit.xlsx" 'xl/sharedStrings.xml'
        Assert-Phase ($strings -match '145' -and $strings -match '92%' -and $strings -match '3,200|32 oku' -and $strings -match '2,500|25 oku' -and $strings -notmatch '⟦|⟪') 'numbers in the workbook'
        $marked=@($state.preview.sheets[0].cells | Where-Object {$_.PSObject.Properties['shortened'] -and $_.shortened})
        Assert-Phase ($marked.Count -eq $state.layoutReport.shortenedItems) "shortened marks $($marked.Count) of $($state.layoutReport.shortenedItems)"
    }
}
Invoke-LayoutCase 'MultiplePages' {
    New-LayoutReport "$sandbox\report.xlsx"
    Invoke-TestHost $layoutHost -TestApp $app -Check {
        . $layoutModules
        $state=Wait-LayoutJob (Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\report.xlsx" @{layoutMode='grid_pdf_fit';direction='auto';style='business'}))
        Assert-LayoutFit $state 3
        Assert-Phase ($state.direction -ceq 'ja_to_en' -and (@($state.preview.sheets | ForEach-Object name) -join ',') -ceq '業績サマリ,製品別内訳') 'direction or sheets'
        [IO.File]::WriteAllBytes("$sandbox\out.xlsx",[Convert]::FromBase64String($state.data))
        Assert-Phase (([YakuV0.Api]::Verify("$sandbox\report.xlsx","$sandbox\out.xlsx",$true)|ConvertFrom-Json).ok) 'structure changed'
        Assert-Phase ((Get-LayoutPages "$sandbox\out.xlsx" '業績サマリ','製品別内訳') -eq 3) 'reopened page count'
        # 数式・印刷範囲はそのまま。図形は縮めて収め、ヘッダーも訳す。
        $first=Read-LayoutPart "$sandbox\out.xlsx" 'xl/worksheets/sheet1.xml'
        $second=Read-LayoutPart "$sandbox\out.xlsx" 'xl/worksheets/sheet2.xml'
        $shape=[regex]::Match((Read-LayoutPart "$sandbox\out.xlsx" 'xl/drawings/drawing1.xml'),'sz="(\d+)"[^>]*/><a:t>([^<]+)</a:t>')
        Assert-Phase ($first.Contains('<f>O8-Y8</f>') -and $second.Contains('<f>B4-C4</f>') -and (Read-LayoutPart "$sandbox\out.xlsx" 'xl/workbook.xml').Contains('$A$1:$AT$88')) 'formula or print area'
        Assert-Phase ([int]$shape.Groups[1].Value -ge 700 -and [int]$shape.Groups[1].Value -lt 1100 -and $shape.Groups[2].Value -match '^[A-Z][A-Za-z ]+\.$') "shape $($shape.Value)"
        Assert-Phase ($second.Contains('<oddHeader>&amp;CMonthly Business Performance Report</oddHeader>') -and $second -match '<oddFooter>&amp;P / &amp;N [A-Z]') 'header or footer'
    }
}
Invoke-LayoutCase 'PrintedLines' {
    # 訳した文が、最後の行まで印刷される。図形は入りきらない行を丸ごと落とし、セルは書体で行の高さが変わるので、紙面を読んで確かめる。
    . $layoutModules
    $sentence='次回の報告では、在庫の削減状況をあわせて報告すること。'
    $rows=@{}
    foreach($r in 1..24){$rows[$r]=15}
    $kinds='roundRect','ellipse','flowChartInputOutput','flowChartPreparation','cloud','hexagon','rightArrow','downArrow','can'
    $list=@(for($i=0;$i -lt 9;$i++){$left=15*($i%3);$top=5+6*[int][Math]::Floor($i/3);,@($kinds[$i],$kinds[$i],$left,$top,($left+14),($top+5),10,$sentence)})
    $sheet=New-LayoutSheet '図形' @(,@(1,46,2)) @{rows=$rows;area='$A$1:$AR$24';drawing=(New-LayoutShapes $list 'ＭＳ Ｐゴシック')}
    Add-LayoutCell $sheet 1 1 7 @{t=$sentence} 3 18
    New-LayoutBook "$sandbox\base.xlsx" @(,$sheet)
    Copy-LayoutBook "$sandbox\base.xlsx" "$sandbox\shapes.xlsx" 'xl/styles.xml' '<sz val="10"/><name val="ＭＳ Ｐゴシック"/>' '<sz val="11"/><name val="Meiryo UI"/>'
    $state=(Invoke-YakuXlsxGridTranslation @{id=[guid]::NewGuid().ToString('N')} (New-YakuCopilotClient -Transport mock) ([pscustomobject](New-LayoutRequest "$sandbox\shapes.xlsx" @{visionCheck=$false}))).json|ConvertFrom-Json
    $text=Read-LayoutPdf $state.pdfData
    $ends=[regex]::Matches($text,'to[gq9]eth').Count
    Write-Host "adjusted=$($state.layoutReport.adjustedCells) min=$($state.layoutReport.minEffectiveFontPt) sentences printed to the end=$ends"
    Assert-Phase ($state.pdfEngine -ceq 'excel_com' -and $state.layoutReport.finalPages -eq 1 -and !@($state.layoutReport.overflowItems).Count -and !$state.layoutReport.shortenedItems) "layout $($state.layoutReport|ConvertTo-Json -Compress)"
    if($text){Assert-Phase ($ends -eq 10) 'a line is not printed'}else{Write-Host 'no text recognition on this PC'}
}
Invoke-LayoutCase 'ImageCheck' {
    # 画像チェックで指摘された項目だけを言い直す。伏せていない数値は、どの依頼文にも入らない。
    . $layoutModules
    New-LayoutForm "$sandbox\form.xlsx"
    $env:YAKU_GRID_SCENARIO='vision-flag'
    $client=New-YakuCopilotClient -Transport mock
    $job=@{id=[guid]::NewGuid().ToString('N')}
    $state=(Invoke-YakuXlsxGridTranslation $job $client ([pscustomobject](New-LayoutRequest "$sandbox\form.xlsx" @{visionCheck=$true}))).json|ConvertFrom-Json
    $turns=[IO.File]::ReadAllLines("$sandbox\grid-turns.txt")
    Assert-Phase ($state.layoutReport.visionFlagged -eq 2 -and $state.layoutReport.rounds -eq 2 -and $state.layoutReport.finalPages -eq 1) "flagged $($state.layoutReport.visionFlagged) rounds $($state.layoutReport.rounds)"
    Assert-LayoutWarnings $state @()
    Assert-Phase (($turns -join '|') -cmatch '^translate items=\d+\|shorten items=\d+\|vision images=1\|shorten items=2\|vision images=1$') "turns $($turns -join '|')"
    foreach($turn in $client.Turns){
        Assert-Phase ($turn.Prompt -notmatch '1,?250|3\.5|1\.2(?!\d)|320|145|1,?234,?567|4,?567,?890') "raw number in $($turn.Kind)"
        Assert-Phase ($turn.Prompt -notmatch '`|\*\*|(?m)^(?:[-*]|#{1,6}) ') "markup in $($turn.Kind)"
    }
    Assert-Phase (!@(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -Recurse -File).Count) 'inspection image remains'
}
Invoke-LayoutCase 'PartialFailure' {
    # 言い直しも画像チェックも返ってこないときは、できたところまでを注意書きつきで渡す。
    . $layoutModules
    New-LayoutForm "$sandbox\form.xlsx"
    foreach($scenario in 'shorten-timeout','vision-broken'){
        $env:YAKU_GRID_SCENARIO=$scenario
        $state=(Invoke-YakuXlsxGridTranslation @{id=[guid]::NewGuid().ToString('N')} (New-YakuCopilotClient -Transport mock) ([pscustomobject](New-LayoutRequest "$sandbox\form.xlsx" @{visionCheck=$true}))).json|ConvertFrom-Json
        $expected=if($scenario -eq 'vision-broken'){'画像での仕上がりチェックを完了できませんでした'}else{'長い訳文の言い直しを完了できませんでした'}
        Assert-Phase ($state.status -ceq 'completed' -and $state.pdfData -and @($state.layoutReport.warnings | Where-Object {$_.Contains($expected)}).Count -eq 1) "$scenario $($state.layoutReport.warnings -join ' / ')"
        Assert-Phase ($state.layoutReport.visionChecked -eq ($scenario -ne 'vision-broken')) "$scenario checked"
    }
}
Invoke-LayoutCase 'WithoutExcel' {
    # Excel を使えない PC：Edge で PDF を作る。Edge も使えなければ、Excel ファイルだけを渡す。
    . $layoutModules
    New-LayoutReport "$sandbox\report.xlsx"
    foreach($engine in 'edge_html','none'){
        $state=(Invoke-YakuXlsxGridTranslation @{id=[guid]::NewGuid().ToString('N')} (New-YakuCopilotClient -Transport mock) ([pscustomobject](New-LayoutRequest "$sandbox\report.xlsx" @{visionCheck=$false})) -Engine $engine).json|ConvertFrom-Json
        Write-Host "$engine pages=$($state.layoutReport.origPages)->$($state.layoutReport.finalPages) warnings=$($state.layoutReport.warnings -join ' / ')"
        Assert-Phase ($state.pdfEngine -ceq $engine -and $state.data -and [bool]$state.pdfData -eq ($engine -ne 'none') -and [bool]$state.origPdfData -eq ($engine -ne 'none')) "$engine result"
        Assert-Phase (@($state.layoutReport.warnings | Where-Object {$_ -match $(if($engine -eq 'none'){'^PDF を作れませんでした'}else{'近似表示'})}).Count -eq 1 -and $state.preview.sheets.Count -eq 2) "$engine warning"
        if($engine -eq 'edge_html'){
            Assert-Phase ($state.layoutReport.finalPages -eq $state.layoutReport.origPages -and $state.preview.finalPagesPng.Count -eq $state.layoutReport.finalPages) 'Edge pages'
            $text=Read-LayoutPdf $state.pdfData
            if($text){Assert-Phase ($text.Contains('12003') -and $text.Contains('10803')) 'amounts in the Edge PDF'}
        }
    }
}
Invoke-LayoutCase 'EnglishMacroBook' {
    # 英語 → 日本語、方向は自動、文体つき、マクロ有効ブックの種類。
    $sheet=New-LayoutSheet 'Report' @(@(1,1,30),@(2,2,14)) @{rows=@{5=30}}
    Add-LayoutCell $sheet 1 1 1 @{t='Monthly Performance Report'}
    Add-LayoutCell $sheet 3 1 3 @{t='Operating Profit'}
    Add-LayoutCell $sheet 3 2 4 @{v=1234567}
    Add-LayoutCell $sheet 5 1 7 @{t='The next report must not exceed 3 pages.'}
    New-LayoutBook "$sandbox\book.xlsm" @(,$sheet) 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
    Invoke-TestHost $layoutHost -TestApp $app -Check {
        $state=Wait-LayoutJob (Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\book.xlsm" @{layoutMode='grid_pdf_fit';direction='auto';style='technical';visionCheck=$false}))
        Assert-Phase ($state.direction -ceq 'en_to_ja' -and $state.pdfEngine -ceq 'excel_com' -and $state.layoutReport.finalPages -eq 1) "engine $($state.pdfEngine)"
        [IO.File]::WriteAllBytes("$sandbox\out.xlsm",[Convert]::FromBase64String($state.data))
        Assert-Phase ((Read-LayoutPart "$sandbox\out.xlsm" '[Content_Types].xml').Contains('macroEnabled') -and (Read-LayoutPart "$sandbox\out.xlsm" 'xl/sharedStrings.xml') -match '[ぁ-ん一-龠]') 'macro type or Japanese text'
        # PDF を作っている途中の中止。
        $route=Start-LayoutJob /api/jobs/file (New-LayoutRequest "$sandbox\book.xlsm" @{layoutMode='grid_pdf_fit'})
        $clock=[Diagnostics.Stopwatch]::StartNew()
        do{Start-Sleep -Milliseconds 100;$running=(Send-TestHttp $route GET $null $headers).body|ConvertFrom-Json}until($running.PSObject.Properties['step'] -or $clock.Elapsed.TotalSeconds -gt 20)
        Assert-Phase ($running.step -ceq 'render_source') 'progress step'
        $null=Send-TestHttp "$route/cancel" POST @{} $headers
        $null=Wait-LayoutJob $route cancelled
    }
    Assert-Phase (!@(Get-ChildItem "$env:YAKULINGO_V0_DATA_ROOT\tmp" -Recurse -File).Count) 'cancelled work remains'
}
Invoke-LayoutCase 'UserWorkbook' {
    # PDF を作っている間に利用者がブックを開くと、隠れた Excel に入ることがある。未保存の入力ごと、ふつうの Excel として残す。
    . $layoutModules
    $marshal=[Runtime.InteropServices.Marshal]
    New-LayoutForm "$sandbox\user.xlsx"
    New-LayoutForm "$sandbox\own.xlsx"
    $run=@{client=@{Cancel=$false};excel=$null}
    Assert-Phase ($null -ne (Invoke-YakuExcelRender $run "$sandbox\own.xlsx" "$sandbox\own.pdf" $null) -and !$run.excel.guard.Shown()) 'isolated Excel did not start hidden'
    $taken=Get-Process -Id $run.excel.guard.Id
    $null=$taken.Handle
    $pointer=$marshal::GetIUnknownForObject($run.excel.app)
    $user=$marshal::GetUniqueObjectForIUnknown($pointer)
    [void]$marshal::Release($pointer)
    try{
        # 外からブックを開かれた Excel は、窓を出す。画面のじゃまをしないよう、最小化した窓で代える。
        $book=$user.Workbooks.Open("$sandbox\user.xlsx")
        $user.WindowState=-4140
        $user.Visible=$true
        $book.Worksheets.Item(1).Range('B2').Value2='未保存の入力'
        # 次の PDF は、別に起動した Excel で作る。
        Assert-Phase ($null -ne (Invoke-YakuExcelRender $run "$sandbox\own.xlsx" "$sandbox\own.pdf" $null) -and $run.excel.guard.Id -ne $taken.Id) 'still using the taken Excel'
        Assert-Phase (!$taken.WaitForExit(1000) -and $user.Workbooks.Count -eq 1 -and !$book.Saved -and $book.Worksheets.Item(1).Range('B2').Value2 -ceq '未保存の入力') 'the user lost the workbook'
        Assert-Phase ($user.Visible -and $user.UserControl -and $user.DisplayAlerts -and $user.EnableEvents -and $user.MergeInstances -and $user.AutomationSecurity -eq 1) 'settings were not restored'
        # 応答を待ちきれないときの強制終了も、利用者の窓が出ていれば行わない。
        $second=Get-Process -Id $run.excel.guard.Id
        $null=$second.Handle
        $run.excel.app.Visible=$true
        $run.excel.guard.Kill()
        $run.excel.app.Visible=$false
        Assert-Phase (!$second.HasExited) 'killed a visible Excel'
        Exit-YakuExcel $run
        Assert-Phase ($second.WaitForExit(30000)) 'hidden Excel remains'
    }finally{
        # 窓の位置などを Excel の設定に残さないよう、ブックを閉じてからプロセスごと終わらせる。
        Exit-YakuExcel $run
        try{$user.DisplayAlerts=$false;$book.Close($false)}catch{Write-Host 'the workbook is already closed'}
        [void]$marshal::FinalReleaseComObject($user)
        if(!$taken.HasExited){$taken.Kill();[void]$taken.WaitForExit(5000)}
    }
}
Invoke-LayoutCase 'ExcelProcesses' {
    # 起動した Excel は 1 つも残らない。前から開いていた Excel は、使っても止めてもいない。ほかの作業で開け閉めされた Excel は数えない。
    $left=@($layoutOwn | Where-Object {Test-LayoutExcel $_})
    Assert-Phase ($layoutOwn.Count -and !$left.Count) "Excel started=$($layoutOwn.Count) left behind=$($left -join ',')"
    foreach($old in $layoutExcel){Assert-Phase ("$($old.Id) $($old.StartTime.Ticks)" -notin $layoutOwn -and (!$old.HasExited -or !$old.ExitCode)) "Excel $($old.Id) was used or stopped"}
    Write-Host "Excel started=$($layoutOwn.Count) left=0 before=$($layoutExcel.Count) still open=$(@($layoutExcel | Where-Object {!$_.HasExited}).Count)"
}
