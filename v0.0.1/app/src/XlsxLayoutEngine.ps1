# 方眼紙 Excel → 日英 PDF。隔離した Excel で PDF にし、幾何検査・ページ数・画像チェックで収まらない項目だけを最大 2 回言い直す。
. "$PSScriptRoot\WinRtPdfRenderer.ps1"

# ---- 隔離 Excel（PDF を作る間だけ起動する）
function Open-YakuExcel {
    # 開いている Excel には触れない。新しく起動した 1 個を、PID が起動前の一覧に無いと確かめてから使う。
    $before=[int[]]@(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object {$_.Id})
    $app=$null
    $guard=$null
    try{
        $app=New-Object -ComObject Excel.Application
        $guard=[YakuV0.ExcelGuard]::new([YakuV0.ExcelGuard]::PidOf([IntPtr]$app.Hwnd),$before)
        $guard.Arm(60)
        # 利用者が開いたブックを、この Excel へまとめさせない設定（Excel 2013 以降。この 1 個だけに効き、次の起動には残らない）。それでも入ってきたら Close-YakuExcel で渡す。
        try{$app.MergeInstances=$false}catch{Write-Verbose '古い Excel には無い設定です。'}
        $app.DisplayAlerts=$false
        $app.EnableEvents=$false
        $app.AutomationSecurity=3
        $guard.Disarm()
        @{app=$app;guard=$guard;path=''}
    }catch{
        if($guard){Close-YakuExcel @{app=$app;guard=$guard}}
        elseif($app){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
    }
}
function Restore-YakuExcel($App,[string]$Path){
    # 利用者のブックが入った Excel を、ふつうの設定に戻す。利用者の操作中は断られることがあるので、0.5 秒おきに 20 回まで試す。
    for($i=0;$i -lt 20;$i++){
        try{
            foreach($book in @($App.Workbooks)){if($book.FullName -eq $Path){$book.Close($false)}}
            $App.AutomationSecurity=1
            $App.EnableEvents=$true
            $App.DisplayAlerts=$true
            $App.UserControl=$true
            break
        }catch{Start-Sleep -Milliseconds 500}
    }
    try{$App.MergeInstances=$true}catch{Write-Verbose '古い Excel には無い設定です。'}
}
function Clear-YakuExcelReference {
    # 使い終えたブックや範囲への参照を Excel に返す。
    foreach($pass in 1,2){[GC]::Collect();[GC]::WaitForPendingFinalizers()}
}
function Close-YakuExcel($Excel){
    if(!$Excel -or !$Excel.guard){return}
    $app=$Excel.app
    $Excel.app=$null
    $shown=$false
    try{
        $Excel.guard.Arm(20)
        # 終了の前に参照を返す。残したままだと、終わりかけの Excel の返事を待って 20 秒近く止まることがある。
        Clear-YakuExcelReference
        if($app){
            $shown=$Excel.guard.Shown()
            if($shown){
                # 閉じると利用者の作業が消えるので、開いたまま渡す。
                $Excel.guard.Keep()
                Restore-YakuExcel $app $Excel['path']
            }else{try{$app.Quit()}catch{Write-Verbose '応答しない Excel は下で止めます。'}}
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
            $app=$null
        }
        Clear-YakuExcelReference
        if(!$shown -and !$Excel.guard.WaitExit(5000)){$Excel.guard.Kill()}
    }finally{
        $Excel.guard.Dispose()
        $Excel.guard=$null
    }
}
function Exit-YakuExcel($Run){
    # Copilot の返事を待つ間など、次の PDF 化まで間が空くときは残さない。
    Close-YakuExcel $Run['excel']
    $Run.excel=$null
}
function Get-YakuRunExcel($Run){
    # 続けて使うときも、利用者のブックが入っていたら渡して、新しい 1 個を起動する。
    if($Run.excel -and $Run.excel.guard.Shown()){Exit-YakuExcel $Run}
    if(!$Run.excel){$Run.excel=Open-YakuExcel}
    $Run.excel
}

function Read-YakuRowHeights($Sheet,[int]$From,[int]$To,$Into){
    $height=$Sheet.Range("A${From}:A${To}").RowHeight
    if($height -is [double]){
        for($r=$From;$r -le $To;$r++){$Into["$r"]=$height}
    }elseif($From -lt $To){
        $half=[int][Math]::Floor(($From+$To)/2)
        Read-YakuRowHeights $Sheet $From $half $Into
        Read-YakuRowHeights $Sheet ($half+1) $To $Into
    }
}
function Read-YakuPageBreaks($App,[int]$Kind){
    for($i=1;$i -le 500;$i++){
        $value=$App.ExecuteExcel4Macro("INDEX(GET.DOCUMENT($Kind),$i)")
        if($value -isnot [double]){return}
        [int]$value
    }
}
function Read-YakuExcelGeometry($App,$Book,$Plan){
    # 列幅の種類・自動行高・改ページ・実際の印刷倍率・数値の表示文字を測る。
    $all=@{}
    foreach($part in $Plan.sheets){
        $sheet=$Book.Worksheets.Item([string]$part.name)
        [void]$sheet.Activate()
        $geo=@{cols=@{};rows=@{};texts=@{};stdRow=[double]$sheet.StandardHeight}
        foreach($col in $part.cols.PSObject.Properties){$geo.cols[$col.Name]=[double]$sheet.Columns.Item([int]$col.Value).Width}
        $rows=@($part.rows)
        for($i=0;$i -lt $rows.Count;$i=$j){
            for($j=$i+1;$j -lt $rows.Count -and $rows[$j] -eq $rows[$j-1]+1;$j++){}
            Read-YakuRowHeights $sheet $rows[$i] $rows[$j-1] $geo.rows
        }
        foreach($cell in @($part.texts)){
            $at=$cell.Split(',')
            $geo.texts[$cell]=[string]$sheet.Cells.Item([int]$at[0],[int]$at[1]).Text
        }
        try{
            $page=$sheet.PageSetup
            $geo.paper=[int]$page.PaperSize
            $geo.pages=[int]$page.Pages.Count
            $geo.rowBreaks=@(Read-YakuPageBreaks $App 64)
            $geo.colBreaks=@(Read-YakuPageBreaks $App 65)
            $zoom=$page.Zoom
            if($zoom -is [bool] -and $App.ActiveWorkbook.FullName -eq $Book.FullName){
                # ページ数に合わせる設定の実倍率は、合わせ直してから固定倍率へ切り替えると読める。前面のシートに効く命令なので、自分のブックのときだけ使う。
                $wide=if($page.FitToPagesWide -is [bool]){'#N/A'}else{[int]$page.FitToPagesWide}
                $tall=if($page.FitToPagesTall -is [bool]){'#N/A'}else{[int]$page.FitToPagesTall}
                $null=$App.ExecuteExcel4Macro("PAGE.SETUP(,,,,,,,,,,,,{$wide,$tall})")
                $null=$App.ExecuteExcel4Macro('PAGE.SETUP(,,,,,,,,,,,,{#N/A,#N/A})')
                $zoom=$App.ExecuteExcel4Macro('GET.DOCUMENT(62)')
            }
            if($zoom -isnot [bool] -and [double]$zoom -ge 10){$geo.scale=[double]$zoom}
        }catch{Write-Verbose '改ページと倍率は計算値で続けます。'}
        $all[[string]$part.name]=$geo
    }
    # 標準フォント 1 行の本来の高さ。行の高さの既定値や列の書式を変えたシートでは stdRow に出ないので、末尾の空の行の書式を消して測る（保存はしない）。
    # ブックで 1 つの値なので、測れたシートのものを全部に使う。保護されたシートでは測れない。
    foreach($part in $Plan.sheets){
        try{
            $row=$Book.Worksheets.Item([string]$part.name).Rows.Item(1048576)
            [void]$row.ClearFormats()
            [void]$row.AutoFit()
            $height=[double]$row.RowHeight
            if($height -gt 0){foreach($geo in $all.Values){$geo.fontRow=$height};break}
        }catch{Write-Verbose '次のシートで測ります。'}
    }
    $all
}
function Read-YakuSheetPages($Excel,[string]$Path,[string[]]$Names,[hashtable]$Horizontal=$null){
    # 増えたページがどのシートのものかを調べる。
    $none=[Type]::Missing
    $pages=@{}
    $book=$null
    $Excel.path=$Path
    $Excel.guard.Arm(120)
    try{
        $book=$Excel.app.Workbooks.Open($Path,0,$true,$none,$none,$none,$true)
        foreach($name in $Names){
            $sheet=$book.Worksheets.Item($name)
            $pages[$name]=[int]$sheet.PageSetup.Pages.Count
            # 横だけに増えたページは、行高を戻しても減らない。
            if($null -ne $Horizontal -and $pages[$name] -gt 1){
                [void]$sheet.Activate()
                $Horizontal[$name]=(@(Read-YakuPageBreaks $Excel.app 64).Count -eq 0 -and @(Read-YakuPageBreaks $Excel.app 65).Count -gt 0)
            }
        }
    }catch{Write-Verbose 'ページ数を読めないシートは、増えたものとして扱います。'}
    finally{
        if($book){try{$book.Close($false)}catch{Write-Verbose '閉じられないブックは Excel の終了で片付けます。'}}
        $Excel.guard.Disarm()
    }
    $pages
}
function Export-YakuExcelPdf($Excel,[string]$Path,[string]$Pdf,$Plan){
    $none=[Type]::Missing
    $book=$null
    $Excel.path=$Path
    $Excel.guard.Arm(120)
    try{
        $book=$Excel.app.Workbooks.Open($Path,0,$true,$none,$none,$none,$true)
        $book.ExportAsFixedFormat(0,$Pdf)
        if($Plan){Read-YakuExcelGeometry $Excel.app $book $Plan}
    }finally{
        if($book){try{$book.Close($false)}catch{Write-Verbose '閉じられないブックは Excel の終了で片付けます。'}}
        $Excel.guard.Disarm()
    }
}

# ---- Edge（Excel を使えない環境だけ）
function Export-YakuEdgePdf([string]$Html,[string]$Pdf,[string]$Folder){
    $page=Join-Path $Folder 'print.html'
    $child=$null
    try{
        . "$PSScriptRoot\Launcher.ps1"
        $edge=Get-YakuEdge
        [IO.File]::WriteAllText($page,$Html,[Text.UTF8Encoding]::new($false))
        [IO.File]::Delete($Pdf)
        $arguments='--headless --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --no-pdf-header-footer --user-data-dir="{0}\edge" --print-to-pdf="{1}" "{2}"' -f $Folder,$Pdf,([Uri]$page).AbsoluteUri
        $child=Start-Process -FilePath $edge -ArgumentList $arguments -WindowStyle Hidden -PassThru
        if(!$child.WaitForExit(60000)){$child.Kill();[void]$child.WaitForExit(5000);return $false}
        [IO.File]::Exists($Pdf) -and [IO.FileInfo]::new($Pdf).Length -gt 0
    }catch{$false}
    finally{
        if($child){$child.Dispose()}
        [IO.File]::Delete($page)
    }
}

# ---- 作業フォルダー（自分で作った 1 つだけを使い、終わりに消す）
function New-YakuWorkFolder([string]$Kind,[string]$Id){
    if($Id -cnotmatch '\A[a-f0-9]{32}\z'){throw 'invalid_path'}
    $folder=[IO.Path]::GetFullPath((Join-Path (Get-YakuDataDir) "tmp\$Kind\$Id"))
    Assert-YakuPlainPath $folder
    if([IO.Directory]::Exists($folder)){throw 'invalid_path'}
    [IO.Directory]::CreateDirectory($folder).FullName
}
function Remove-YakuWorkFolder([string]$Folder){
    # 印刷に使ったプロセスがファイルを手放すまで、最長 5 秒待つ。残っても次の起動時に消える。
    for($i=0;[IO.Directory]::Exists($Folder);$i++){
        try{
            Assert-YakuPlainPath $Folder
            [IO.Directory]::Delete($Folder,$true)
        }catch{
            if($i -ge 25){Write-Warning '作業用の一時ファイルを消せませんでした。次の起動時に消します。';return}
            Start-Sleep -Milliseconds 200
        }
    }
}

# ---- PDF 化
function Invoke-YakuExcelRender($Run,[string]$Path,[string]$Pdf,$Plan){
    # 戻り値は寸法（Plan を渡したとき）か空の表。Excel が応答しないときは 1 回だけ開き直し、それでもだめなら何も返さない。
    foreach($attempt in 1,2){
        if($Run.client.Cancel){throw 'cancelled'}
        $excel=Get-YakuRunExcel $Run
        if(!$excel){return}
        try{
            [IO.File]::Delete($Pdf)
            $geometry=Export-YakuExcelPdf $excel $Path $Pdf $Plan
            if(!$geometry){$geometry=@{}}
            return $geometry
        }catch{Exit-YakuExcel $Run}
    }
}
function Set-YakuSourcePdf($Run){
    # 原本を実数値のまま PDF にし、同時に Excel の実測寸法を取る。
    $pdf=Join-Path $Run.folder 'source.pdf'
    if($Run.engine -eq 'excel_com'){
        $geometry=Invoke-YakuExcelRender $Run $Run.source $pdf ([YakuV0.Api]::MeasurePlan($Run.source)|ConvertFrom-Json)
        Exit-YakuExcel $Run
        if($null -ne $geometry){
            $Run.geometry=$geometry
            $Run.geometryJson=$geometry|ConvertTo-Json -Depth 5 -Compress
        }else{$Run.engine='edge_html'}
    }
    if($Run.engine -eq 'edge_html'){
        $html=[YakuV0.Api]::PrintSource($Run.source,'{"direction":"'+$Run.direction+'","geometry":'+$Run.geometryJson+'}')
        if(!(Export-YakuEdgePdf $html $pdf $Run.folder)){$Run.engine='none'}
    }
    if($Run.engine -eq 'none'){return}
    $Run.origPdf=[IO.File]::ReadAllBytes($pdf)
    $Run.origPages=Get-YakuPdfPageCount $Run.origPdf
    $Run.origPng=@(foreach($png in ConvertTo-YakuPdfPng $Run.origPdf){[Convert]::ToBase64String($png)})
}
function Write-YakuLayout($Run){
    # 収め込みつきの書込み → 構造検査。
    if($Run.client.Cancel){throw 'cancelled'}
    Set-YakuClientNote $Run.client Step layout
    $loose=@{}
    $items=@(foreach($record in $Run.items){
        $ask=@{itemId=$record.id;text=$record.value}
        foreach($key in $record.ask.Keys){$ask[$key]=$record.ask[$key]}
        if($record.edited -or $record.plain){$loose[$record.id]=$true}
        $ask
    })
    $head=@{direction=$Run.direction;items=$items;fixedRows=@($Run.fixedRows);tight=$Run.tight;pageScale=$Run.pageScale;preview=$true;html=($Run.engine -eq 'edge_html')}|ConvertTo-Json -Depth 5 -Compress
    $parts=[YakuV0.Api]::WriteLayout($Run.source,$Run.output,$head.Substring(0,$head.Length-1)+',"geometry":'+$Run.geometryJson+'}')
    $result=$parts[0]|ConvertFrom-Json
    $verify=[YakuV0.Api]::Verify($Run.source,$Run.output,$true,$Run.direction)|ConvertFrom-Json
    $broken=@($result.results | Where-Object {$_.styleFallback -and !$loose.ContainsKey($_.itemId)})
    if(!$verify.ok -or !$result.ok -or @($result.results).Count -ne $items.Count -or $broken.Count){throw 'workbook_integrity'}
    $Run.layout=$result.layout
    $Run.truncated=[bool]$result.previewTruncated
    $Run.previewJson=$parts[1]
    $Run.html=$parts[2]
}
function Export-YakuLayout($Run){
    # できあがった Excel を PDF にして、ページ数を数える。
    while($Run.engine -ne 'none'){
        Set-YakuClientNote $Run.client Step render
        $pdf=Join-Path $Run.folder 'output.pdf'
        $done=if($Run.engine -eq 'excel_com'){$null -ne (Invoke-YakuExcelRender $Run $Run.output $pdf $null)}else{Export-YakuEdgePdf $Run.html $pdf $Run.folder}
        if($done){
            $Run.pdf=[IO.File]::ReadAllBytes($pdf)
            $Run.pages=Get-YakuPdfPageCount $Run.pdf
            return
        }
        # 途中で使えなくなったら、原本も同じ方法で出し直してページ数を比べる。
        $Run.pdf=$null
        $Run.engine=if($Run.engine -eq 'excel_com'){'edge_html'}else{'none'}
        if($Run.engine -eq 'edge_html'){Set-YakuSourcePdf $Run}
        Write-YakuLayout $Run
    }
}
function Set-YakuPageRemedy($Run,[switch]$Scale){
    # 原本よりページが増えたときの、訳文を変えない対処を 1 段だけ進める。行の拡張をやめる → 隣へ伸ばす幅を控える。Scale は最後の手段で、印刷倍率を 85% まで下げる。
    $names=@($Run.sheets.Keys)
    $horizontal=@{}
    if($Run.geometry.Count -and $Run.engine -eq 'excel_com'){
        $excel=Get-YakuRunExcel $Run
        $pages=if($excel){Read-YakuSheetPages $excel $Run.output $names $horizontal}else{@{}}
        $more=@($names | Where-Object {!$pages.ContainsKey($_) -or !$Run.geometry.ContainsKey($_) -or $pages[$_] -gt [int]$Run.geometry[$_]['pages']})
        if($more.Count){$names=$more}
    }
    $Run.grownSheets=$names
    $rows=@($names | Where-Object {!$horizontal[$_] -and $_ -cin @($Run.layout.grownSheets) -and $_ -cnotin $Run.fixedRows})
    if($rows.Count){
        $Run.fixedRows=@($Run.fixedRows)+$rows
        return $true
    }
    $wide=@($names | Where-Object {!$Run.tight.ContainsKey($_)})
    if($wide.Count){
        foreach($name in $wide){$Run.tight[$name]=0.9}
        return $true
    }
    if(!$Scale -or $Run.scaleFailed){return $false}
    $changed=$false
    foreach($name in $names){
        $page=$Run.sheets[$name]
        if($page.fitToPage){continue}
        $now=if($Run.pageScale.ContainsKey($name)){$Run.pageScale[$name]}else{[double]$page.scale}
        $next=95,90,85 | Where-Object {$_ -lt $now} | Select-Object -First 1
        if($next){
            $Run.pageScale[$name]=$next
            $changed=$true
        }
    }
    $changed
}

# ---- 訳文の言い直し
function Sync-YakuRecord($Record,$Run){
    # 用語集どおりの訳や手直しした訳文を AI へ渡す前に、原文と同じ伏せ字で伏せ直す。
    if(!$Record.item){
        $Record.item=New-YakuMaskedItem -Id 1 -Text $Record.source -Direction $Run.direction -UnitMode $Run.unitMode -Role $Record.role -StyleIds $Record.styleIds
        $Record.map=$Record.item.Map
        $Record.translated=$null
    }
    # 訳文に原文で説明のつかない数があるときも、その数を伏せ直してから送る。
    if($null -eq $Record.translated -or (Get-YakuMaskProblems (Get-YakuGuardText $Record.item.Masked $Record.translated))){
        $joined=Join-YakuMaskedText $Record.value $Record.item.Map $Record.item.NextIndex $Record.item.Masked
        $Record.translated=$joined.Text
        $Record.map=$joined.Map
    }
}
function Invoke-YakuShortenFit($Client,[object[]]$Items,$Direction,[switch]$Batch){
    # Items: @{Masked;Current;Role;StyleIds;MaxChars}（すべて伏せ字のまま）。今の訳文と数値・符号・論理語がそろい、実際に短くなった案だけを @{添字=訳} で返す。
    $accepted=@{}
    for($from=0;$from -lt $Items.Count;$from+=$chunk.Count){
        if($Client.Cancel){throw 'cancelled'}
        $chunk=[Collections.Generic.List[object]]::new()
        $size=0
        for($i=$from;$i -lt $Items.Count -and $chunk.Count -lt 20;$i++){
            $size+=$Items[$i].Masked.Length+$Items[$i].Current.Length
            if($chunk.Count -and $size -gt 2800){break}
            $chunk.Add($Items[$i])
        }
        $id=[guid]::NewGuid().ToString('N')
        $first=$chunk[0]
        $prompt=if(!$Batch -and $chunk.Count -eq 1){New-YakuShortenPrompt $first.Masked $first.Current $first.Role $id $Direction -MaxChars $first.MaxChars}
            else{New-YakuShortenPrompt -Items $chunk.ToArray() -RequestId $id -Direction $Direction}
        if($Direction -eq 'ja_to_en' -and ($chunk.Masked -match '合計|総計|小計')){
            $rule='Keep Total for 合計 or 総計 and Subtotal for 小計 together with any tax qualifier (e.g. Total excl. tax).'
            $prompt=$prompt.Insert($prompt.IndexOf("`n")+1,$rule+"`n")
        }
        Set-YakuClientNote $Client Step shorten
        $values=Read-YakuBatchReply (Invoke-YakuTranslatorTurn $Client $prompt $id) $chunk.Count
        for($i=0;$i -lt $chunk.Count;$i++){
            $candidate=$values[$i+1]
            $item=$chunk[$i]
            if(!$candidate -or $candidate.Length -ge $item.Current.Length){continue}
            $check=Test-YakuTranslationAudit $item.Current $candidate $Direction $item.StyleIds
            if($check.Ok -and $check.Text.Length -lt $item.Current.Length -and $check.Text -notmatch $script:YakuReservedPattern -and
                (Test-YakuShortenPreservesLogic $item.Current $check.Text $item.Masked $Direction).Ok -and
                !@(Get-YakuLogicDropWarnings $item.Masked $check.Text $Direction).Count){$accepted[$from+$i]=$check.Text}
        }
    }
    $accepted
}
function Invoke-YakuShortenRound($Run,[object[]]$Targets){
    # 同じ原文・同じ訳は 1 回だけ言い直し、いちばん狭い枠に合わせる。1 件でも短くなれば $true。
    $groups=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $list=[Collections.Generic.List[object]]::new()
    foreach($target in $Targets){
        $record=$target.record
        Sync-YakuRecord $record $Run
        $key=$record.role,$record.source,$record.value -join "`0"
        if(!$groups.ContainsKey($key)){
            $groups[$key]=@{records=[Collections.Generic.List[object]]::new();max=$target.maxChars}
            $list.Add($groups[$key])
        }
        $groups[$key].records.Add($record)
        $groups[$key].max=[Math]::Min($groups[$key].max,$target.maxChars)
    }
    $items=@(foreach($group in $list){
        $record=$group.records[0]
        @{Masked=$record.item.Masked;Current=$record.translated;Role=$record.role;StyleIds=$record.styleIds;MaxChars=(Get-YakuMaskedLength $group.max $record.translated $record.map)}
    })
    Exit-YakuExcel $Run
    try{$short=Invoke-YakuShortenFit $Run.client $items $Run.direction -Batch}
    catch{
        if(Test-YakuStopFailure $_){throw}
        $Run.shortenFailed=$true
        return $false
    }
    foreach($index in $short.Keys){
        $map=$list[$index].records[0].map
        foreach($record in $list[$index].records){
            $record.translated=$short[$index]
            $record.map=$map
            $record.value=Complete-YakuTranslatedText $short[$index] $map $Run.direction
            $record.shortened=$true
        }
    }
    $short.Count -gt 0
}
function Get-YakuOverflowTargets($Run){
    # 幾何検査で収まらなかった項目。利用者の用語と手直しは変えない。
    $records=@{}
    foreach($record in $Run.items){$records[$record.id]=$record}
    $found=@(foreach($over in @($Run.layout.overflow)){
        $record=$records[$over.itemId]
        if(!$record.locked -and !$record.edited){@{record=$record;maxChars=[int]$over.maxChars}}
    })
    if(!$found.Count){return}
    # どうせ 1 回依頼するので、収まってはいても元の 7 割より小さくなった項目を一緒に短くし、周りと文字の大きさをそろえる。
    # 同じ文言は 1 種類と数え、依頼が長くならないよう 40 種類までにする。
    $found
    $kinds=@{}
    foreach($item in $Run.layout.items){
        $record=$records[$item.itemId]
        if($item.overflow -or $item.fontSizePt -ge 0.7*$item.originalFontSizePt -or $record.locked -or $record.edited){continue}
        $kinds[$record.role+'|'+$record.source]=$true
        if($kinds.Count -gt 40){return}
        @{record=$record;maxChars=[int]$item.charBudget}
    }
}
function Get-YakuFullTargets($Run){
    # ページが増えたシートで枠をほぼ使い切っている項目を、長い順に 30 件まで。今の 8 割の長さを目指す。
    $records=@{}
    foreach($record in $Run.items){$records[$record.id]=$record}
    $full=@($Run.layout.items | Where-Object {$records[$_.itemId].sheet -cin $Run.grownSheets -and $records[$_.itemId].value.Length -ge 0.8*$_.charBudget} |
        Sort-Object {$records[$_.itemId].value.Length} -Descending | Select-Object -First 30)
    foreach($item in $full){
        $record=$records[$item.itemId]
        if(!$record.locked -and !$record.edited){@{record=$record;maxChars=[Math]::Max(3,[int]($record.value.Length*0.8))}}
    }
}

# ---- 画像チェック
function Get-YakuCheckItems($Run){
    # 数字は画像側で 8、一覧側で # にする。体裁を変えた項目を優先して 200 件まで。
    $state=@{}
    foreach($item in $Run.layout.items){$state[$item.itemId]=$item}
    $order=0
    $ranked=@(foreach($record in $Run.items){
        $order++
        if(!$state.ContainsKey($record.id) -or !$record.value.Trim()){continue}
        $rank=if($state[$record.id].overflow){0}elseif($state[$record.id].adjusted){1}else{2}
        [pscustomobject]@{Rank=$rank;Order=$order;Record=$record}
    })
    foreach($entry in $ranked | Sort-Object Rank,Order | Select-Object -First 200 | Sort-Object Order){
        $record=$entry.Record
        $text=[regex]::Replace([regex]::Replace($record.value,'⟪/?s\d+⟫',''),$script:YakuReservedPattern,'_')
        $text=([regex]::Replace($text,'[0-9０-９]','#') -replace '\s+',' ').Trim()
        if($text.Length -gt 40){$text=$text.Substring(0,40)+'…'}
        @{Record=$record;Text=$text;CtxSheet=(ConvertTo-YakuSafeContext $record.sheet);Addr=(ConvertTo-YakuSafeAddress $record.address)}
    }
}
function Read-YakuLayoutCheck([string]$Reply,[int]$Count){
    $found=[regex]::Matches($Reply,'\[\[OVERFLOW:(\d{1,4})\]\]')
    if(!$found.Count){
        if($Reply -cnotmatch '\[\[LAYOUT_OK\]\]'){throw 'invalid_layout_check'}
        return
    }
    foreach($n in @($found | ForEach-Object {[int]$_.Groups[1].Value} | Sort-Object -Unique)){if($n -in 1..$Count){$n}}
}
function Get-YakuBareGeometry($Run){
    # 寸法だけの写し。数値セルの表示文字（texts）は実数値なので、外へ渡す画像には使わない。
    $bare=@{}
    foreach($name in $Run.geometry.Keys){
        $bare[$name]=$Run.geometry[$name].Clone()
        $bare[$name].Remove('texts')
    }
    $bare|ConvertTo-Json -Depth 5 -Compress
}
function Invoke-YakuLayoutCheck($Run){
    # 実数値を 8 に置き換えたコピーだけを画像にして Copilot に見せ、切れ・重なりのある項目を返す。画像はその場で消す。
    Set-YakuClientNote $Run.client Step vision
    $copy=Join-Path $Run.folder ('check'+$Run.ext)
    $pdf=Join-Path $Run.folder 'check.pdf'
    $files=[Collections.Generic.List[string]]::new()
    try{
        [YakuV0.Api]::WriteInspectionCopy($Run.output,$copy)
        $done=if($Run.engine -eq 'excel_com'){$null -ne (Invoke-YakuExcelRender $Run $copy $pdf $null)}
            else{Export-YakuEdgePdf ([YakuV0.Api]::PrintSource($copy,'{"direction":"'+$Run.direction+'","geometry":'+(Get-YakuBareGeometry $Run)+'}')) $pdf $Run.folder}
        Exit-YakuExcel $Run
        if(!$done){throw 'invalid_layout_check'}
        foreach($png in ConvertTo-YakuPdfPng ([IO.File]::ReadAllBytes($pdf)) 150 20){
            $path=Join-Path $Run.folder ('check-{0:D2}.png' -f ($files.Count+1))
            $files.Add($path)
            [IO.File]::WriteAllBytes($path,$png)
        }
        $list=@(Get-YakuCheckItems $Run)
        if(!$list.Count){return}
        if($Run.client.Cancel){throw 'cancelled'}
        $id=[guid]::NewGuid().ToString('N')
        $reply=Invoke-YakuTranslatorTurn $Run.client (New-YakuLayoutCheckPrompt $list $id) $id -Attachments $files.ToArray()
        $found=@(Read-YakuLayoutCheck $reply $list.Count)
        $Run.visionChecked=$true
        $Run.visionFailed=$false
        foreach($n in $found){$list[$n-1].Record}
    }catch{
        if(Test-YakuStopFailure $_){throw}
        $Run.visionChecked=$false
        $Run.visionFailed=$true
    }finally{
        foreach($path in @($copy,$pdf)+$files.ToArray()){[IO.File]::Delete($path)}
    }
}

# ---- 収め込み → 幾何検査・ページ数 → 短縮 → 画像チェック
function Invoke-YakuFitLoop($Run){
    # 枠に収まらない訳の言い直し（ほかの理由と合わせて最大 2 回）→ 行の拡張や隣へのはみ出しを控える → それでもページが増えるときだけ印刷倍率、の順に試す。
    $checks=0
    while($true){
        Write-YakuLayout $Run
        $targets=@(Get-YakuOverflowTargets $Run)
        if($targets.Count -and $Run.rounds -lt 2){
            $Run.rounds++
            if(Invoke-YakuShortenRound $Run $targets){continue}
        }
        # 枠に収まるかは寸法だけで決まるので、言い直しが済んでから PDF にする。
        Export-YakuLayout $Run
        if($Run.engine -ne 'none' -and $Run.pages -gt $Run.origPages){
            if(Set-YakuPageRemedy $Run){continue}
            if($Run.rounds -lt 2){
                $Run.rounds++
                if(Invoke-YakuShortenRound $Run @(Get-YakuFullTargets $Run)){continue}
            }
            if(Set-YakuPageRemedy $Run -Scale){continue}
            if($Run.pageScale.Count){
                # 倍率を下げてもページ数が戻らないときは、読みやすさを優先して元の倍率で出す。
                $Run.scaleFailed=$true
                $Run.pageScale=@{}
                continue
            }
        }
        if(!$Run.vision -or $Run.engine -eq 'none' -or $checks -ge 3){return}
        $checks++
        $flagged=@(Invoke-YakuLayoutCheck $Run)
        $Run.pending=$flagged
        foreach($record in $flagged){$record.flagged=$true}
        if(!$flagged.Count -or $Run.rounds -ge 2){return}
        # 指摘された項目は、枠の見積もりに 15% の余裕を持たせたうえで、今の 8 割の長さに言い直す。
        $Run.rounds++
        foreach($record in $flagged){$record.ask['tight']=0.85}
        $open=@(foreach($record in $flagged){if(!$record.locked -and !$record.edited){@{record=$record;maxChars=[Math]::Max(3,[int]($record.value.Length*0.8))}}})
        if($open.Count){$null=Invoke-YakuShortenRound $Run $open}
    }
}

# ---- 結果
function Format-YakuPlaces([object[]]$Records){
    $names=@($Records | Select-Object -First 5 | ForEach-Object {$_.sheet+' '+$_.address})
    ($names -join '、')+$(if($Records.Count -gt 5){' ほか'}else{''})
}
function Get-YakuLayoutWarnings($Run){
    $records=@{}
    foreach($record in $Run.items){$records[$record.id]=$record}
    $layout=$Run.layout
    if($Run.engine -eq 'none'){'PDF を作れませんでした。翻訳した Excel ファイルは保存できます。'}
    if($Run.engine -eq 'edge_html'){'この PC の Excel を使えないため、PDF は近似表示です。実際の印刷と少し異なることがあります。'}
    $heavy=@($Run.items | Where-Object {$_['heavyShortened']} | ForEach-Object {$_.sheet+'!'+$_.address})
    if($heavy.Count){"大幅な短縮（意味の省略がないか確認）: "+($heavy -join '、')}
    $failed=@($Run.items | Where-Object {$_.failed -and !$_.edited})
    if($failed.Count){"訳せなかった項目が $($failed.Count) 件あり、原文のまま残しています（$(Format-YakuPlaces $failed)）。"}
    $doubt=@($Run.items | Where-Object {$_.doubt -and !$_.edited})
    if($doubt.Count){"訳の抜けや条件の違いが疑われる箇所が $($doubt.Count) 件あります。原文と見比べてください（$(Format-YakuPlaces $doubt)）。"}
    if($Run.engine -ne 'none' -and $Run.pages -gt $Run.origPages){"翻訳後のページ数が原本より増えました（原本 $($Run.origPages) ページ、翻訳後 $($Run.pages) ページ）。"}
    $over=@($layout.overflow | ForEach-Object {$records[$_.itemId]})
    if($over.Count){"文字を小さくしても枠に収まらない箇所が $($over.Count) 件あります。訳文を短くするか、行の高さを広げてください（$(Format-YakuPlaces $over)）。"}
    if($layout.belowMinimum){"原本の文字サイズ、印刷倍率、または指定した文字サイズにより、紙面で 6.5pt を下回る文字が $($layout.belowMinimum) 件あります。"}
    $pending=@($Run.pending)
    if($pending.Count){"画像チェックで、文字の収まりを目で確かめてほしい箇所が $($pending.Count) 件あります（$(Format-YakuPlaces $pending)）。"}
    if($Run.visionFailed){'画像での仕上がりチェックを完了できませんでした。PDF の文字切れを目で確かめてください。'}
    if($Run.shortenFailed){'長い訳文の言い直しを完了できませんでした。収まらない箇所は編集画面で直せます。'}
    $plain=@($Run.items | Where-Object {$_.plain -and !$_.edited})
    if($plain.Count){"文字ごとの色や太字が多く、書式を 1 種類にまとめた箇所が $($plain.Count) 件あります（$(Format-YakuPlaces $plain)）。"}
    if($Run.truncated){'シートが大きいため、編集画面には一部だけを表示しています。保存するファイルにはすべて入っています。'}
    if($Run.engine -ne 'none' -and [Math]::Max($Run.pages,$Run.origPages) -gt 30){'プレビュー画像は先頭の 30 ページまでです。PDF にはすべてのページが入っています。'}
}
function Get-YakuLayoutTextWidth([string]$Text){
    Get-YakuVisualWidth ($Text -replace '⟪/?s\d+⟫','')
}
function Complete-YakuLayout($Run){
    # 大きな base64 を ConvertTo-Json に通さず、できあがった JSON をそのまま返す。
    Exit-YakuExcel $Run
    $final=@(if($Run.pdf){foreach($png in ConvertTo-YakuPdfPng $Run.pdf){[Convert]::ToBase64String($png)}})
    $layout=$Run.layout
    foreach($record in $Run.items){
        $record.heavyShortened=!$record.failed -and (Test-YakuHeavyShortening $Run.direction (Get-YakuLayoutTextWidth $record.source) (Get-YakuLayoutTextWidth $record.value) $record.initialWidth)
    }
    $report=@{
        origPages=$Run.origPages;finalPages=$(if($Run.pdf){$Run.pages}else{0});totalItems=$Run.items.Count;adjustedCells=[int]$layout.adjustedCells
        shortenedItems=@($Run.items | Where-Object {$_.shortened -or $_.heavyShortened}).Count;visionChecked=[bool]$Run.visionChecked
        visionFlagged=@($Run.items | Where-Object {$_.flagged}).Count;rounds=$Run.rounds;printScalePercent=$layout.printScalePercent
        minEffectiveFontPt=$layout.minEffectiveFontPt;warnings=@(Get-YakuLayoutWarnings $Run)
        overflowItems=@($layout.overflow | ForEach-Object {$_.itemId});untranslatedItems=@($Run.items | Where-Object {$_.failed -and !$_.edited} | ForEach-Object {$_.id})
    }|ConvertTo-Json -Depth 4 -Compress
    $json=[Text.StringBuilder]::new()
    [void]$json.Append('{"status":"completed","direction":"').Append($Run.direction).Append('","pdfEngine":"').Append($Run.engine).Append('","workbenchId":"').Append($Run.id).Append('","data":"')
    [void]$json.Append([Convert]::ToBase64String([IO.File]::ReadAllBytes($Run.output))).Append('"')
    foreach($key in 'origPdf','pdf'){
        [void]$json.Append(',"').Append($key).Append('Data":')
        if($Run[$key]){[void]$json.Append('"').Append([Convert]::ToBase64String($Run[$key])).Append('"')}else{[void]$json.Append('null')}
    }
    [void]$json.Append(',"layoutReport":').Append($report).Append(',"preview":{"origPagesPng":[')
    if($Run.origPng.Count){[void]$json.Append('"').Append($Run.origPng -join '","').Append('"')}
    [void]$json.Append('],"finalPagesPng":[')
    if($final.Count){[void]$json.Append('"').Append($final -join '","').Append('"')}
    # 短縮した訳の枠には印を付け、「短縮訳」のバッジから直接たどれるようにする。
    $sheets=$Run.previewJson
    foreach($record in $Run.items){
        if(!$record.shortened -and !$record.heavyShortened){continue}
        $key='"itemId":'+($record.id|ConvertTo-Json)
        $flags=if($record.heavyShortened){',"shortened":true,"heavyShortened":true'}else{',"shortened":true'}
        $sheets=$sheets.Replace($key,$key+$flags)
    }
    [void]$json.Append('],"sheets":').Append($sheets).Append('}}')
    $json.ToString()
}
function Save-YakuWorkbench($State,$Run){
    # 編集画面からの再反映に使う控え。メモリだけに置き、ディスクには残さない。
    $bench=$Run.Clone()
    foreach($key in 'client','folder','excel','source','output','previewJson','html','pdf'){$bench.Remove($key)}
    $State.workbench=$bench
}
function Invoke-YakuXlsxGridTranslation($State,$Client,$Body,[ValidateSet('excel_com','edge_html','none')][string]$Engine='excel_com'){
    Initialize-YakuOpenXml
    $ext=[IO.Path]::GetExtension($Body.name).ToLowerInvariant()
    $run=@{id=$State.id;client=$Client;folder=(New-YakuWorkFolder xlsx $State.id);ext=$ext;name=[string]$Body.name;excel=$null;engine=$Engine;unitMode=$Body.unitMode
        geometry=@{};geometryJson='{}';origPdf=$null;origPages=0;origPng=@();pdf=$null;pages=0;fixedRows=@();tight=@{};pageScale=@{};grownSheets=@();rounds=0;pending=@()
        vision=[bool]($Body.PSObject.Properties['visionCheck'] -and $Body.visionCheck);visionChecked=$false;visionFailed=$false;shortenFailed=$false;scaleFailed=$false;truncated=$false}
    $run.source=Join-Path $run.folder "source$ext"
    $run.output=Join-Path $run.folder "output$ext"
    try{
        [IO.File]::WriteAllBytes($run.source,[Convert]::FromBase64String($Body.data))
        $run.bytes=[IO.File]::ReadAllBytes($run.source)
        try{$found=[YakuV0.Api]::Inspect($run.source)|ConvertFrom-Json}catch{throw 'invalid_workbook'}
        $run.direction=if($Body.direction -eq 'auto'){$found.detectedDirection}else{$Body.direction}
        Set-YakuClientNote $Client Step render_source
        Set-YakuSourcePdf $run
        $book=[YakuV0.Api]::ExtractLayout($run.source,'{"cells":false,"direction":"'+$run.direction+'","geometry":'+$run.geometryJson+'}')|ConvertFrom-Json
        $run.sheets=@{}
        foreach($sheet in $book.sheets){$run.sheets[[string]$sheet.name]=$sheet.pageSetup}
        # 有効視覚枠から求めた文字数の目安を、同じ文言のうち最も狭い枠に合わせて翻訳の依頼に添える。
        $limits=@{}
        foreach($item in $book.items){
            if(!$item.PSObject.Properties['charBudget']){continue}
            $key=$item.sheet+'|'+(Get-YakuCellKey $item)
            if(!$limits.ContainsKey($key) -or $item.charBudget -lt $limits[$key]){$limits[$key]=[int]$item.charBudget}
        }
        $rule=if($Body.PSObject.Properties['style']){Get-YakuFileStyleRule $Body.style $run.direction}else{''}
        $entries=@(if($book.items.Count){Invoke-YakuBatchTranslation $Client $book.items $run.direction $run.unitMode full $book.sheetTexts @{Limits=$limits;Rule=$rule;Soft=$true;Entries=$true}})
        if($entries.Count -and !@($entries | Where-Object {!$_['Failed']}).Count){throw 'translation_audit'}
        $run.items=@(for($i=0;$i -lt $entries.Count;$i++){
            $item=$book.items[$i]
            $entry=$entries[$i]
            $exact=[bool]$entry['Exact']
            @{id=$item.itemId;sheet=$item.sheet;address=$item.address;role=$item.role;source=$item.text;styleIds=@($item.styleIds);item=$entry['Item']
                map=$(if($entry['Item']){$entry.Item.Map});translated=$entry['Translated'];initialWidth=(Get-YakuLayoutTextWidth $entry.Value);value=$entry.Value;auto=$entry.Value;ask=@{};edited=$false;shortened=$false;flagged=$false
                failed=[bool]$entry['Failed'];doubt=$entry['Doubt'];plain=[bool]$item.presetFallback;locked=[bool]($entry['Failed'] -or ($exact -and (Test-YakuUserTerm $item.text $run.direction)))}
        })
        Invoke-YakuFitLoop $run
        if($Client.Cancel){throw 'cancelled'}
        $json=Complete-YakuLayout $run
        Save-YakuWorkbench $State $run
        @{status='completed';json=$json}
    }finally{
        Close-YakuExcel $run.excel
        Remove-YakuWorkFolder $run.folder
    }
}

# ---- 編集画面からの再反映
function Invoke-YakuCellRewrite($Run,$Record,$Action){
    Sync-YakuRecord $Record $Run
    $state=$Run.layout.items | Where-Object {$_.itemId -ceq $Record.id} | Select-Object -First 1
    if($Action.mode -ceq 'shorter'){
        $max=if($state -and $state.overflow){[int]$state.maxChars}else{[Math]::Max(3,[int]($Record.value.Length*0.8))}
        $short=Invoke-YakuShortenFit $Run.client @(@{Masked=$Record.item.Masked;Current=$Record.translated;Role=$Record.role;StyleIds=@();MaxChars=(Get-YakuMaskedLength $max $Record.translated $Record.map)}) $Run.direction
        if(!$short.ContainsKey(0)){throw 'shorten_logic'}
        $Record.shortened=$true
        $text=$short[0]
    }else{
        $instruction='今の訳文とは違う言い回しで、同じ意味の訳文を一つ書いてください。'
        $map=$Record.map
        if($Action.mode -ceq 'custom'){
            $joined=Join-YakuMaskedText (ConvertTo-YakuCountWords $Action.instruction.Trim()) $Record.map ($Record.item.NextIndex+200) $Record.item.Masked
            $instruction=$joined.Text
            $map=$joined.Map
        }
        $max=if($state -and $state.charBudget){Get-YakuMaskedLength ([int]$state.charBudget) $Record.item.Masked $Record.item.Map}else{0}
        $id=[guid]::NewGuid().ToString('N')
        $prompt=New-YakuRewritePrompt @{Masked=$Record.item.Masked;Current=$Record.translated;Role=$Record.role} $instruction $Run.direction $id $max
        Set-YakuClientNote $Run.client Step rewrite
        $check=Test-YakuTranslationAudit $Record.item.Masked (Read-YakuTranslation (Invoke-YakuTranslatorTurn $Run.client $prompt $id)) $Run.direction -SkipStyleCheck
        if(!$check.Ok -or $check.Text -match $script:YakuReservedPattern){throw 'translation_audit'}
        $text=$check.Text
        $Record.map=$map
    }
    $Record.translated=$text
    $Record.value=Complete-YakuTranslatedText $text $Record.map $Run.direction
    # 部分書式の目印が保てないときは、セル全体を基本の書式で書く。
    if($Record.styleIds.Count -and !(Test-YakuStyleTags $text $Record.styleIds)){
        $Record.value=[regex]::Replace($Record.value,'⟪/?s\d+⟫','')
        $Record.plain=$true
    }
    $Record.failed=$false
    $Record.doubt=$null
}
function Invoke-YakuXlsxApply($State,$Client,$Body){
    # Body: @{bench;edits;aiAction}。控えは写しに対して直し、最後まで成功したときだけ差し替える。
    Initialize-YakuOpenXml
    $run=$Body.bench.Clone()
    $run.items=@(foreach($record in $Body.bench.items){$copy=$record.Clone();$copy.ask=$record.ask.Clone();$copy})
    $run.client=$Client
    $run.excel=$null
    $run.pdf=$null
    $run.folder=New-YakuWorkFolder xlsx $State.id
    $run.source=Join-Path $run.folder ('source'+$run.ext)
    $run.output=Join-Path $run.folder ('output'+$run.ext)
    try{
        [IO.File]::WriteAllBytes($run.source,$run.bytes)
        $records=@{}
        foreach($record in $run.items){$records[$record.id]=$record}
        foreach($edit in @($Body.edits)){
            if(!$edit){continue}
            $record=$records[$edit.itemId]
            if(!$record){throw 'invalid_input'}
            foreach($field in $edit.PSObject.Properties){
                if($field.Name -ceq 'itemId'){continue}
                if($field.Name -ceq 'text'){
                    # 訳文を null にすると、手直しする前の訳へ戻す。
                    if(!$record.edited){$record.auto=$record.value}
                    $record.edited=$null -ne $field.Value
                    $record.value=if($record.edited){$field.Value.Replace("`r`n","`n").Replace("`r","`n")}else{$record.auto}
                    $record.translated=$null
                }elseif($null -eq $field.Value){$record.ask.Remove($field.Name)}
                else{$record.ask[$field.Name]=$field.Value}
            }
        }
        if($Body.aiAction){
            $record=$records[$Body.aiAction.itemId]
            if(!$record){throw 'invalid_input'}
            Invoke-YakuCellRewrite $run $record $Body.aiAction
        }
        $run.pending=@()
        $run.visionChecked=$false
        $run.visionFailed=$false
        $run.shortenFailed=$false
        Write-YakuLayout $run
        Export-YakuLayout $run
        if($Client.Cancel){throw 'cancelled'}
        $json=Complete-YakuLayout $run
        Save-YakuWorkbench $State $run
        @{status='completed';json=$json}
    }finally{
        Close-YakuExcel $run.excel
        Remove-YakuWorkFolder $run.folder
    }
}
