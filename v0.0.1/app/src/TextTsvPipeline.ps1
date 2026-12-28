function Test-YakuPassthroughCell {
    # 空白・純粋数値・％・会計括弧・通貨・日付・四半期コード・記号だけのセルは素通し（1 文字も変えない）。
    param([AllowNull()][string]$Text, [string]$Direction = 'ja_to_en')
    $t = ([string]$Text).Trim()
    if ($t -eq '') { return $true }
    $n = ConvertTo-YakuMaskNormalizedText $t
    if ($n -match '^[\-\+−▲△]?[\(]?[\-\+]?[¥$€£]?\s?\d[\d,]*(\.\d+)?\s?[%]?[\)]?$') { return $true }
    if ($n -match '^\d{2,4}[/\-\.]\d{1,2}([/\-\.]\d{1,2})?$') { return $true }
    if ($n -match '^(FY\s?\d{2,4}(/\d{1,2})?)?\s?(\d[QH]|Q\d|[12]H)?$') { return $true }
    if ($n -match '^[\-–—―ー…・\*\.\s/]+$') { return $true }
    if ($Direction -eq 'ja_to_en' -and -not (Test-YakuHasJapanese $t)) { return $true }
    if ($Direction -eq 'en_to_ja' -and -not ($t -match '[A-Za-z]{2,}')) { return $true }
    return $false
}

function Get-YakuTextRole {
    param([string]$Text, [string]$Register = 'auto')
    if ($Register -eq 'table') { return 'table_label' }
    if ($Register -eq 'body') { return 'body' }
    $t = ([string]$Text).Trim()
    if ($t.Contains("`n") -or $t -match '[。．.!?！？]$' -or $t.Length -ge 30) { return 'body' }
    return 'table_label'
}

function ConvertTo-YakuSafeAddress([string]$Addr){
    if($Addr -match '^(?:[A-Z]{1,3}\d{1,7}|R\d+C\d+)\z'){return $Addr}
    (ConvertTo-YakuSafeContext $Addr).Replace(' ','_')
}
function New-YakuMaskedItem {
    # 単位換算 → マスク。戻り値は翻訳エンジン用の項目。
    param([int]$Id, [string]$Text, [string]$Direction, [string]$UnitMode, [string]$Role, [string]$Sheet = '', [string]$Addr = '', [string]$CtxText = '', [int]$StartIndex = 1, [string[]]$StyleIds = @(), [int]$MaxChars = 0, $Rule = '')
    $protected=Protect-YakuReservedDelimiters $Text $StartIndex -Translation
    $register=if($Role -eq 'body'){'body'}else{'table'}
    $units=Convert-YakuUnits -Text $protected.Text -UnitMode $UnitMode -Register $register -Direction $Direction
    $converted=Restore-YakuNumericMask $units.Text $protected.Map
    $inputText=$units.Text
    # 倍率の順序が不正、桁区切りが曖昧などのときは部分換算をせず一つの伏せ字にする。
    for($i=$units.OpaqueStarts.Count-1;$i -ge 0;$i--){
        $at=$units.OpaqueStarts[$i]
        $length=$units.OpaqueLengths[$i]
        do{$token=Get-YakuMaskToken $protected.NextIndex;$protected.NextIndex++}while($Text.Contains($token))
        $protected.Map[$token]=$inputText.Substring($at,$length)
        $inputText=$inputText.Remove($at,$length).Insert($at,$token)
    }
    $mask=New-YakuNumericMaskMap $inputText -StartIndex $protected.NextIndex
    $ctx=ConvertTo-YakuSafeContext $CtxText
    $sheetCtx=ConvertTo-YakuSafeContext $Sheet
    $addrCtx=ConvertTo-YakuSafeAddress $Addr
    $map=$protected.Map + $mask.Map
    if($MaxChars -gt 0){$MaxChars=Get-YakuMaskedLength $MaxChars $mask.Text $map}
    return [pscustomobject]@{
        Id = $Id; Source = $Text; Converted = $converted; Masked = $mask.Text; Map = $map; NextIndex=$mask.NextIndex; MaskedCount = $mask.MaskedCount + $units.OpaqueStarts.Count
        StyleIds = @($StyleIds); Role = $Role; CtxSheet = $sheetCtx; Addr = $addrCtx; CtxText = $ctx; MaxChars = $MaxChars; Rule = $Rule
    }
}
function Get-YakuMaskedLength([int]$Length,[string]$Masked,$Map){
    # 実際の文字数を、伏せ字（6 文字）のまま数えたときの文字数へ直す。
    foreach($token in Get-YakuNumericMaskTokens $Masked){if($Map.ContainsKey($token)){$Length+=$token.Length-([string]$Map[$token]).Length}}
    [Math]::Max(1,$Length)
}

function Complete-YakuTranslatedText {
    # 復元 → 記号の決定論ルール。
    param([string]$MaskedTranslation, $Map, [string]$Direction)
    $t = Restore-YakuNumericMask -Text $MaskedTranslation -Map $Map
    if ($Direction -eq 'ja_to_en') { $t = ConvertTo-YakuEnglishTypography $t } else { $t = ConvertTo-YakuJapaneseNegatives $t }
    return $t
}

function Read-YakuTranslation([string]$Reply){
    if($Reply.Trim() -notmatch '(?s)^\[\[ID:1\]\]\s*(.+)$' -or [regex]::Matches($Reply,'\[\[ID:\d+\]\]').Count -ne 1){throw 'invalid_item_ids'}
    $Matches[1].Trim()
}
function Get-YakuBackIssues($Source,$Back,$Direction){
    if(!(Test-YakuNumericMaskIntegrity $Source $Back).Ok){'numbers'}
    if($Direction -eq 'ja_to_en'){
        $before=Get-YakuJapaneseLogicCategories $Source
        $after=Get-YakuJapaneseLogicCategories $Back
    }else{
        $before=Get-YakuEnglishLogicCategories $Source
        $after=Get-YakuEnglishLogicCategories $Back
    }
    foreach($category in 'negation','condition','comparison','exclusion'){
        if($before.Contains($category) -ne $after.Contains($category)){$category}
    }
}
function Invoke-YakuBackCheck($Client,$Context){
    # $Context: @{masked;translated;map;direction}。訳文はマスク済みのまま送り、復元は戻り値だけに行う。
    $id=[guid]::NewGuid().ToString('N')
    $language=if($Context.direction -eq 'ja_to_en'){'Japanese'}else{'English'}
    Assert-YakuNumericMaskClean (Get-YakuGuardText $Context.masked $Context.translated) 'back_check'
    $prompt=(Get-YakuPromptTemplate back_check).Replace('{{LANGUAGE}}',$language).Replace('{{REQUEST_ID}}',$id).Replace('{{TEXT}}',$Context.translated)
    Set-YakuClientNote $Client Step back_check
    $back=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
    @{text=(Restore-YakuNumericMask $back $Context.map);issues=@(Get-YakuBackIssues $Context.masked $back $Context.direction)}
}

function Invoke-YakuTextTranslation {
    param($Client,[string]$Text,[ValidateSet('ja_to_en','en_to_ja')]$Direction,
        [ValidateSet('oku','bn')]$UnitMode='oku',[ValidateSet('full','brief')]$Style='full',
        [bool]$BackCheck=$false,[switch]$AuditFile,[string[]]$StyleIds=@(),[switch]$Review)
    if(!$Text.Trim()){throw 'empty_input'}
    if(!$AuditFile -and (Test-YakuPassthroughCell $Text $Direction)){
        $result=@{displayText=$Text;backCheck=@{text=$(if($BackCheck){$Text}else{''});issues=@()}}
        if($Review){$result.logicCheck=@{issues=@()}}
        return $result
    }
    $item=New-YakuMaskedItem -Id 1 -Text $Text -Direction $Direction -UnitMode $UnitMode -Role (Get-YakuTextRole $Text) -StyleIds $StyleIds
    $translated=Invoke-YakuSingleTranslation $Client $item $Direction $UnitMode
    $translated=Complete-YakuTranslationStyle $Client $item $translated $Direction $Style
    if($AuditFile){
        Invoke-YakuAuditBatch $Client @(@{Id=1;Masked=$item.Masked;Translation=$translated})
    }
    $context=@{masked=$item.Masked;translated=$translated;map=$item.Map;direction=$Direction}
    $check=@{text='';issues=@()}
    if($BackCheck){
        Assert-YakuNumericMaskClean (Get-YakuGuardText $item.Masked $translated) 'back_check'
        Set-YakuClientNote $Client Step back_check
        if(!$AuditFile){
            Set-YakuClientNote $Client Preview @{displayText=(Complete-YakuTranslatedText $translated $item.Map $Direction)}
        }
        $check=Invoke-YakuBackCheck $Client $context
    }
    $result=@{displayText=(Complete-YakuTranslatedText $translated $item.Map $Direction);backCheck=$check}
    if($Review){
        $result.logicCheck=@{issues=@(Get-YakuLogicDropWarnings $item.Masked $translated $Direction)}
        $result.reviewContext=$context
    }
    $result
}

function Invoke-YakuSingleTranslation($Client,$Item,$Direction,$UnitMode){
    if($Client.Cancel){throw 'cancelled'}
    $single=$Item.PSObject.Copy()
    $single.Id=1
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuTranslatePrompt @($single) $Direction $UnitMode $id
    Set-YakuClientNote $Client Step translate
    $translated=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
    $audit=Test-YakuTranslationAudit $Item.Masked $translated $Direction $Item.StyleIds
    if(!$audit.Ok -or $audit.Text -match $script:YakuReservedPattern){throw 'translation_audit'}
    $audit.Text
}
function Complete-YakuTranslationStyle($Client,$Item,$Translated,$Direction,$Style){
    if($Style -ne 'brief' -or $Direction -ne 'ja_to_en'){return $Translated}
    if($Client.Cancel){throw 'cancelled'}
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuShortenPrompt $Item.Masked $Translated $Item.Role $id $Direction
    Set-YakuClientNote $Client Step shorten
    $short=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
    if(!(Test-YakuShortenPreservesLogic $Translated $short $Item.Masked $Direction).Ok){throw 'shorten_logic'}
    $check=Test-YakuTranslationAudit $Item.Masked $short $Direction $Item.StyleIds
    if(!$check.Ok -or $check.Text -match $script:YakuReservedPattern){throw 'shorten_audit'}
    $check.Text
}
function Read-YakuBatchReply([string]$Reply,[int]$Count){
    $body=$Reply.Trim()
    $markers=[regex]::Matches($body,'\[\[ID:([1-9][0-9]*)\]\]')
    $values=@{}
    if(!$markers.Count -or $markers[0].Index -ne 0){return $values}
    for($i=0;$i -lt $markers.Count;$i++){
        $marker=$markers[$i]
        $key=0
        if(![int]::TryParse($marker.Groups[1].Value,[ref]$key) -or $key -gt $Count){return @{}}
        $start=$marker.Index+$marker.Length
        $end=if($i+1 -lt $markers.Count){$markers[$i+1].Index}else{$body.Length}
        $value=$body.Substring($start,$end-$start).Trim()
        if($values.ContainsKey($key) -or $value -match $script:YakuReservedPattern){$value=''}
        $values[$key]=$value
    }
    $values
}
function Read-YakuAuditFixes([string]$Reply,[int]$Count){
    foreach($match in [regex]::Matches($Reply,'(?m)^\s*\[\[FIX:(\d{1,4})\]\]\s*type=<?([a-z]+)>?\s*\|\|\s*(.+?)\s*$')){
        if([int]$match.Groups[1].Value -in 1..$Count){
            @{Id=[int]$match.Groups[1].Value;Type=$match.Groups[2].Value;Text=$match.Groups[3].Value.Replace($script:YakuAuditNewlineToken,"`n")}
        }
    }
}
function Repair-YakuAuditedPairs($Client,[object[]]$Pairs,$Direction){
    # 漏れの確認で返ってきた修正案は、数値・符号・部分書式の検査を通るものだけ採用する。残りは印を付けて利用者へ知らせる。
    # 原文に無い数を含む訳は送り返さず、そのまま印を付ける。
    $Pairs=@(foreach($pair in $Pairs){if(Get-YakuMaskProblems (Get-YakuGuardText $pair.Masked $pair.Translation)){$pair.Entry.Doubt='numbers'}else{$pair}})
    if(!$Pairs.Count){return}
    for($i=0;$i -lt $Pairs.Count;$i++){$Pairs[$i].Id=$i+1}
    $id=[guid]::NewGuid().ToString('N')
    if($Client.Cancel){throw 'cancelled'}
    Set-YakuClientNote $Client Step audit
    $reply=Invoke-YakuTranslatorTurn $Client (New-YakuAuditPrompt $Pairs $id) $id
    if($reply.Trim() -ceq 'AUDIT_ALL_OK'){return}
    $fixes=@(Read-YakuAuditFixes $reply $Pairs.Count)
    if(!$fixes.Count){foreach($pair in $Pairs){$pair.Entry.Doubt='unverified'};return}
    foreach($fix in $fixes){
        $entry=$Pairs[$fix.Id-1].Entry
        $check=Test-YakuTranslationAudit $entry.Item.Masked $fix.Text $Direction $entry.Item.StyleIds
        if($check.Ok -and $check.Text -notmatch $script:YakuReservedPattern){
            $entry.Translated=$check.Text
            $entry.Value=Complete-YakuTranslatedText $check.Text $entry.Item.Map $Direction
        }else{$entry.Doubt=$fix.Type}
    }
}
function Invoke-YakuAuditBatch($Client,[object[]]$Pairs){
    if($Client.Cancel){throw 'cancelled'}
    $id=[guid]::NewGuid().ToString('N')
    Set-YakuClientNote $Client Step audit
    $reply=Invoke-YakuTranslatorTurn $Client (New-YakuAuditPrompt $Pairs $id) $id
    if($reply.Trim() -ceq 'AUDIT_ALL_OK'){return}
    if($Pairs.Count -eq 1 -or $reply -match '\[\[FIX:'){throw 'pass2_issues'}
    foreach($pair in $Pairs){
        Invoke-YakuAuditBatch $Client @(@{Id=1;Masked=$pair.Masked;Translation=$pair.Translation})
    }
}
function Invoke-YakuFileBatch($Client,[object[]]$Batch,$Direction,$UnitMode,$Style,[bool]$AuditFile,$Rule='',[bool]$Soft=$false){
    # Soft: 訳せない項目や漏れの指摘があっても全体を止めず、項目に印（Failed・Doubt）を付けて続ける。
    if($Client.Cancel){throw 'cancelled'}
    $items=[Collections.Generic.List[object]]::new()
    $next=1
    foreach($entry in $Batch){
        $cell=$entry.Cell
        $item=New-YakuMaskedItem ($items.Count+1) $cell.text $Direction $UnitMode $cell.role -Sheet $cell.sheet -Addr $cell.address -CtxText $cell.ctx -StyleIds $cell.styleIds -StartIndex $next -MaxChars ([int]$entry['Max']) -Rule $Rule
        $next=$item.NextIndex
        $items.Add($item)
    }
    Set-YakuClientNote $Client Step translate
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuTranslatePrompt $items.ToArray() $Direction $UnitMode $id
    $reply=Invoke-YakuTranslatorTurn $Client $prompt $id
    $values=Read-YakuBatchReply $reply $items.Count
    $pairs=[Collections.Generic.List[object]]::new()
    $length=0
    $failed=0
    foreach($item in $items){
        if($Client.Cancel){throw 'cancelled'}
        $entry=$Batch[$item.Id-1]
        $entry.Item=$item
        $candidate=$values[$item.Id]
        $audit=if($candidate){Test-YakuTranslationAudit $item.Masked $candidate $Direction $item.StyleIds}
        try{
            $translated=if($audit -and $audit.Ok){$audit.Text}else{Invoke-YakuSingleTranslation $Client $item $Direction $UnitMode}
            $translated=Complete-YakuTranslationStyle $Client $item $translated $Direction $Style
        }catch{
            if(!$Soft -or $_.Exception.GetBaseException().Message -notin 'translation_audit','invalid_item_ids'){throw}
            # 先頭から続けて 5 件訳せないときは、応答そのものが壊れているとみなして止める。
            $failed++
            if($failed -ge 5 -and $failed -eq $item.Id){throw}
            $entry.Failed=$true
            $entry.Translated=$item.Masked
            $entry.Value=$item.Source
            continue
        }
        $entry.Translated=$translated
        $entry.Value=Complete-YakuTranslatedText $translated $item.Map $Direction
        if($AuditFile){
            $size=$item.Masked.Length+$translated.Length
            if($pairs.Count -and ($pairs.Count -ge 60 -or $length+$size -gt 3600)){
                if($Soft){Repair-YakuAuditedPairs $Client $pairs.ToArray() $Direction}else{Invoke-YakuAuditBatch $Client $pairs.ToArray()}
                $pairs.Clear()
                $length=0
            }
            $pairs.Add(@{Id=$pairs.Count+1;Masked=$item.Masked;Translation=$translated;Entry=$entry})
            $length+=$size
        }
    }
    if($pairs.Count){
        if($Soft){Repair-YakuAuditedPairs $Client $pairs.ToArray() $Direction}else{Invoke-YakuAuditBatch $Client $pairs.ToArray()}
    }
    if($Client.Cancel){throw 'cancelled'}
}
function Get-YakuCellKey($Cell){($Cell.styleIds -join ',')+'|'+$Cell.role+'|'+$Cell.text}
function Invoke-YakuBatchTranslation($Client,[object[]]$Cells,$Direction,$UnitMode,$Style,$SheetTexts,[hashtable]$Options=@{}){
    # Options: Limits（シート名と項目の鍵ごとの文字数の目安）、Rule（文体の指示。表を渡すと汎用の翻訳指示を使う）、Soft（訳せない項目で全体を止めない）、Entries（訳文だけでなく伏せ字のままの項目も返す）。
    $rule=$Options['Rule']
    $soft=[bool]$Options['Soft']
    $ordered=[Collections.Generic.List[object]]::new()
    $pending=[Collections.Generic.List[object]]::new()
    $unique=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $length=0
    $sheet=$null
    $workbook=$null -ne $SheetTexts
    $total=$Cells.Count
    foreach($cell in $Cells){
        if($Client.Cancel){throw 'cancelled'}
        if($sheet -cne $cell.sheet){
            $sheet=$cell.sheet
            $unique.Clear()
            $texts=@()
            if($workbook -and $SheetTexts.PSObject.Properties[$sheet]){$texts=$SheetTexts.PSObject.Properties[$sheet].Value}
        }
        $exact=$null
        if($cell.layer -le 1 -and !$cell.styleIds.Count){
            $exact=Resolve-YakuGlossaryExact $cell.text $Direction $UnitMode -TextLink:$cell.textLinkSource -SheetTexts $texts
        }
        if($null -ne $exact){
            $ordered.Add(@{Value=$exact;Cell=$cell;Exact=$true})
            continue
        }
        $key=Get-YakuCellKey $cell
        if(!$unique.ContainsKey($key)){
            if($pending.Count -and ($pending.Count -ge 50 -or $length+$cell.text.Length -gt 2800 -or $pending[0].Cell.sheet -cne $sheet)){
                Invoke-YakuFileBatch $Client $pending.ToArray() $Direction $UnitMode $Style $workbook $rule $soft
                Set-YakuClientNote $Client Batch @{done=$ordered.Count;total=$total}
                $pending.Clear()
                $length=0
            }
            $unique[$key]=@{Cell=$cell;Value=$null;Max=0}
            if($Options['Limits']){$unique[$key].Max=$Options.Limits[[string]$cell.sheet+'|'+$key]}
            $pending.Add($unique[$key])
            $length+=$cell.text.Length
        }
        $ordered.Add($unique[$key])
    }
    if($pending.Count){Invoke-YakuFileBatch $Client $pending.ToArray() $Direction $UnitMode $Style $workbook $rule $soft}
    Set-YakuClientNote $Client Batch @{done=$total;total=$total}
    if($Options['Entries']){return $ordered.ToArray()}
    foreach($entry in $ordered){$entry.Value}
}

# ---- Excel から貼り付けた範囲
function Read-YakuTsvRows([string]$Text){
    # 行ごとのセルの配列。Raw と Sep をつなぐと元の文に戻る。引用符は、セル全体を囲んでいるときだけ外す（5" のような引用符はただの文字）。
    $pattern=[regex]::new('\G(?<cell>"(?>[^"]+|"")*"(?=[\t\r\n]|\z)|[^\t\r\n]*)(?<sep>\t|\r\n|\r|\n|\z)')
    $row=[Collections.Generic.List[object]]::new()
    $index=0
    $open=$true
    while($index -lt $Text.Length -or $open){
        $m=$pattern.Match($Text,$index)
        $raw=$m.Groups['cell'].Value
        $quoted=$raw.Length -ge 2 -and $raw[0] -eq '"' -and $raw -match '(?s)\A"(?>[^"]+|"")*"\z'
        $row.Add([pscustomobject]@{Raw=$raw;Value=$(if($quoted){$raw.Substring(1,$raw.Length-2).Replace('""','"')}else{$raw});Quoted=$quoted;Sep=$m.Groups['sep'].Value})
        $index+=$m.Length
        # 行の途中（タブの直後）で終わる文には、最後に空のセルがある。改行で終わる文に、空の行は足さない。
        $open=$m.Groups['sep'].Value -eq "`t"
        if(!$open){
            ,$row.ToArray()
            $row.Clear()
        }
    }
}
function Get-YakuVisualWidth([AllowNull()][string]$Text){
    # 半角 1・全角 2 で数えた幅。改行は数えない。サロゲートの対は合わせて 2。
    $width=0
    foreach($ch in ([string]$Text).ToCharArray()){
        $code=[int]$ch
        if($code -eq 10 -or $code -eq 13){continue}
        $width+=if($code -lt 0x250 -or ($code -ge 0xFF61 -and $code -le 0xFF9F) -or ($code -ge 0x2010 -and $code -le 0x2027) -or $code -eq 0x25AA -or [char]::IsSurrogate($ch)){1}else{2}
    }
    $width
}
function Get-YakuFitWidth([int]$SourceWidth,[string]$FitLevel,[string]$Direction,[int]$BoxChars=0,[int]$MaxChars=0,[int]$Lines=1){
    # 目標の幅。上限の指定、実枠の幅、原文の幅の順に見る。BoxChars は 1 行の幅なので、改行のあるセルでは行の数だけ入る。
    if($MaxChars -gt 0){return $MaxChars}
    if($BoxChars -gt 0){
        $box=[Math]::Max(4,$BoxChars)
        $one=switch($FitLevel){'tight'{[Math]::Max(4,[Math]::Floor([decimal]0.8*$box))} 'standard'{[Math]::Ceiling([decimal]1.35*$box)} default{$box}}
        return [int]$one*$Lines
    }
    [int]$(switch($FitLevel){
        'tight' {if($Direction -eq 'en_to_ja'){[Math]::Max(4,[int][Math]::Ceiling([decimal]0.72*$SourceWidth))}else{[Math]::Max(6,[Math]::Ceiling([decimal]0.9*$SourceWidth))}}
        'standard' {[Math]::Ceiling([decimal]1.65*$SourceWidth)}
        default {if($Direction -eq 'en_to_ja'){[Math]::Max(6,[Math]::Ceiling([decimal]0.9*$SourceWidth))}else{[Math]::Max(10,[Math]::Ceiling([decimal]1.2*$SourceWidth))}}
    })
}
function Get-YakuOrigRatio([int]$SourceWidth,[int]$ResultWidth){
    [int][Math]::Round([decimal]$ResultWidth*100/[Math]::Max(1,$SourceWidth),[MidpointRounding]::AwayFromZero)
}
function ConvertTo-YakuTsvCell([string]$Text,[bool]$Quoted){
    # 訳文を TSV のセルにする。= + - で始まる文字は Excel が数式として読み #NAME? になるので、先頭に空白を 1 つ置く。
    if($Text -match '\A[=+\-]'){$Text=' '+$Text}
    if($Quoted -or $Text -match '\A"|[\t\r\n]'){'"'+$Text.Replace('"','""')+'"'}else{$Text}
}
function ConvertTo-YakuClipboardTable([object[]]$Grid,[int]$Columns){
    # 結合だけを持つ最小の表。結合の無い範囲と、結合の並びが行列と合わない範囲では空文字列を返す（TSV だけで貼り戻せる）。
    $taken=@{}
    $merged=$false
    $html=[Text.StringBuilder]::new('<table>')
    for($r=0;$r -lt $Grid.Count;$r++){
        [void]$html.Append('<tr>')
        for($c=0;$c -lt $Grid[$r].Count;$c++){
            $cell=$Grid[$r][$c]
            if($cell.skip -ne $taken.ContainsKey("$r,$c")){return ''}
            if($cell.skip){continue}
            if($r+$cell.rowspan -gt $Grid.Count -or $c+$cell.colspan -gt $Columns){return ''}
            $span=''
            if($cell.colspan -gt 1){$span+=" colspan=`"$($cell.colspan)`""}
            if($cell.rowspan -gt 1){$span+=" rowspan=`"$($cell.rowspan)`""}
            if($span){
                $merged=$true
                for($y=$r;$y -lt $r+$cell.rowspan;$y++){for($x=$c;$x -lt $c+$cell.colspan;$x++){
                    if($y -ne $r -or $x -ne $c){if($taken.ContainsKey("$y,$x")){return ''};$taken["$y,$x"]=$true}
                }}
            }
            $text=[Net.WebUtility]::HtmlEncode($cell.text) -replace '\r\n?|\n','<br style="mso-data-placement:same-cell">'
            # HTML では先頭の普通の空白が読み飛ばされるので、数式と読まれないように固定の空白を置く。
            if(!$cell.passthrough -and $cell.text -match '\A[=+\-]'){$text='&nbsp;'+$text}
            [void]$html.Append("<td$span>").Append($text).Append('</td>')
        }
        [void]$html.Append('</tr>')
    }
    if($merged){$html.Append('</table>').ToString()}else{''}
}
