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

function New-YakuMaskedItem {
    # 単位換算 → マスク。戻り値は翻訳エンジン用の項目。
    param([int]$Id, [string]$Text, [string]$Direction, [string]$UnitMode, [string]$Role, [string]$Sheet = '', [string]$Addr = '', [string]$CtxText = '', [int]$StartIndex = 1, [string[]]$StyleIds = @())
    $converted = if ($Direction -eq 'ja_to_en') { (Convert-YakuUnits -Text $Text -UnitMode $UnitMode -Register $(if ($Role -eq 'body') { 'body' } else { 'table' })).Text } else { $Text }
    $protected=Protect-YakuReservedDelimiters $converted $StartIndex
    $mask=New-YakuNumericMaskMap $protected.Text -StartIndex $protected.NextIndex
    $ctx=ConvertTo-YakuSafeContext $CtxText
    $sheetCtx=ConvertTo-YakuSafeContext $Sheet
    $addrCtx=$Addr
    if($Addr -notmatch '^(?:[A-Z]{1,3}\d{1,7}|R\d+C\d+)\z'){
        $addrCtx=(ConvertTo-YakuSafeContext $Addr).Replace(' ','_')
    }
    return [pscustomobject]@{
        Id = $Id; Source = $Text; Converted = $converted; Masked = $mask.Text; Map = $protected.Map + $mask.Map; NextIndex=$mask.NextIndex; MaskedCount = $mask.MaskedCount
        StyleIds = @($StyleIds); Role = $Role; CtxSheet = $sheetCtx; Addr = $addrCtx; CtxText = $ctx
    }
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
    Assert-YakuNumericMaskClean $Context.translated 'back_check'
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
        Assert-YakuNumericMaskClean $translated 'back_check'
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
function Invoke-YakuFileBatch($Client,[object[]]$Batch,$Direction,$UnitMode,$Style,[bool]$AuditFile){
    if($Client.Cancel){throw 'cancelled'}
    $items=[Collections.Generic.List[object]]::new()
    $next=1
    foreach($entry in $Batch){
        $cell=$entry.Cell
        $item=New-YakuMaskedItem ($items.Count+1) $cell.text $Direction $UnitMode $cell.role -Sheet $cell.sheet -Addr $cell.address -CtxText $cell.ctx -StyleIds $cell.styleIds -StartIndex $next
        $next=$item.NextIndex
        $items.Add($item)
    }
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuTranslatePrompt $items.ToArray() $Direction $UnitMode $id
    $reply=Invoke-YakuTranslatorTurn $Client $prompt $id
    $values=Read-YakuBatchReply $reply $items.Count
    $pairs=[Collections.Generic.List[object]]::new()
    $length=0
    foreach($item in $items){
        if($Client.Cancel){throw 'cancelled'}
        $candidate=$values[$item.Id]
        $audit=if($candidate){Test-YakuTranslationAudit $item.Masked $candidate $Direction $item.StyleIds}
        $translated=if($audit -and $audit.Ok){$audit.Text}else{Invoke-YakuSingleTranslation $Client $item $Direction $UnitMode}
        $translated=Complete-YakuTranslationStyle $Client $item $translated $Direction $Style
        if($AuditFile){
            $size=$item.Masked.Length+$translated.Length
            if($pairs.Count -and ($pairs.Count -ge 60 -or $length+$size -gt 3600)){
                Invoke-YakuAuditBatch $Client $pairs.ToArray()
                $pairs.Clear()
                $length=0
            }
            $pairs.Add(@{Id=$pairs.Count+1;Masked=$item.Masked;Translation=$translated})
            $length+=$size
        }
        $Batch[$item.Id-1].Value=Complete-YakuTranslatedText $translated $item.Map $Direction
    }
    if($pairs.Count){Invoke-YakuAuditBatch $Client $pairs.ToArray()}
    if($Client.Cancel){throw 'cancelled'}
}
function Invoke-YakuBatchTranslation($Client,[object[]]$Cells,$Direction,$UnitMode,$Style,$SheetTexts){
    $ordered=[Collections.Generic.List[object]]::new()
    $pending=[Collections.Generic.List[object]]::new()
    $unique=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
    $length=0
    $sheet=$null
    $workbook=$null -ne $SheetTexts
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
            $ordered.Add(@{Value=$exact})
            continue
        }
        $key=($cell.styleIds -join ',')+'|'+$cell.role+'|'+$cell.text
        if(!$unique.ContainsKey($key)){
            if($pending.Count -and ($pending.Count -ge 50 -or $length+$cell.text.Length -gt 2800 -or $pending[0].Cell.sheet -cne $sheet)){
                Invoke-YakuFileBatch $Client $pending.ToArray() $Direction $UnitMode $Style $workbook
                $pending.Clear()
                $length=0
            }
            $unique[$key]=@{Cell=$cell;Value=$null}
            $pending.Add($unique[$key])
            $length+=$cell.text.Length
        }
        $ordered.Add($unique[$key])
    }
    if($pending.Count){Invoke-YakuFileBatch $Client $pending.ToArray() $Direction $UnitMode $Style $workbook}
    foreach($entry in $ordered){$entry.Value}
}
