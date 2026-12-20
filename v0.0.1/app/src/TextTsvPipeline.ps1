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
    param([int]$Id, [string]$Text, [string]$Direction, [string]$UnitMode, [string]$Role, [string]$Sheet = '', [string]$Addr = '', [string]$CtxText = '', [string]$GroupKey = 'text', [string[]]$StyleIds = @())
    $converted = if ($Direction -eq 'ja_to_en') { (Convert-YakuUnits -Text $Text -UnitMode $UnitMode -Register $(if ($Role -eq 'body') { 'body' } else { 'table' })).Text } else { $Text }
    $mask = New-YakuNumericMaskMap -Text $converted
    $ctx = ''
    if (-not [string]::IsNullOrWhiteSpace($CtxText)) { $cm = New-YakuNumericMaskMap -Text $CtxText; $ctx = ([regex]::Replace($cm.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('"', "'").Replace('[', '(').Replace(']', ')') }
    $sheetCtx = ''
    if (-not [string]::IsNullOrWhiteSpace($Sheet)) { $sm = New-YakuNumericMaskMap -Text $Sheet; $sheetCtx = ([regex]::Replace($sm.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('[', '(').Replace(']', ')').Replace('|', '/') }
    # セル番地（B18 / R1C1）以外の位置名（図形名「グラフ 1」等）は数字を含み得るため、文脈と同じく伏せる。
    $addrCtx = [string]$Addr
    if ($addrCtx -notmatch '^(?:[A-Z]{1,3}\d{1,7}|R\d+C\d+)$') { $am = New-YakuNumericMaskMap -Text $addrCtx; $addrCtx = ([regex]::Replace($am.Text, '⟦#[A-Z]{3}⟧', '⟦#XXX⟧')).Replace('|', '/').Replace(']', ')').Replace('[', '(').Replace(' ', '_') }
    return [pscustomobject]@{
        Id = $Id; Source = $Text; Converted = $converted; Masked = $mask.Text; Map = $mask.Map; MaskedCount = $mask.MaskedCount
        StyleIds = @($StyleIds); Role = $Role; CtxSheet = $sheetCtx; Addr = $addrCtx; CtxText = $ctx; GroupKey = $GroupKey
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
function Invoke-YakuTextTranslation {
    param($Client,[string]$Text,[ValidateSet('ja_to_en','en_to_ja')]$Direction,
        [ValidateSet('oku','bn')]$UnitMode='oku',[ValidateSet('full','brief')]$Style='full',
        [bool]$BackCheck=$false,[switch]$AuditFile,[string[]]$StyleIds=@())
    if(!$Text.Trim()){throw 'empty_input'}
    if(!$AuditFile -and (Test-YakuPassthroughCell $Text $Direction)){
        return @{displayText=$Text;backCheck=@{text=$(if($BackCheck){$Text}else{''});issues=@()}}
    }
    $item=New-YakuMaskedItem -Id 1 -Text $Text -Direction $Direction -UnitMode $UnitMode -Role (Get-YakuTextRole $Text) -StyleIds $StyleIds
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuTranslatePrompt @($item) $Direction $UnitMode $id
    $translated=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
    $audit=Test-YakuTranslationAudit $item.Masked $translated $Direction $StyleIds
    if(!$audit.Ok){throw 'translation_audit'}
    $translated=$audit.Text
    if($Style -eq 'brief' -and $Direction -eq 'ja_to_en'){
        $id=[guid]::NewGuid().ToString('N')
        $prompt=New-YakuShortenPrompt $item.Masked $translated $item.Role $id $Direction
        $short=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
        if(!(Test-YakuShortenPreservesLogic $translated $short $item.Masked $Direction).Ok){throw 'shorten_logic'}
        $check=Test-YakuTranslationAudit $item.Masked $short $Direction $StyleIds
        if(!$check.Ok){throw 'shorten_audit'}
        $translated=$check.Text
    }
    if($AuditFile){
        $id=[guid]::NewGuid().ToString('N')
        $prompt=New-YakuAuditPrompt @(@{Id=1;Masked=$item.Masked;Translation=$translated}) $id
        $reply=Invoke-YakuTranslatorTurn $Client $prompt $id
        if($reply.Trim() -cne 'AUDIT_ALL_OK'){throw 'pass2_issues'}
    }
    $issues=@()
    $back=''
    if($BackCheck){
        $id=[guid]::NewGuid().ToString('N')
        $reverse=if($Direction -eq 'ja_to_en'){'en_to_ja'}else{'ja_to_en'}
        $language=if($reverse -eq 'en_to_ja'){'Japanese'}else{'English'}
        Assert-YakuNumericMaskClean $translated 'back_check'
        $prompt=(Get-YakuPromptTemplate back_check).Replace('{{LANGUAGE}}',$language).Replace('{{REQUEST_ID}}',$id).Replace('{{TEXT}}',$translated)
        $back=Read-YakuTranslation (Invoke-YakuTranslatorTurn $Client $prompt $id)
        $issues=@(Get-YakuBackIssues $item.Masked $back $Direction)
        $back=Restore-YakuNumericMask $back $item.Map
    }
    @{displayText=(Complete-YakuTranslatedText $translated $item.Map $Direction);backCheck=@{text=$back;issues=$issues}}
}
