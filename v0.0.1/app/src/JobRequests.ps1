# JobRequests.ps1 — 画面から届く依頼の検査。形の合わない依頼は、ジョブを始める前に断る。

$script:YakuTextFileTypes='.txt','.md','.json','.html','.htm','.xml','.srt','.vtt'
$script:YakuFileTypes=@('.csv','.xlsx','.xlsm')+$script:YakuTextFileTypes
$script:YakuTextLimit=100000
$script:YakuCellLimit=5000

function Read-YakuField($Body,[string]$Name,[string]$Default='',[int]$Max=0){
    # 文字列の項目。無いときと null は既定値、文字列でないときと長すぎるときは断る。
    $property=$Body.PSObject.Properties[$Name]
    if(!$property -or $null -eq $property.Value){return $Default}
    if($property.Value -isnot [string]){throw 'invalid_input'}
    if($Max -and $property.Value.Length -gt $Max){throw 'text_too_long'}
    $property.Value
}
function Read-YakuChoice($Body,[string]$Name,[string[]]$Allowed,[string]$Default){
    $value=Read-YakuField $Body $Name $Default
    if($value -cnotin $Allowed){throw 'invalid_options'}
    $value
}
function Read-YakuFlag($Body,[string]$Name,[bool]$Default){
    # 真偽値。設定と同じ on・off でも受け取る。
    $property=$Body.PSObject.Properties[$Name]
    if(!$property -or $null -eq $property.Value){return $Default}
    if($property.Value -is [bool]){return $property.Value}
    if($property.Value -is [string] -and $property.Value -cin 'on','off'){return $property.Value -ceq 'on'}
    throw 'invalid_input'
}
function Read-YakuCount($Body,[string]$Name,[int]$Default,[int]$Min,[int]$Max){
    # 整数の項目。既定値そのもの（指定なしを表す 0 など）と、Min から Max までを受け取る。
    $property=$Body.PSObject.Properties[$Name]
    if(!$property -or $null -eq $property.Value){return $Default}
    $value=$property.Value
    if($value -isnot [int] -or ($value -ne $Default -and ($value -lt $Min -or $value -gt $Max))){throw 'invalid_options'}
    $value
}
function Read-YakuCellHints($Body){
    # 貼り付けた範囲の枠の幅と結合。行ごとの配列にそろえて返し、無ければ $null。
    $property=$Body.PSObject.Properties['cellHints']
    if(!$property -or $null -eq $property.Value){return $null}
    $hints=$property.Value
    if($hints -isnot [pscustomobject] -or !$hints.PSObject.Properties['cells'] -or $hints.cells -isnot [array]){throw 'invalid_input'}
    $rows=[Collections.Generic.List[object]]::new()
    $total=0
    foreach($line in $hints.cells){
        if($line -isnot [array]){throw 'invalid_input'}
        $total+=$line.Count
        if($total -gt $script:YakuCellLimit){throw 'text_too_long'}
        $rows.Add([object[]]@(foreach($cell in $line){
            if($cell -isnot [pscustomobject]){throw 'invalid_input'}
            @{colspan=(Read-YakuCount $cell colspan 1 1 16384);rowspan=(Read-YakuCount $cell rowspan 1 1 1048576);boxChars=(Read-YakuCount $cell boxChars 0 1 32767);skip=(Read-YakuFlag $cell skip $false)}
        }))
    }
    [pscustomobject]@{hasBoxWidths=(Read-YakuFlag $hints hasBoxWidths $false);rows=$rows.ToArray()}
}
function Test-YakuStyleId([string]$Style){
    if($Style -clike 'custom:*'){return @((Read-YakuCustomStyles).Items | Where-Object {$_.id -ceq $Style}).Count -eq 1}
    @($script:YakuStylePresets+$script:YakuStyleExtras | Where-Object {$_.id -ceq $Style}).Count -eq 1
}
function Read-YakuStyleField($Body,[string]$Default){
    $style=Read-YakuField $Body style $Default
    if(!(Test-YakuStyleId $style)){throw 'style_not_found'}
    $style
}
function Test-YakuExtendedText($Body){
    # 新しい項目が一つでもあれば拡張の依頼。無ければ、これまでどおりの形で受けて返す。
    if($Body -isnot [pscustomobject]){return $false}
    foreach($name in 'action','manner','notesLevel','useGlossary','quotedTranslation','instruction','detailLevel'){if($Body.PSObject.Properties[$name]){return $true}}
    if((Read-YakuField $Body direction 'auto') -ceq 'auto'){return $true}
    $style=Read-YakuField $Body style 'full'
    $style -cnotin 'full','brief' -and ($style -clike 'custom:*' -or (Test-YakuStyleId $style))
}
function Read-YakuTextRequest($Body){
    $request=[pscustomobject]@{
        action=(Read-YakuChoice $Body action @('translate','refine','ask','alternatives','snippet_fit') translate)
        text=(Read-YakuField $Body text '' $script:YakuTextLimit)
        direction=(Read-YakuChoice $Body direction @('auto','ja_to_en','en_to_ja') auto)
        unitMode=(Read-YakuChoice $Body unitMode @('oku','bn') oku)
        style=(Read-YakuStyleField $Body business)
        manner=(Read-YakuChoice $Body manner @('natural','literal') natural)
        notesLevel=(Read-YakuChoice $Body notesLevel @('off','concise','standard','detailed') off)
        detailLevel=(Read-YakuChoice $Body detailLevel @('concise','standard','detailed') standard)
        useGlossary=(Read-YakuFlag $Body useGlossary $true)
        back_check=(Read-YakuFlag $Body back_check $false)
        quotedTranslation=(Read-YakuField $Body quotedTranslation '' $script:YakuTextLimit)
        instruction=(Read-YakuField $Body instruction '' 2000)
        fitLevel=(Read-YakuChoice $Body fitLevel @('compact','tight','standard') compact)
        lineByLine=(Read-YakuFlag $Body lineByLine $true)
        maxChars=(Read-YakuCount $Body maxChars 0 4 500)
        cellHints=(Read-YakuCellHints $Body)
    }
    if(!$request.text.Trim()){throw 'invalid_input'}
    if($request.action -cin 'refine','ask' -and (!$request.quotedTranslation.Trim() -or !$request.instruction.Trim())){throw 'invalid_input'}
    if($request.action -ceq 'alternatives' -and $request.text.Trim().Length -gt 3000){throw 'text_too_long'}
    $request
}
function Read-YakuReviewRequest($Body){
    # 画面で直した訳文の戻し訳。原文と訳文を受け取る。
    $request=[pscustomobject]@{
        text=(Read-YakuField $Body text '' $script:YakuTextLimit)
        quotedTranslation=(Read-YakuField $Body quotedTranslation '' $script:YakuTextLimit)
        direction=(Read-YakuChoice $Body direction @('auto','ja_to_en','en_to_ja') auto)
        unitMode=(Read-YakuChoice $Body unitMode @('oku','bn') oku)
    }
    if(!$request.text.Trim() -or !$request.quotedTranslation.Trim()){throw 'invalid_input'}
    $request
}
function Read-YakuChatRequest($Body){
    if($Body -isnot [pscustomobject]){throw 'invalid_input'}
    $history=@()
    if($Body.PSObject.Properties['history'] -and $null -ne $Body.history){
        if($Body.history -isnot [array] -or $Body.history.Count -gt 200){throw 'invalid_input'}
        $history=@(foreach($entry in $Body.history){
            if($entry -isnot [pscustomobject]){throw 'invalid_input'}
            $text=Read-YakuField $entry text
            $role=Read-YakuChoice $entry role @('user','assistant') ''
            if($text.Trim()){[pscustomobject]@{role=$role;text=$text}}
        })
    }
    $request=[pscustomobject]@{
        message=(Read-YakuField $Body message '' 8000)
        detailLevel=(Read-YakuChoice $Body detailLevel @('concise','standard','detailed') standard)
        unitMode=(Read-YakuChoice $Body unitMode @('oku','bn') oku)
        history=$history
    }
    if(!$request.message.Trim()){throw 'invalid_input'}
    $request
}
function Read-YakuLearnRequest($Body){
    if($Body -isnot [pscustomobject]){throw 'invalid_input'}
    $avoid=@()
    if($Body.PSObject.Properties['avoid'] -and $null -ne $Body.avoid){
        if($Body.avoid -isnot [array] -or @($Body.avoid | Where-Object {$_ -isnot [string]}).Count){throw 'invalid_input'}
        $avoid=@($Body.avoid | Select-Object -Last 8 | ForEach-Object {if($_.Length -gt 300){$_.Substring(0,300)}else{$_}})
    }
    $request=[pscustomobject]@{
        submode=(Read-YakuChoice $Body submode @('correction','explain','quiz_generate','quiz_grade') '')
        text=(Read-YakuField $Body text '' 3000)
        question=(Read-YakuField $Body question '' 1000)
        answer=(Read-YakuField $Body answer '' 2000)
        topic=(Read-YakuField $Body topic '' 300)
        level=(Read-YakuChoice $Body level @('beginner','intermediate','advanced') intermediate)
        detailLevel=(Read-YakuChoice $Body detailLevel @('concise','standard','detailed') standard)
        avoid=$avoid
    }
    if($request.submode -cin 'correction','explain' -and !$request.text.Trim()){throw 'invalid_input'}
    if($request.submode -ceq 'quiz_grade' -and (!$request.question.Trim() -or !$request.answer.Trim())){throw 'invalid_input'}
    $request
}
function Read-YakuFileRequest($Body,[bool]$VisionCheck){
    # 足りない項目を補った写しを返す。layoutMode を省いた表計算は、これまでどおりの形で受けて返す。
    $name=Read-YakuField $Body name
    $extension=try{[IO.Path]::GetExtension($name).ToLowerInvariant()}catch{throw 'invalid_input'}
    if($extension -cnotin $script:YakuFileTypes){throw 'file_type'}
    $data=Read-YakuField $Body data
    $request=[pscustomobject]@{
        name=$name;extension=$extension;data=$data
        direction=(Read-YakuChoice $Body direction @('auto','ja_to_en','en_to_ja') '')
        unitMode=(Read-YakuChoice $Body unitMode @('oku','bn') '')
        style=(Read-YakuStyleField $Body $(if($extension -cin $script:YakuTextFileTypes){'business'}else{'full'}))
        manner=(Read-YakuChoice $Body manner @('natural','literal') natural)
        useGlossary=(Read-YakuFlag $Body useGlossary $true)
        layoutMode=(Read-YakuChoice $Body layoutMode @('preserve','grid_pdf_fit') preserve)
        visionCheck=(Read-YakuFlag $Body visionCheck $VisionCheck)
    }
    if($request.layoutMode -ceq 'grid_pdf_fit' -and $extension -cnotin '.xlsx','.xlsm'){$request.layoutMode='preserve'}
    $request
}
function Assert-YakuApplyRequest($Body){
    if($Body -isnot [pscustomobject]){throw 'invalid_input'}
    foreach($field in $Body.PSObject.Properties){if($field.Name -cnotin 'workbenchId','edits','aiAction'){throw 'invalid_input'}}
    if(!$Body.PSObject.Properties['workbenchId'] -or $Body.workbenchId -isnot [string] -or $Body.workbenchId -cnotmatch '\A[a-f0-9]{32}\z'){throw 'invalid_input'}
    if($Body.PSObject.Properties['edits'] -and $null -ne $Body.edits){
        if($Body.edits -isnot [array]){throw 'invalid_input'}
        foreach($edit in $Body.edits){
            if($edit -isnot [pscustomobject] -or !$edit.PSObject.Properties['itemId'] -or $edit.itemId -isnot [string]){throw 'invalid_input'}
            foreach($field in $edit.PSObject.Properties){
                $value=$field.Value
                $ok=switch -CaseSensitive ($field.Name){
                    'itemId' {$true}
                    'text' {$null -eq $value -or ($value -is [string] -and $value.Trim() -and $value.Length -le 32000)}
                    {$_ -cin 'wrap','shrinkToFit'} {$null -eq $value -or $value -is [bool]}
                    'fontSizePt' {$null -eq $value -or (($value -is [int] -or $value -is [decimal] -or $value -is [double]) -and $value -ge 4 -and $value -le 96)}
                    'rowHeightPt' {$null -eq $value -or (($value -is [int] -or $value -is [decimal] -or $value -is [double]) -and $value -ge 3 -and $value -le 409)}
                    default {$false}
                }
                if(!$ok){throw 'invalid_input'}
            }
        }
    }
    if($Body.PSObject.Properties['aiAction'] -and $null -ne $Body.aiAction){
        $action=$Body.aiAction
        if($action -isnot [pscustomobject] -or !$action.PSObject.Properties['itemId'] -or $action.itemId -isnot [string] -or
            !$action.PSObject.Properties['mode'] -or $action.mode -isnot [string] -or $action.mode -cnotin 'shorter','alternative','custom'){throw 'invalid_input'}
        $text=if($action.PSObject.Properties['instruction']){$action.instruction}else{''}
        if(($null -ne $text -and $text -isnot [string]) -or ([string]$text).Length -gt 1000 -or ($action.mode -ceq 'custom' -and !([string]$text).Trim())){throw 'invalid_input'}
    }
}
