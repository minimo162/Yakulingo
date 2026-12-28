param($State,$Body,$Transport,$Kind,$WorkerModules,$Bridge)
$ErrorActionPreference='Stop'
foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','TextTsvPipeline','CopilotClient','CustomStyles','ModesPipeline','TextFilePipeline','CsvPipeline','XlsxPipeline','XlsxLayoutEngine','PdfPipeline','OcrPipeline'){
    . "$PSScriptRoot\$module.ps1"
}
foreach($module in $WorkerModules){. $module}
$client=New-YakuCopilotClient -Transport $Transport -Anchor $Bridge
$State.client=$client
try{
    if($State.cancel){throw 'cancelled'}
    if($Kind -eq 'signin'){
        $null=Invoke-YakuSignin $client
        return @{status='signed_in'}
    }
    if($Kind -eq 'ocr'){return Invoke-YakuOcrTranslation $State $client $Body}
    if($Kind -eq 'pdf'){return Invoke-YakuPdfTranslation $State $client $Body}
    if($Kind -eq 'xlsx_apply'){return Invoke-YakuXlsxApply $State $client $Body}
    if($Kind -eq 'mode_text'){return Invoke-YakuModeText $State $client $Body}
    if($Kind -eq 'mode_backcheck'){return Invoke-YakuModeReview $State $client $Body}
    if($Kind -eq 'chat'){return Invoke-YakuModeChat $client $Body}
    if($Kind -eq 'learn'){return Invoke-YakuModeLearn $client $Body}
    if($Kind -eq 'backcheck'){
        $check=Invoke-YakuBackCheck $client $Body
        if($client.Cancel){throw 'cancelled'}
        return @{status='succeeded';backCheck=$check}
    }
    $direction=$Body.direction
    $units=$Body.unitMode
    if($Kind -eq 'text'){
        $keep=[bool]($Body.PSObject.Properties['review'] -and $Body.review)
        $result=Invoke-YakuTextTranslation -Client $client -Text $Body.text -Direction $direction -Style $Body.style -UnitMode $units -BackCheck $Body.back_check -Review:$keep
        if($client.Cancel){throw 'cancelled'}
        if($keep){
            $State.reviewContext=$result['reviewContext']
            $result.Remove('reviewContext')
            $result.reviewId=if($State.reviewContext){$State.id}else{$null}
        }
        $result.status='succeeded'
        return $result
    }
    $style=if($Body.PSObject.Properties['style']){$Body.style}else{'full'}
    $ext=[IO.Path]::GetExtension($Body.name).ToLowerInvariant()
    if($ext -notin '.csv','.xlsx','.xlsm'){return Invoke-YakuTextFileTranslation $client $Body}
    if($ext -ne '.csv' -and $Body.PSObject.Properties['layoutMode'] -and $Body.layoutMode -eq 'grid_pdf_fit'){return Invoke-YakuXlsxGridTranslation $State $client $Body}
    $temp=Join-Path (Get-YakuDataDir) 'tmp'
    $source=Join-Path $temp ($State.id+$ext)
    $destination=Join-Path $temp ($State.id+'.translated'+$ext)
    try{
        $bytes=[Convert]::FromBase64String($Body.data)
        [IO.File]::WriteAllBytes($source,$bytes)
        if($direction -eq 'auto'){
            $direction=if($ext -eq '.csv'){Resolve-YakuDirection (Read-YakuTextBytes $bytes).Text}else{
                Initialize-YakuOpenXml
                ([YakuV0.Api]::Inspect($source)|ConvertFrom-Json).detectedDirection
            }
        }
        $rule=''
        if($style -notin 'full','brief'){
            $rule=Get-YakuFileStyleRule $style $direction
            $style='full'
        }
        if($ext -eq '.csv'){
            Invoke-YakuCsvTranslation $source $destination -Direction $direction -Client $client -UnitMode $units -Style $style -Rule $rule
        }else{
            $null=Invoke-YakuXlsxTranslation $source $destination -Client $client -Direction $direction -UnitMode $units -Style $style -Rule $rule
        }
        if($client.Cancel){throw 'cancelled'}
        @{status='succeeded';data=[Convert]::ToBase64String([IO.File]::ReadAllBytes($destination));direction=$direction}
    }finally{
        [IO.File]::Delete($source)
        [IO.File]::Delete($destination)
    }
}finally{
    Close-YakuCopilotClient $client
    $State.client=$null
}
