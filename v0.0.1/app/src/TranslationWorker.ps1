param($State,$Body,$Transport,$Kind,$WorkerModules,$Bridge)
$ErrorActionPreference='Stop'
foreach($module in 'Paths','Glossary','MaskAndUnits','Audit','TextTsvPipeline','CopilotClient','CsvPipeline','XlsxPipeline','PdfPipeline','OcrPipeline'){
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
    if($ext -notin '.csv','.xlsx','.xlsm'){throw 'file_type'}
    $temp=Join-Path (Get-YakuDataDir) 'tmp'
    $source=Join-Path $temp ($State.id+$ext)
    $destination=Join-Path $temp ($State.id+'.translated'+$ext)
    try{
        [IO.File]::WriteAllBytes($source,[Convert]::FromBase64String($Body.data))
        if($ext -eq '.csv'){
            Invoke-YakuCsvTranslation $source $destination -Direction $direction -Client $client -UnitMode $units -Style $style
        }else{
            $null=Invoke-YakuXlsxTranslation $source $destination -Client $client -Direction $direction -UnitMode $units -Style $style
        }
        if($client.Cancel){throw 'cancelled'}
        @{status='succeeded';data=[Convert]::ToBase64String([IO.File]::ReadAllBytes($destination))}
    }finally{
        [IO.File]::Delete($source)
        [IO.File]::Delete($destination)
    }
}finally{
    Close-YakuCopilotClient $client
    $State.client=$null
}
