function Initialize-YakuOpenXml {
    if ('YakuV0.Api' -as [type]) { return }
    $src = Join-Path (Get-YakuAppRoot) 'src'
    Add-Type -Path "$src\OpenXmlCore.cs","$src\XlsxLayoutCore.cs" -ReferencedAssemblies @('System', 'System.Xml', 'System.Xml.Linq', 'System.Core', 'System.Drawing', 'System.IO.Compression', 'System.Web.Extensions')
}

function Invoke-YakuXlsxTranslation {
    param($Source,$Destination,$Client,[ValidateSet('ja_to_en','en_to_ja')]$Direction='ja_to_en',[string]$UnitMode='oku',[ValidateSet('full','brief')]$Style='full',[string]$Rule='')
    Initialize-YakuOpenXml
    if([IO.Path]::GetFullPath($Source) -eq [IO.Path]::GetFullPath($Destination)){throw 'same_file'}
    $hash=(Get-FileHash -LiteralPath $Source).Hash
    $options=@{direction=$Direction}|ConvertTo-Json -Compress
    $book=[YakuV0.Api]::Extract($Source,$options)|ConvertFrom-Json
    $answers=@(Invoke-YakuBatchTranslation $Client $book.items $Direction $UnitMode $Style $book.sheetTexts @{Rule=$Rule})
    $items=@(for($i=0;$i -lt $book.items.Count;$i++){
        @{itemId=$book.items[$i].itemId;text=$answers[$i]}
    })
    $part=$Destination+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
    try{
        $request=@{direction=$Direction;items=$items}|ConvertTo-Json -Depth 6 -Compress
        $result=[YakuV0.Api]::Write($Source,$part,$request)|ConvertFrom-Json
        $verify=[YakuV0.Api]::Verify($Source,$part)|ConvertFrom-Json
        if(!$verify.ok -or !$result.ok -or $result.results.Count -ne $items.Count -or ($result.results | Where-Object styleFallback)){throw 'workbook_integrity'}
        if($Client.Cancel){throw 'cancelled'}
        if((Get-FileHash -LiteralPath $Source).Hash -ne $hash){throw 'workbook_interrupted'}
        Publish-YakuFile $part $Destination
        @{pass2=@{checked=$items.Count;issues=@()};integrity=$verify}
    }finally{[IO.File]::Delete($part)}
}
