function Initialize-YakuOpenXml {
    if ('YakuV0.Api' -as [type]) { return }
    $src = [IO.File]::ReadAllText((Join-Path (Get-YakuAppRoot) 'src\OpenXmlCore.cs'))
    Add-Type -TypeDefinition $src -ReferencedAssemblies @('System.Xml', 'System.Xml.Linq', 'System.Core', 'System.IO.Compression', 'System.Web.Extensions')
}

function Invoke-YakuXlsxTranslation {
    param($Source,$Destination,$Client,[ValidateSet('ja_to_en','en_to_ja')]$Direction='ja_to_en',[string]$UnitMode='oku',[ValidateSet('full','brief')]$Style='full')
    Initialize-YakuOpenXml
    if([IO.Path]::GetFullPath($Source) -eq [IO.Path]::GetFullPath($Destination)){throw 'same_file'}
    $hash=(Get-FileHash -LiteralPath $Source).Hash
    $options=@{direction=$Direction}|ConvertTo-Json -Compress
    $book=[YakuV0.Api]::Extract($Source,$options)|ConvertFrom-Json
    $items=@(foreach($cell in $book.items){
        $answer=Invoke-YakuTextTranslation -Client $Client -Text $cell.text -Direction $Direction -UnitMode $UnitMode -AuditFile -Style $Style -StyleIds $cell.styleIds
        @{itemId=$cell.itemId;text=$answer.displayText}
    })
    $part=$Destination+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
    try{
        $request=@{direction=$Direction;items=$items}|ConvertTo-Json -Depth 6 -Compress
        $result=[YakuV0.Api]::Write($Source,$part,$request)|ConvertFrom-Json
        $verify=[YakuV0.Api]::Verify($Source,$part)|ConvertFrom-Json
        if(!$verify.ok -or !$result.ok -or $result.results.Count -ne $items.Count -or ($result.results | Where-Object styleFallback)){throw 'workbook_integrity'}
        if($Client.Cancel -or (Get-FileHash -LiteralPath $Source).Hash -ne $hash){throw 'workbook_interrupted'}
        Publish-YakuFile $part $Destination
        @{pass2=@{checked=$items.Count;issues=@()};integrity=$verify}
    }finally{[IO.File]::Delete($part)}
}
