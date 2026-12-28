# PdfExport.ps1 — 画面で描いたページ画像を、元の大きさの PDF にまとめる。画像はディスクに書かない。

function Read-YakuPdfExportRequest($Body){
    # POST /api/pdf/export の検査。画像そのものの検査は C# の側で行う。
    if($Body -isnot [pscustomobject] -or !$Body.PSObject.Properties['pages'] -or $Body.pages -isnot [array] -or !$Body.pages.Count -or $Body.pages.Count -gt 500){throw 'invalid_input'}
    $request=@{name=(Read-YakuField $Body name '' 260);images=[string[]]::new($Body.pages.Count);widths=[double[]]::new($Body.pages.Count);heights=[double[]]::new($Body.pages.Count)}
    for($i=0;$i -lt $Body.pages.Count;$i++){
        $page=$Body.pages[$i]
        foreach($key in 'widthPt','heightPt','imageBase64'){if($page -isnot [pscustomobject] -or !$page.PSObject.Properties[$key]){throw 'invalid_input'}}
        foreach($key in 'widthPt','heightPt'){
            $size=$page.$key
            if(($size -isnot [int] -and $size -isnot [long] -and $size -isnot [decimal] -and $size -isnot [double]) -or $size -lt 3 -or $size -gt 14400){throw 'invalid_input'}
        }
        if($page.imageBase64 -isnot [string] -or !$page.imageBase64){throw 'invalid_input'}
        $request.images[$i]=$page.imageBase64
        $request.widths[$i]=$page.widthPt
        $request.heights[$i]=$page.heightPt
    }
    $request
}
function Invoke-YakuPdfExport($Request){
    if(!('YakuV0.PdfExport' -as [type])){Add-Type -Path "$PSScriptRoot\PdfExportCore.cs" -ReferencedAssemblies System.Drawing}
    @{pdfData=[Convert]::ToBase64String([YakuV0.PdfExport]::Build($Request.name,$Request.images,$Request.widths,$Request.heights))}
}
