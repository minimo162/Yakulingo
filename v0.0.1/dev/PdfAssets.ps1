function Get-VerifiedPdfAssets([string]$Root){
    $list="$PSScriptRoot\pdfjs.sha256.txt"
    if((Get-FileHash -LiteralPath $list).Hash -ne '2F172F16A6363548A6AE6D9E069B6CD75F91F3006855F333BAC82881E5BA0250'){throw 'Invalid pdf.js manifest'}
    $known=@{}
    foreach($line in [IO.File]::ReadAllLines($list)){
        $hash,$relative=$line -split '  ',2
        $path=[IO.Path]::GetFullPath((Join-Path $Root $relative))
        if((Get-FileHash -LiteralPath $path -ErrorAction Stop).Hash -cne $hash){throw "pdf.js digest mismatch $relative"}
        $known.Add($path,$true)
    }
    foreach($item in Get-ChildItem "$Root\app\www\vendor\pdfjs","$Root\licenses\pdfjs" -Recurse -Force){
        if(($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or (!$item.PSIsContainer -and !$known.ContainsKey($item.FullName))){throw "Unexpected pdf.js asset $($item.Name)"}
    }
    $known
}
