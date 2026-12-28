. "$PSScriptRoot\OcrLines.ps1"

function Assert-YakuOcrJob($Body){
    if($Body -isnot [pscustomobject] -or @($Body.PSObject.Properties).Count -ne 4){throw 'invalid_ocr_job'}
    foreach($field in $Body.PSObject.Properties){
        if($field.Name -cnotin 'direction','style','unitMode','image' -or $field.Value -isnot [string]){throw 'invalid_ocr_job'}
    }
    if($Body.direction -cnotin 'ja_to_en','en_to_ja' -or $Body.unitMode -cnotin 'oku','bn' -or $Body.style -cnotin 'full','brief'){throw 'invalid_options'}
    $bytes=[Convert]::FromBase64String($Body.image)
    $null=Read-YakuPngHeader $bytes
    $Body.image=$bytes
}

function Get-YakuOcrUnitRuleText($UnitMode){
    if($UnitMode -eq 'bn'){return '英訳では N 億円を 10 で割り、金額に bn を付けます（150億円 → 15bn）。'}
    return '英訳では N 億円を N oku と表記します。'
}

function New-YakuOcrPrompt($Direction,$Style,$UnitMode,$RequestId){
    $language=if($Direction -eq 'ja_to_en'){'日本語から英語に訳します。'}else{'英語から日本語に訳します。'}
    if($Direction -eq 'en_to_ja'){$Style='full'}
    $rule=if($Style -eq 'brief'){'意味を保って簡潔に訳します。'}else{'全文を省略せず訳します。'}
    $template=Get-YakuPromptTemplate ocr_translate
    $template.Replace('{{DIRECTION}}',$Direction).Replace('{{LANGUAGE}}',$language).Replace('{{STYLE}}',$Style).Replace('{{STYLE_RULE}}',$rule).Replace('{{UNIT_RULE}}',(Get-YakuOcrUnitRuleText $UnitMode)).Replace('{{REQUEST_ID}}',$RequestId)
}

function Read-YakuOcrResult([string]$Reply){
    $lines=$Reply.Trim() -split '\r\n?|\n'
    if($lines[0] -cne '[[SOURCE]]'){throw 'invalid_ocr_output'}
    $separator=0
    for($i=1;$i -lt $lines.Length;$i++){
        $line=$lines[$i].Trim()
        if($line -ceq '[[TRANSLATION]]' -and !$separator){$separator=$i}
        elseif($line -match '^\[\[.+\]\]$'){throw 'invalid_ocr_output'}
    }
    if($separator -lt 2 -or $separator -ge $lines.Length-1){throw 'invalid_ocr_output'}
    $source=($lines[1..($separator-1)] -join "`n").Trim()
    $target=($lines[($separator+1)..($lines.Length-1)] -join "`n").Trim()
    if(!$source -or !$target){throw 'invalid_ocr_output'}
    @{source=$source;translation=$target}
}

function Get-YakuOcrNumbers($Text){
    $masked=New-YakuNumericMaskMap (ConvertTo-YakuMaskNormalizedText $Text)
    $profile=Get-YakuSignProfile $masked.Text
    foreach($token in $masked.Map.Keys){
        $number=$masked.Map[$token].Replace(',','')
        if($profile[$token].Neg){$number='-'+$number}
        $number
    }
}

function Get-YakuOcrWarnings($Source,$Translation,$Direction,$UnitMode){
    if($Direction -eq 'ja_to_en'){
        $original=Get-YakuJapaneseLogicCategories $Source
        $translated=Get-YakuEnglishLogicCategories $Translation
        $Source=(Convert-YakuUnits $Source $UnitMode).Text
    }else{
        $original=Get-YakuEnglishLogicCategories $Source
        $translated=Get-YakuJapaneseLogicCategories $Translation
    }
    $before=@(Get-YakuOcrNumbers $Source | Sort-Object)
    $after=@(Get-YakuOcrNumbers $Translation | Sort-Object)
    if(($before -join '|') -cne ($after -join '|')){'numbers'}
    foreach($category in 'negation','condition','comparison','exclusion'){
        if($original.Contains($category) -and !$translated.Contains($category)){$category}
    }
}

function Invoke-YakuOcrExtractAndTranslate($Client,$ImagePath,$Direction,$Style,$UnitMode){
    $id=[guid]::NewGuid().ToString('N')
    $prompt=New-YakuOcrPrompt $Direction $Style $UnitMode $id
    $reply=Invoke-YakuTranslatorTurn $Client $prompt $id -Attachments @($ImagePath)
    if($Client.Cancel){throw 'cancelled'}
    $pair=Read-YakuOcrResult $reply
    $pair.warnings=@(Get-YakuOcrWarnings $pair.source $pair.translation $Direction $UnitMode)
    $pair
}

function Initialize-YakuOcrDirectory {
    if('YakuV0.OcrDirectory' -as [type]){return}
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
namespace YakuV0 {
    public static class OcrDirectory {
        // Directory.CreateDirectory also succeeds on an existing directory.
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode)]
        static extern bool CreateDirectory(string path, IntPtr security);
        public static bool TryCreate(string path) { return CreateDirectory(path,IntPtr.Zero); }
    }
}
"@
}

function Invoke-YakuOcrTranslation($State,$Client,$Body){
    Initialize-YakuOcrDirectory
    if($State.id -cnotmatch '\A[a-f0-9]{32}\z'){throw 'invalid_path'}
    $root=[IO.Path]::GetFullPath((Join-Path (Get-YakuDataDir) 'tmp\ocr'))
    Assert-YakuPlainPath $root
    [void][IO.Directory]::CreateDirectory($root)
    $folder=Join-Path $root $State.id
    if(![YakuV0.OcrDirectory]::TryCreate($folder)){throw 'invalid_path'}
    $path=Join-Path $folder 'capture.png'
    $reader=$null
    try{
        Assert-YakuPlainPath $folder
        $stream=[IO.File]::Open($path,'CreateNew','Write','None')
        try{
            try{$stream.Write($Body.image,0,$Body.image.Length)}finally{$stream.Dispose()}
            # 訳を待つ間に、訳文を重ねる位置をこの PC の中で読む。
            $reader=Start-YakuOcrRows $Body.image $(if($Body.direction -eq 'en_to_ja'){'en'}else{'ja'})
            $pair=Invoke-YakuOcrExtractAndTranslate $Client $path $Body.direction $Body.style $Body.unitMode
            if($Client.Cancel){throw 'cancelled'}
            $rows=@(Receive-YakuOcrRows $reader)
            $reader=$null
            $pair.overlays=@(Get-YakuOcrOverlays $rows $pair.source $pair.translation)
            $pair.status='succeeded'
            $pair
        }finally{[IO.File]::Delete($path)}
    }finally{
        [IO.Directory]::Delete($folder)
        if($reader){$null=Receive-YakuOcrRows $reader}
    }
}
