Add-Type -AssemblyName System.Drawing
$ocrSource='売上 Sales -12.5% 目標に達しなかった OCRINPUT'
$ocrTarget='Sales -12.5% did not meet the target OCROUTPUT'
$ocrHost="$dev\tests\Start-TestHost.ps1"
$ocrJob='/api/jobs/ocr'
$ocrCapture='/api/ocr/capture'

$ocrInvalidReplies=@(
    "[[SOURCE]]`nA`n[[SOURCE]]`nB`n[[TRANSLATION]]`nC",
    "[[SOURCE]]`nA`n[[TRANSLATION]]`nB`n[[TRANSLATION]]`nC",
    "[[SOURCE]]`nA", "[[TRANSLATION]]`nB",
    "[[SOURCE]]`n `n[[TRANSLATION]]`nC", "[[SOURCE]]`nA`n[[TRANSLATION]]`n ",
    "intro`n[[SOURCE]]`nA`n[[TRANSLATION]]`nB", "[[TRANSLATION]]`nB`n[[SOURCE]]`nA"
)
function New-OcrImage([int]$Width=720,[int]$Height=64){
    $bitmap=[Drawing.Bitmap]::new($Width,$Height)
    $graphics=[Drawing.Graphics]::FromImage($bitmap)
    $font=[Drawing.Font]::new('Meiryo',16)
    $stream=[IO.MemoryStream]::new()
    try{
        $graphics.Clear([Drawing.Color]::White)
        if($Width -ge 720){
            Assert-Phase ($graphics.MeasureString($ocrSource,$font).Width -lt $Width-8) 'clipped fixture'
            $graphics.DrawString($ocrSource,$font,[Drawing.Brushes]::Black,4,4)
        }
        $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
        [Convert]::ToBase64String($stream.ToArray())
    }finally{$stream.Dispose();$font.Dispose();$graphics.Dispose();$bitmap.Dispose()}
}
function New-OcrRequest {
    @{direction='ja_to_en';style='full';unitMode='oku';image=New-OcrImage}
}
function Start-OcrTestJob($Body){
    $response=Send-TestHttp $ocrJob POST $Body $headers
    Assert-Phase ($response.status -eq 200) "OCR POST HTTP $($response.status)"
    $id=($response.body|ConvertFrom-Json).id
    Assert-Phase ($id -cmatch '^[0-9a-f]{32}$') 'job id'
    "/api/jobs/$id"
}
function Wait-OcrResult($Route){
    $clock=[Diagnostics.Stopwatch]::StartNew()
    do{
        $r=Send-TestHttp $Route GET $null $headers
        Assert-Phase ($r.status -eq 200) "poll HTTP $($r.status)"
        $state=$r.body|ConvertFrom-Json
        if($state.status -ne 'running'){return $state}
        Start-Sleep -Milliseconds 60
    }while($clock.Elapsed.TotalSeconds -lt 35)
    throw 'OCR job timeout'
}
function Assert-NoOcrTemp {
    $dir="$env:YAKULINGO_V0_DATA_ROOT\tmp\ocr"
    Assert-Phase (!(Test-Path -LiteralPath $dir) -or !@(Get-ChildItem -LiteralPath $dir -Force).Count) 'residual OCR file or directory'
}
function Assert-OcrPrivacy($Image){
    Assert-NoOcrTemp
    $bytes=[Convert]::FromBase64String($Image)
    $binary=[Text.Encoding]::GetEncoding(28591)
    foreach($file in Get-ChildItem -LiteralPath $sandbox -File -Force -Recurse){
        $raw=[IO.File]::ReadAllBytes($file.FullName)
        Assert-Phase (!$binary.GetString($raw).Contains($binary.GetString($bytes))) 'PNG persisted'
        foreach($encoding in [Text.Encoding]::UTF8,[Text.Encoding]::Unicode){
            $content=$encoding.GetString($raw)
            Assert-Phase ($content -notmatch 'OCRINPUT|OCROUTPUT|目標に達しなかった|did not meet the target' -and !$content.Contains($Image.Substring(64,64))) 'OCR payload persisted'
        }
    }
}
function Assert-OcrPair($Pair){
    Assert-Phase ($Pair.source -ceq $ocrSource) 'source mismatch'
    Assert-Phase ($Pair.translation -ceq $ocrTarget) 'translation mismatch'
}
