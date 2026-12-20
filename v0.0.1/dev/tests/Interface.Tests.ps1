function Get-ApplicationWebFiles {
    $verified=Get-VerifiedPdfAssets $versionRoot
    Get-ChildItem "$app\www" -Recurse -File | Where-Object {!$verified.ContainsKey($_.FullName)}
}
Invoke-Case UI 'Offline' {
    $files = @(Get-ApplicationWebFiles)
    Assert-Phase ($files.Count -gt 0) 'empty web assets'
    foreach ($file in $files) {
        if($file.DirectoryName -eq "$app\www\fonts"){
            Assert-Phase ($file.Name -cmatch '^Figtree-((Regular|Medium|SemiBold)\.woff2|Bold\.ttf)$') 'unexpected font'
            continue
        }
        $body = [IO.File]::ReadAllText($file.FullName)
        Assert-Phase ($body -notmatch 'https?://|fonts\.googleapis|@import\s+url\(|\brequire\s*\(') "external dependency $($file.Name)"
    }
}
Invoke-Case UI 'IconTypography' {
    $files = @(Get-ApplicationWebFiles)
    $files = @($files | Where-Object Extension -NotIn .woff2,.ttf)
    $emojiCount = 0
    foreach ($file in $files) {
        $body = [IO.File]::ReadAllText($file.FullName)
        for ($i=0; $i -lt $body.Length; $i++) {
            if (![char]::IsHighSurrogate($body[$i])) { continue }
            $point = [char]::ConvertToUtf32($body,$i)
            if ($point -ge 0x1F300 -and $point -le 0x1FAFF) { $emojiCount++ }
        }
    }
    Write-Host "www files=$($files.Count) U+1F300-U+1FAFF matches=$emojiCount"
    Assert-Phase ($emojiCount -eq 0) 'emoji in web assets'
    $css = [IO.File]::ReadAllText("$app\www\styles.css")
    Assert-Phase ($css -match 'font-family:\s*"Figtree",\s*"Yu Gothic UI",\s*"Meiryo UI",\s*sans-serif') 'font fallback order'
}
Invoke-Case UI 'ThemesAndMotion' {
    $css = [IO.File]::ReadAllText("$app\www\styles.css")
    $js = [IO.File]::ReadAllText("$app\www\app.js")
    foreach ($preset in 'space','washi','grove','ocean','ember','iris') {
        Assert-Phase ($css -match ("data-preset\s*=\s*['""]?" + $preset + '\b')) "missing $preset"
    }
    foreach ($pattern in 'oklch\(','\blight\b','\bdark\b','prefers-reduced-motion\s*:\s*reduce','data-motion\s*=\s*[''"]?off','\b500ms|0?\.5s','256px','56px','18px') {
        Assert-Phase ($css -match $pattern) "missing CSS $pattern"
    }
    Assert-Phase ($js -match 'prefers-color-scheme' -and $js -match 'change') 'system theme subscription'
}
Invoke-Case UI 'Navigation' {
    $html = [IO.File]::ReadAllText("$app\www\index.html")
    foreach ($pattern in 'テキスト','Excel','CSV','PDF','OCR','印刷','レイアウト','業務版','Copilot','画像','送信','設定','更新','<svg\b','SHA256SUMS','TLS','許可ホスト') {
        Assert-Phase ($html -match $pattern) "missing UI $pattern"
    }
    $js = [IO.File]::ReadAllText("$app\www\app.js")
    foreach ($key in '1','2','3','4','b','n',',') {
        Assert-Phase ($js -match ('[''"](?:ctrl\+)?' + $key + '[''"]')) "missing Ctrl+$key"
    }
    Assert-Phase ($js -match 'ctrlKey' -and $js -match 'Escape') 'keyboard handling'
}
Invoke-Case UI 'ConfirmationAndControls' {
    foreach($file in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.mjs','.html'){
        Assert-Phase ([IO.File]::ReadAllText($file.FullName) -notmatch '\b(confirm|alert)\s*\(') "native prompt $($file.Name)"
    }
    $html=[IO.File]::ReadAllText("$app\www\index.html")
    foreach($id in 'cancel','reset','pdfDiscard','pdfCancel','ocrCancel'){
        Assert-Phase ($html -match ('<button\b[^>]*\bid="'+$id+'"[^>]*>\s*キャンセル\s*</button>')) "cancel label $id"
    }
}
Invoke-Case UI 'InitialSystemTheme' {
    $css=[IO.File]::ReadAllText("$app\www\styles.css")
    Assert-Phase ($css -match '(?s)@media\s*\(\s*prefers-color-scheme\s*:\s*dark\s*\).*?data-theme\s*=\s*[''"]?system\b') 'system dark CSS'
}
Invoke-Case UI 'StorageKeys' {
    foreach($scriptFile in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.mjs'){
        $js = [IO.File]::ReadAllText($scriptFile.FullName)
        Assert-Phase ($js -notmatch 'sessionStorage|localStorage') "browser storage used $($scriptFile.Name)"
    }
}
