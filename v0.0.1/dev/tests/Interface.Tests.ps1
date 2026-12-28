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
    foreach ($pattern in 'oklch\(','\blight\b','\bdark\b','prefers-reduced-motion\s*:\s*reduce','data-motion\s*=\s*[''"]?off','\b500ms|0?\.5s','250ms','data-mode="(translate|chat|learn)"','256px','56px','18px') {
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
    foreach ($key in '1','2','3','4','b','n','k',',') {
        Assert-Phase ($js -match ('[''"](?:ctrl\+)?' + $key + '[''"]')) "missing Ctrl+$key"
    }
    Assert-Phase ($js -match 'ctrlKey' -and $js -match 'Escape') 'keyboard handling'
}
Invoke-Case UI 'ConfirmationAndControls' {
    foreach($file in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.mjs','.html'){
        Assert-Phase ([IO.File]::ReadAllText($file.FullName) -notmatch '\b(confirm|alert|prompt)\s*\(') "native prompt $($file.Name)"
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
        Assert-Phase ($js -notmatch 'sessionStorage|localStorage|indexedDB') "browser storage used $($scriptFile.Name)"
    }
}
Invoke-Case UI 'ContentPolicy' {
    # style 属性・style 要素・行内のスクリプトは CSP で止まる。画面を開く前に見つける。
    foreach($file in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.mjs','.html'){
        $body=[IO.File]::ReadAllText($file.FullName)
        Assert-Phase ($body -notmatch '<style\b|\bstyle\s*=\s*["''\\]|setAttribute\(\s*["'']style["'']|\bcssText\b') "inline style $($file.Name)"
        Assert-Phase ($body -notmatch '\beval\s*\(|new Function\s*\(') "eval $($file.Name)"
    }
    $html=[IO.File]::ReadAllText("$app\www\index.html")
    Assert-Phase ($html -notmatch '<script(?![^>]*\bsrc=)' -and $html -notmatch '<[^>]+\son[a-z]+\s*=') 'inline script'
}
Invoke-Case UI 'ScriptOrder' {
    $html=[IO.File]::ReadAllText("$app\www\index.html")
    $scripts=@([regex]::Matches($html,'<script[^>]*\bsrc="/([^"]+)"') | ForEach-Object {$_.Groups[1].Value})
    Assert-Phase (($scripts -join ',') -ceq 'icons.js,app.js,modes-ui.js,xlsx-workbench.js,pdf-ui.js,ocr-ui.js') "scripts $($scripts -join ',')"
    # サーバーが配信するのは登録済みの名前だけ。増えたファイルは画面から読めない。
    $names=@(Get-ChildItem "$app\www" -File | Sort-Object Name | ForEach-Object {$_.Name})
    Assert-Phase (($names -join ',') -ceq 'app.js,icons.js,index.html,modes-ui.js,ocr-ui.js,pdf-document.js,pdf-text-reconstruct.mjs,pdf-ui.js,styles.css,xlsx-workbench.js') "web files $($names -join ',')"
}
Invoke-Case UI 'Icons' {
    $icons=[IO.File]::ReadAllText("$app\www\icons.js")
    $known=@([regex]::Matches($icons,"(?m)^    '([a-z-]+)':") | ForEach-Object {$_.Groups[1].Value} | Sort-Object -Unique)
    $used=@(foreach($file in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.html'){
        $body=[IO.File]::ReadAllText($file.FullName)
        [regex]::Matches($body,'data-icon="([a-z-]+)"') | ForEach-Object {$_.Groups[1].Value}
        [regex]::Matches($body,"\bicon\('([a-z-]+)'") | ForEach-Object {$_.Groups[1].Value}
        [regex]::Matches($body,"\b(?:button|iconButton)\('[^']*','([a-z-]+)'") | ForEach-Object {$_.Groups[1].Value}
        [regex]::Matches($body,"\bicon:'([a-z-]+)'") | ForEach-Object {$_.Groups[1].Value}
    }) | Sort-Object -Unique
    $missing=@($used | Where-Object {$_ -cnotin $known})
    Write-Host "icons=$($known.Count) used=$($used.Count)"
    Assert-Phase ($used.Count -gt 30 -and !$missing.Count) "missing icons $($missing -join ',')"
}
Invoke-Case UI 'ElementNames' {
    $html=[IO.File]::ReadAllText("$app\www\index.html")
    $ids=@([regex]::Matches($html,'\bid="([^"]+)"') | ForEach-Object {$_.Groups[1].Value})
    Assert-Phase (@($ids | Sort-Object -Unique).Count -eq $ids.Count) 'duplicate id'
    $scripts=-join @(Get-ApplicationWebFiles | Where-Object Extension -eq '.js' | ForEach-Object {[IO.File]::ReadAllText($_.FullName)})
    $made=@([regex]::Matches($scripts,"\bid(?::|=)'([A-Za-z]+)'") | ForEach-Object {$_.Groups[1].Value})
    $missing=@([regex]::Matches($scripts,"\bbyId\('([A-Za-z]+)'\)") | ForEach-Object {$_.Groups[1].Value} | Sort-Object -Unique | Where-Object {$_ -cnotin $ids -and $_ -cnotin $made})
    Assert-Phase (!$missing.Count) "missing elements $($missing -join ',')"
    $panes=@([regex]::Matches($html,'class="pane" data-pane="([a-z]+)"') | ForEach-Object {$_.Groups[1].Value})
    Assert-Phase (($panes -join ',') -ceq 'general,look,grid,shot,speech,styles,terms,link,keys,about') "settings $($panes -join ',')"
}
Invoke-Case UI 'LiveStyles' {
    # 位置や配色を要素へ直接書くと、CSP の下で画面を写したときに崩れる。規則は文書のシートに置く。
    foreach($file in Get-ApplicationWebFiles | Where-Object Extension -in '.js','.mjs'){
        $body=[IO.File]::ReadAllText($file.FullName)
        $written=@([regex]::Matches($body,'.{0,60}\.style\.(?:setProperty|removeProperty|[a-zA-Z]+\s*=[^=])') | Where-Object {$_.Value -cnotmatch '(?:\brule|\baddLook\(.*\))\.style\.\w+[^.]?$'})
        Assert-Phase (!$written.Count) "element style $($file.Name) $(($written | ForEach-Object Value) -join ',')"
    }
    $css=[IO.File]::ReadAllText("$app\www\styles.css")
    Assert-Phase ($css -match '\[data-preset\^="custom:"\]') 'custom theme fallback'
    Assert-Phase ($css -match '@container[^{]*max-width:\s*479px') 'compact mode names'
}
Invoke-Case UI 'SettingsControls' {
    $html=[IO.File]::ReadAllText("$app\www\index.html")
    $general=[regex]::Match($html,'(?s)data-pane="general"[^>]*>(.*?)<section class="pane"').Groups[1].Value
    foreach($name in 'uiLang','trayResident'){Assert-Phase ($general -match ('data-setting="'+$name+'"')) "general setting $name"}
    $look=[regex]::Match($html,'(?s)data-pane="look"[^>]*>(.*?)<section class="pane"').Groups[1].Value
    foreach($id in 'preset','themeForm','themeName','themeHue','themeAccent','themeSurface','customThemes'){Assert-Phase ($look -match ('id="'+$id+'"')) "look control $id"}
    Assert-Phase ($look.IndexOf('id="preset"') -lt $look.IndexOf('id="themeForm"')) 'custom themes follow the six presets'
    foreach($value in 'neutral','tinted','vivid'){Assert-Phase ($look -match ('data-value="'+$value+'"')) "surface $value"}
    Assert-Phase ($html -match '<html[^>]*\blang="ja"') 'default language'
}
Invoke-Case UI 'EnglishWording' {
    $js=[IO.File]::ReadAllText("$app\www\app.js")
    $block=[regex]::Match($js,'(?s)/\* ---- 英語の文言。.*?/\* ---- 英語の文言おわり \*/').Value
    $known=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach($match in [regex]::Matches($block,"(?m)^    '((?:[^'\\]|\\.)*)':(?:'((?:[^'\\]|\\.)*)'|\()")){
        [void]$known.Add($match.Groups[1].Value.Replace("\'","'").Replace('\n',"`n").Trim())
        Assert-Phase ($match.Groups[2].Value -notmatch '[ぁ-んァ-ヶ一-龯]') "Japanese in English wording $($match.Groups[1].Value)"
    }
    $missing=@(foreach($file in Get-ApplicationWebFiles | Where-Object Extension -eq '.js'){
        $body=[IO.File]::ReadAllText($file.FullName)
        foreach($match in [regex]::Matches($body,"\bt\('((?:[^'\\]|\\.)*)'")){
            $key=$match.Groups[1].Value.Replace("\'","'").Replace('\n',"`n")
            if($key -match '[ぁ-んァ-ヶ一-龯]' -and !$known.Contains($key.Trim())){"$($file.Name): $key"}
        }
    })
    $html=[regex]::Replace([IO.File]::ReadAllText("$app\www\index.html"),'(?s)<!--.*?-->|<svg\b.*?</svg>|<(\w+)[^>]*translate="no"[^>]*>.*?</\1>','')
    $page=@([regex]::Matches($html,'>([^<]+)<') | ForEach-Object {$_.Groups[1].Value})+@([regex]::Matches($html,'\b(?:aria-label|title|placeholder|alt)="([^"]+)"') | ForEach-Object {$_.Groups[1].Value})
    $missing+=@($page | ForEach-Object {[Net.WebUtility]::HtmlDecode($_).Trim()} | Where-Object {$_ -match '[ぁ-んァ-ヶ一-龯]' -and !$known.Contains($_)} | ForEach-Object {"index.html: $_"})
    Write-Host "wording=$($known.Count) missing=$($missing.Count)"
    Assert-Phase ($known.Count -gt 500 -and !$missing.Count) "missing English $(($missing | Select-Object -First 8) -join ' | ')"
}
