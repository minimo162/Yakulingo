# CustomStyles.ps1 — 文体。9 種の用意済みの文体、「簡潔」、利用者が作った文体。
# 保存するのは文体の定義（名前・説明・指示）だけで、訳した文章は保存しない。

# en・ja は訳文がその言語のときの指示（汎用の翻訳指示へ入れる）。file は経理向けの英訳の指示へ添える英語の指示。
$script:YakuStylePresets=@(
    @{id='auto';name='文体お任せ';description='原文の内容、文脈、相手との距離感に合わせて、いちばん自然な文体を選びます。'
        en='原文の内容、読み手、相手との距離感を読み取り、原文と同じ改まり方の自然な英語にする。'
        ja='原文の内容、読み手、相手との距離感を読み取り、原文と同じ改まり方の自然な日本語にする。一つの文章の中では文末の調子をそろえる。'
        file='Match the tone and the level of formality of the source text.'}
    @{id='formal';name='フォーマル';description='礼儀正しく、格式のある丁寧な表現にします。'
        en='礼儀正しく格式のある英語にする。短縮形とくだけた言い方を避け、依頼や断りは丁寧な言い方にする。'
        ja='礼儀正しく格式のある日本語にする。です・ます調を基本とし、尊敬語と謙譲語を正しく使い分ける。'
        file='Use courteous, formal English. Avoid contractions and colloquial wording.'}
    @{id='business';name='ビジネス';description='メールや社内文書に合う、簡潔で礼儀正しく明確な文章にします。'
        en='ビジネスメールや社内文書に合う、簡潔で礼儀正しく明確な英語にする。回りくどい前置きと決まり文句の重ね書きを避ける。'
        ja='ビジネスメールや社内文書に合う、簡潔で礼儀正しく明確な日本語にする。手紙や依頼の文はです・ます調、報告書や表の文は簡潔な常体や体言止めにする。過剰な敬語は使わない。'
        file=''}
    @{id='customer';name='お客様向け';description='お客様に送る文として、配慮の行き届いた柔らかい敬語にします。'
        en='お客様や取引先に送る文として、配慮の行き届いた柔らかく丁寧な英語にする。命令に聞こえる言い方を避け、断りやお願いは和らげる。'
        ja='お客様や取引先に送る文として、配慮の行き届いた柔らかい敬語にする。二重敬語と、命令に聞こえる言い方は避ける。'
        file='Write for customers: warm, considerate and polite English that never sounds like an order.'}
    @{id='casual';name='カジュアル';description='親しい相手に話すような、肩の力の抜けた自然な表現にします。'
        en='親しい同僚や友人に話すような、肩の力の抜けた自然な英語にする。短縮形を使ってよい。失礼な言い方と、分かりにくいスラングは避ける。'
        ja='親しい同僚や友人に話すような、肩の力の抜けた自然な日本語にする。失礼な言い方は避ける。'
        file='Use relaxed, friendly English as if speaking to a close colleague. Contractions are fine.'}
    @{id='social';name='SNS・チャット';description='投稿やチャットに合う、短くテンポのよい口語にします。'
        en='SNS の投稿やチャットに合う、短くテンポのよい口語の英語にする。原文に無い絵文字やハッシュタグは足さない。'
        ja='SNS の投稿やチャットに合う、短くテンポのよい口語の日本語にする。原文に無い絵文字やハッシュタグは足さない。'
        file='Use short, lively conversational English suited to social posts and chat. Do not add emoji or hashtags.'}
    @{id='academic';name='学術・論文';description='客観的で論理的な文体と、分野の専門語を使います。'
        en='論文や研究報告に合う、客観的で論理的な英語にする。主観的な言い方と短縮形を避け、分野の専門語を正しく使う。'
        ja='論文や研究報告に合う、客観的で論理的な日本語にする。「である」調にそろえ、分野の専門語を正しく使う。'
        file='Use objective, logical academic English with precise technical terms. Avoid subjective wording and contractions.'}
    @{id='technical';name='技術文書';description='手順書や仕様書に合う、あいまいさのない正確で簡潔な表現にします。'
        en='手順書や仕様書に合う、あいまいさのない正確で簡潔な英語にする。一つの文では一つの事柄だけを述べ、手順は動詞で始め、用語の表記をそろえる。'
        ja='手順書や仕様書に合う、あいまいさのない正確で簡潔な日本語にする。一つの文では一つの事柄だけを述べ、用語の表記をそろえる。'
        file='Use precise, unambiguous technical English: one idea per sentence, consistent terms, and imperative verbs for steps.'}
    @{id='plain';name='やさしい言葉';description='専門用語や難しい言葉を避け、だれにでも分かる平易な文にします。'
        en='専門用語と難しい単語を避け、短い文とやさしい単語で、だれにでも分かる英語にする。避けられない専門語には短い説明を添えずに、いちばん平易な語を選ぶ。'
        ja='専門用語と難しい漢字を避け、短い文で、だれにでも分かる日本語にする。避けられない専門語は、いちばん平易な語を選ぶ。'
        file='Use plain English: short sentences and everyday words that anyone can understand.'}
)
# 表・枠向けの「簡潔」と、経営会議資料向けの従来の文体。どちらも 9 種とは分けて扱う。
$script:YakuStyleExtras=@(
    @{id='brief';name='簡潔（表・枠向け）';description='表や図形の狭い枠に収まるよう、意味を落とさず短くします。'
        en='表や図形の狭い枠に入れる文として、意味を落とさずできるだけ短い英語にする。見出しは名詞句にし、用語集にある略語や一般的な略語を使ってよい。'
        ja='表や図形の狭い枠に入れる文として、意味を落とさずできるだけ短い日本語にする。体言止めを使ってよい。'
        file='Keep every item as short as possible without losing meaning: noun phrases for labels, concise clauses for sentences. Glossary abbreviations and standard business abbreviations are allowed.'}
    @{id='full';name='経営会議資料';description='社内の正式な報告資料にふさわしい、改まった文体にします。'
        en='経営会議や社内報告の正式な資料にふさわしい、改まった英語にする。見出しは名詞句、本文は完全な文にする。'
        ja='経営会議や社内報告の正式な資料にふさわしい、簡潔な常体の日本語にする。見出しは体言止めにする。'
        file=''}
)
$script:YakuCustomStyleLimit=50

function Read-YakuCustomStyles {
    # 壊れたファイルは上書きせず、読めた分も使わない。Bad が真の間は追加・変更を断る。
    $file=Join-Path (Get-YakuDataDir) 'custom_styles.json'
    $result=@{Items=@();Bad=$false}
    if(![IO.File]::Exists($file)){return $result}
    try{
        $record=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($file)) -ErrorAction Stop
        if($record -isnot [pscustomobject] -or !$record.PSObject.Properties['styles']){throw 'invalid_styles'}
        $seen=@{}
        $result.Items=@(foreach($entry in @($record.styles)){
            foreach($key in 'id','name','description','instruction'){
                if($entry -isnot [pscustomobject] -or !$entry.PSObject.Properties[$key] -or $entry.$key -isnot [string]){throw 'invalid_styles'}
            }
            if($entry.id -cnotmatch '\Acustom:[a-f0-9]{12}\z' -or $seen.ContainsKey($entry.id)){throw 'invalid_styles'}
            $seen[$entry.id]=$true
            [pscustomobject]@{id=$entry.id;name=$entry.name;description=$entry.description;instruction=$entry.instruction}
        })
    }catch{
        $result.Items=@()
        $result.Bad=$true
    }
    $result
}
function Get-YakuStyleCatalog {
    # GET /api/styles の応答。
    $stored=Read-YakuCustomStyles
    $view={param($s) @{id=$s.id;name=$s.name;description=$s.description}}
    @{
        presets=@($script:YakuStylePresets | ForEach-Object {& $view $_})
        brief=& $view $script:YakuStyleExtras[0]
        custom=@($stored.Items)
        notice=$(if($stored.Bad){'custom_styles_unreadable'}else{''})
    }
}
function Set-YakuCustomStyle([ValidateSet('POST','PUT','DELETE')][string]$Method,$Body){
    # 追加・変更・削除。戻り値は対象の文体の id。
    if($Body -isnot [pscustomobject]){throw 'invalid_style'}
    $read={param($key) if($Body.PSObject.Properties[$key]){if($Body.$key -isnot [string]){throw 'invalid_style'};$Body.$key.Trim()}else{''}}
    $stored=Read-YakuCustomStyles
    if($stored.Bad){throw 'style_locked'}
    $id=& $read id
    $name=& $read name
    $description=& $read description
    $instruction=(& $read instruction).Replace("`r`n","`n").Replace("`r","`n")
    $old=$null
    if($Method -ne 'POST'){
        $old=$stored.Items | Where-Object {$_.id -ceq $id}
        if(!$old){throw 'style_not_found'}
    }
    if($Method -eq 'DELETE'){$items=@($stored.Items | Where-Object {$_.id -cne $id})}
    else{
        if(!$name -or $name.Length -gt 40 -or $name -match '[\x00-\x1f]' -or $description.Length -gt 200 -or $description -match '[\x00-\x1f]' -or
            !$instruction -or $instruction.Length -gt 1000 -or $instruction -match '[\x00-\x09\x0b-\x1f]'){throw 'invalid_style'}
        $names=@($script:YakuStylePresets+$script:YakuStyleExtras | ForEach-Object {$_.name})+@($stored.Items | Where-Object {$_.id -cne $id} | ForEach-Object {$_.name})
        if($names -contains $name){throw 'style_conflict'}
        if($Method -eq 'POST'){
            if($stored.Items.Count -ge $script:YakuCustomStyleLimit){throw 'style_limit'}
            $id='custom:'+[guid]::NewGuid().ToString('N').Substring(0,12)
        }
        $new=[pscustomobject]@{id=$id;name=$name;description=$description;instruction=$instruction}
        $items=if($old){@($stored.Items | ForEach-Object {if($_.id -ceq $id){$new}else{$_}})}else{@($stored.Items)+$new}
    }
    Save-YakuData custom_styles.json (ConvertTo-Json -InputObject @{styles=@($items)} -Depth 4 -Compress)
    $id
}
function Resolve-YakuStyle([string]$Style){
    # 文体の id から定義を引く。知らない id は style_not_found。
    if($Style -clike 'custom:*'){
        $found=(Read-YakuCustomStyles).Items | Where-Object {$_.id -ceq $Style}
        if(!$found){throw 'style_not_found'}
        # 指示は 1 行にし、入力欄で消える記号を外す。分量の数字は語に直し、残る数字は伏せる。
        $text=[regex]::Replace($found.instruction,'(?m)^[ \t]*(?:[-*+]|#{1,6}|>)[ \t]+','') -replace '[`*]','' -replace '\n+',' '
        $text=ConvertTo-YakuSafeContext (ConvertTo-YakuCountWords $text)
        return @{id=$found.id;name=$found.name;en=$text;ja=$text;file="Follow this writing style given by the user: $text"}
    }
    $found=$script:YakuStylePresets+$script:YakuStyleExtras | Where-Object {$_.id -ceq $Style}
    if(!$found){throw 'style_not_found'}
    $found
}
function Get-YakuFileStyleRule([string]$Style,[string]$Direction){
    # 表計算の翻訳（経理向けの指示）に添える文体の指示。標準の文体では何も足さない。
    $found=Resolve-YakuStyle $Style
    if(!$found.file){return ''}
    if($Direction -eq 'en_to_ja'){return "文体の指定（ルール 4 の調子より優先し、ルール 1〜3 は必ず守る）：$($found.ja)"}
    "Writing style for this request (it takes priority over the tone described above; rules 1 to 3 still apply): $($found.file)"
}

function ConvertTo-YakuTheme($Value,$Id){
    if($Value -isnot [pscustomobject] -or $Id -isnot [string] -or $Id -cnotmatch '\Acustom:[a-f0-9]{12}\z'){throw 'invalid_theme'}
    foreach($key in 'name','hue','accentHue','surface'){
        if(!$Value.PSObject.Properties[$key]){throw 'invalid_theme'}
    }
    foreach($angle in $Value.hue,$Value.accentHue){
        if(($angle -isnot [int] -and $angle -isnot [double]) -or !($angle -ge 0 -and $angle -le 360)){throw 'invalid_theme'}
    }
    if($Value.name -isnot [string] -or !$Value.name.Trim() -or $Value.name.Length -gt 40 -or $Value.name -match '[\x00-\x1f]' -or
        $Value.surface -isnot [string] -or $Value.surface -cnotin 'neutral','tinted','vivid'){throw 'invalid_theme'}
    [pscustomobject]@{id=$Id;name=$Value.name.Trim();hue=$Value.hue;accentHue=$Value.accentHue;surface=$Value.surface}
}
function Invoke-YakuThemes($Method,$Body,$AppRoot){
    $file=Join-Path (Get-YakuDataDir) 'custom_themes.json'
    $items=[Collections.Generic.List[object]]::new()
    if([IO.File]::Exists($file)){
        try{
            $data=[IO.File]::ReadAllText($file)|ConvertFrom-Json -ErrorAction Stop
            if($data.themes -isnot [array] -or $data.themes.Count -gt 20){throw 'invalid_theme'}
            $ids=@{}
            foreach($theme in $data.themes){
                $items.Add((ConvertTo-YakuTheme $theme $theme.id))
                $ids.Add($theme.id,$true)
            }
        }catch{throw 'theme_locked'}
    }
    $catalog=@{themes=$items}
    if($Method -eq 'GET'){return $catalog}
    if($Body -isnot [pscustomobject]){throw 'invalid_theme'}
    if($Method -eq 'POST'){
        if($items.Count -ge 20){throw 'theme_limit'}
        $id='custom:'+[guid]::NewGuid().ToString('N').Substring(0,12)
        $items.Add((ConvertTo-YakuTheme $Body $id))
    }else{
        if(!$Body.PSObject.Properties['id'] -or $Body.id -isnot [string]){throw 'invalid_theme'}
        $id=$Body.id
        $index=0
        while($index -lt $items.Count -and $items[$index].id -cne $id){$index++}
        if($index -eq $items.Count){throw 'theme_not_found'}
        if($Method -eq 'PUT'){$items[$index]=ConvertTo-YakuTheme $Body $id}
        elseif($Method -eq 'DELETE'){
            if((Get-YakuSettings $AppRoot $null).preset -ceq $id){$null=Get-YakuSettings $AppRoot ([pscustomobject]@{preset='space'})}
            $items.RemoveAt($index)
        }else{throw 'invalid_theme'}
    }
    Save-YakuData custom_themes.json (ConvertTo-Json -InputObject $catalog -Depth 4 -Compress)
    $catalog.id=$id
    $catalog
}
