# TextFilePipeline.ps1 — テキスト・Markdown・JSON・HTML・XML・字幕（SRT・VTT）の翻訳。
# 訳す文だけを取り出し、記法・タグ・キー・時刻・コード・URL はそのまま残して、訳文を元の場所へ差し戻す。

# 取り出した文の場所に置く目印（私用領域の文字なので、外部へは送られない）。
$script:YakuSlot=[string][char]0xE000+'{0}'+[string][char]0xE001
$script:YakuSlotPattern='\uE000(\d+)\uE001'
$script:YakuInlineTags='a','abbr','b','bdi','bdo','big','cite','del','dfn','em','font','i','ins','label','mark','q','s','small','span','strike','strong','sub','sup','time','tt','u'
$script:YakuVoidTags='img','wbr','input'

# ---- 文字コード
function Read-YakuTextBytes([byte[]]$Bytes,[string]$Extension=''){
    # BOM、文書に書かれた文字コード、UTF-8、Shift_JIS の順に確かめる。
    foreach($encoding in [Text.UTF8Encoding]::new($true,$true),[Text.UnicodeEncoding]::new($false,$true,$true),[Text.UnicodeEncoding]::new($true,$true,$true)){
        $mark=$encoding.GetPreamble()
        if($Bytes.Length -ge $mark.Length -and [BitConverter]::ToString($Bytes,0,$mark.Length) -eq [BitConverter]::ToString($mark)){
            return @{Text=$encoding.GetString($Bytes,$mark.Length,$Bytes.Length-$mark.Length);Encoding=$encoding}
        }
    }
    $names=@('utf-8','shift_jis')
    if($Extension -in '.html','.htm','.xml'){
        $head=[Text.Encoding]::ASCII.GetString($Bytes,0,[Math]::Min(2048,$Bytes.Length))
        $declared=[regex]::Match($head,'(?i)(?:<\?xml[^>]*?encoding|<meta[^>]*?charset)\s*=\s*["'']?\s*([a-z0-9_.:-]+)').Groups[1].Value
        # 宣言を 1 バイト文字として読めたのだから、UTF-16 と書いてあっても中身は違う（.NET が書き出す XML に多い）。
        if($declared -and $declared -notmatch '\A(?:utf-?(?:16|32)|unicode)'){$names=@($declared)+$names}
    }
    foreach($name in $names){
        try{
            $encoding=if($name -match '\Autf-?8\z'){[Text.UTF8Encoding]::new($false,$true)}else{[Text.Encoding]::GetEncoding($name,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)}
            $text=$encoding.GetString($Bytes)
            if(!$text.Contains([string][char]0)){return @{Text=$text;Encoding=$encoding}}
        }catch [ArgumentException]{continue}
    }
    throw 'invalid_text_file'
}
function ConvertTo-YakuTextBytes([string]$Text,$Encoding,[string]$Kind){
    # 元の文字コードで書く。入らない文字は、HTML・XML は文字参照、JSON は \u 表記にし、ほかの形式は UTF-8（BOM つき）で書く。
    $wide=$false
    $fits={param($value) try{$null=$Encoding.GetByteCount($value);$true}catch [Text.EncoderFallbackException]{$false}}
    if($Kind -in 'text','md','subtitle' -and !(& $fits $Text)){
        foreach($pair in @([string][char]0x2014,'-'),@([string][char]0x2013,'-'),@([string][char]0x25AA,'・'),@([string][char]0x2022,'・'),@([string][char]0xA0,' ')){if(!(& $fits $pair[0])){$Text=$Text.Replace($pair[0],$pair[1])}}
    }
    try{$body=$Encoding.GetBytes($Text)}
    catch [Text.EncoderFallbackException]{
        if($Kind -in 'html','xml','json'){
            $known=@{}
            $safe=[regex]::Replace($Text,'[\uD800-\uDBFF][\uDC00-\uDFFF]|[^\x00-\x7F]',{
                param($m)
                if(!$known.ContainsKey($m.Value)){
                    $known[$m.Value]=if(& $fits $m.Value){$m.Value}
                        elseif($Kind -eq 'json'){-join @($m.Value.ToCharArray() | ForEach-Object {'\u{0:x4}' -f [int]$_})}
                        else{'&#x{0:X};' -f [char]::ConvertToUtf32($m.Value,0)}
                }
                $known[$m.Value]
            })
            $body=$Encoding.GetBytes($safe)
        }else{
            $wide=$true
            $Encoding=[Text.UTF8Encoding]::new($true)
            $body=$Encoding.GetBytes($Text)
        }
    }
    $mark=$Encoding.GetPreamble()
    $bytes=[byte[]]::new($mark.Length+$body.Length)
    [Buffer]::BlockCopy($mark,0,$bytes,0,$mark.Length)
    [Buffer]::BlockCopy($body,0,$bytes,$mark.Length,$body.Length)
    @{Bytes=$bytes;Wide=$wide}
}

# ---- 訳す文の取り出し
function Test-YakuWorthTranslating([string]$Text,$Direction,[bool]$Strict){
    $plain=[regex]::Replace($Text,'⟪/?s\d+⟫|\[\[K\d+\]\]','')
    if($Direction -eq 'ja_to_en'){return Test-YakuHasJapanese $plain}
    if($plain -notmatch '[A-Za-z]{2,}'){return $false}
    if(!$Strict){return $true}
    # JSON と XML の英語は、識別子や設定値を訳さないよう、文らしい値と、先頭が大文字の 1 語だけを対象にする。
    $word=$plain.Trim()
    if($word -match '\s'){return $word -match '[A-Za-z]{2,}[^A-Za-z]+[A-Za-z]+' -and $word -notmatch '\A(?:[A-Za-z]:\\|/)|[;{}]\s*\z'}
    $word -cmatch '\A[A-Z][a-z]{2,}[.!?…]*\z'
}
function ConvertTo-YakuEncodedText([string]$Text,$Doc,[string]$Encode){
    # 訳文を、差し戻す場所の書き方に合わせる。
    if(!$Text){return ''}
    switch($Encode){
        'html' {return $Text.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;').Replace([string][char]0xA0,$(if($Doc.kind -eq 'html'){'&nbsp;'}else{'&#160;'}))}
        'attr' {return (ConvertTo-YakuEncodedText $Text $Doc html).Replace('"','&quot;').Replace("'",'&#39;')}
        'cdata' {return $Text.Replace(']]>',']]]]><![CDATA[>')}
        'cell' {return $Text.Replace('|','\|')}
        'json' {
            $safe=$Text.Replace('\','\\').Replace('"','\"').Replace("`n",'\n').Replace("`r",'\r').Replace("`t",'\t')
            $outside=if($Doc.ascii){'[^\x20-\x7E]'}else{'[\x00-\x1F]'}
            if($safe -notmatch $outside){return $safe}
            return [regex]::Replace($safe,$outside,{param($m) '\u{0:x4}' -f [int][char]$m.Value})
        }
    }
    $Text
}
function Get-YakuInlineEvents([string]$Text,[string]$Kind){
    # 文の中の書式の対（open・close）と、訳さずに残す部分（void）を見分ける。
    $keep='https?://[^\s<>"、。，．）」』】]+|[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+'
    $tag='(?<tag></?[A-Za-z][^<>]*>)'
    $pattern=switch($Kind){
        'md' {'(?<void>(?<q>`+)(?!`).+?(?<!`)\k<q>(?!`)|!\[[^\]\r\n]*\]\([^)\r\n]*\)|\[\^[^\]\r\n]+\]|<https?://[^>\s]+>|'+$keep+')|(?<link>\[(?<in>[^\[\]\r\n]+)\](?<c>\([^()\r\n]*(?:\([^()\r\n]*\)[^()\r\n]*)*\)|\[[^\[\]\r\n]*\]))|(?<o>\*\*|__|~~)(?=\S)(?<in>[^\r\n]+?)(?<=\S)\k<o>|(?<![\w*])(?<o>\*)(?=[^\s*])(?<in>[^*\r\n]+?)(?<=\S)\k<o>(?![\w*])|(?<!\w)(?<o>_)(?=[^\s_])(?<in>[^_\r\n]+?)(?<=\S)\k<o>(?!\w)|'+$tag}
        'code' {'(?<void>\{\{[^{}\r\n]*\}\}|\$\{[^{}\r\n]*\}|\{[\w.,\-]*\}|(?<!\d)%(?:\d+\$)?(?:\.\d+)?[sdif@](?![A-Za-z])|'+$keep+')|'+$tag}
        'subtitle' {'(?<void>\{\\[^{}\r\n]*\}|&[A-Za-z]+;|<\d[\d:.]*>|'+$keep+')|'+$tag}
        default {"(?<void>$keep)"}
    }
    $at=0
    foreach($m in [regex]::Matches($Text,$pattern)){
        if($m.Index -gt $at){@{k='text';t=$Text.Substring($at,$m.Index-$at)}}
        $at=$m.Index+$m.Length
        if($m.Groups['tag'].Success){
            $name=[regex]::Match($m.Value,'[A-Za-z][\w-]*').Value.ToLowerInvariant()
            if($m.Value[1] -eq '/'){@{k='close';s=$m.Value;n=$name}}
            elseif($name -eq 'br' -or $name -in $script:YakuVoidTags -or $m.Value.EndsWith('/>')){@{k='void';s=$m.Value}}
            else{@{k='open';s=$m.Value;n=$name}}
        }elseif($m.Groups['in'].Success){
            $open,$close=if($m.Groups['link'].Success){'[',(']'+$m.Groups['c'].Value)}else{$m.Groups['o'].Value,$m.Groups['o'].Value}
            @{k='open';s=$open;n=$close}
            Get-YakuInlineEvents $m.Groups['in'].Value $Kind
            @{k='close';s=$close;n=$close}
        }else{@{k='void';s=$m.Value}}
    }
    if($at -lt $Text.Length){@{k='text';t=$Text.Substring($at)}}
}
function Get-YakuEventSource($Event,$Doc,[string]$Encode){
    # 訳さずに元のまま書くときの文字列。
    if($Event.k -eq 'text'){if($Event.ContainsKey('s')){return $Event.s};return ConvertTo-YakuEncodedText $Event.t $Doc $Encode}
    if($Encode -eq 'json'){return ConvertTo-YakuEncodedText $Event.s $Doc json}
    $Event.s
}
function Add-YakuSegment($Doc,[object[]]$Events,[string]$Encode){
    # 続いた文と書式を、訳す 1 項目にまとめ、訳文で置き換える目印を返す。
    # いちばん外側の書式の対は ⟪s1⟫…⟪/s1⟫、画像・URL・内側の書式は [[K1]] の形で運び、訳文の中で元の書き方へ戻す。
    $source={param($first,$last) -join @(for($n=$first;$n -le $last;$n++){Get-YakuEventSource $Events[$n] $Doc $Encode})}
    $from=0
    $to=$Events.Count-1
    $match=@{}
    $stack=[Collections.Generic.Stack[int]]::new()
    for($i=0;$i -le $to;$i++){
        if($Events[$i].k -eq 'open'){$stack.Push($i)}
        elseif($Events[$i].k -eq 'close' -and @($stack | Where-Object {$Events[$_].n -eq $Events[$i].n}).Count){
            while($Events[$stack.Peek()].n -ne $Events[$i].n){[void]$stack.Pop()}
            $match[$stack.Peek()]=$i
            $match[$i]=$stack.Pop()
        }
    }
    # 両端の書式・画像・空白は、訳す文の外へ出す。
    $quiet={param($n) if($Events[$n].k -eq 'text'){!$Events[$n].t.Trim()}else{!$match.ContainsKey($n)}}
    for(;;){
        if($from -le $to -and (& $quiet $from)){$from++}
        elseif($from -le $to -and (& $quiet $to)){$to--}
        elseif($from -lt $to -and $match[$from] -eq $to){$from++;$to--}
        else{break}
    }
    if($from -gt $to){return & $source 0 ($Events.Count-1)}
    $raw=@{}
    $pairs=@{}
    $keys=@{}
    $text=[Text.StringBuilder]::new()
    $ids=[Collections.Generic.List[string]]::new()
    $breaks=[Collections.Generic.List[string]]::new()
    $end=-1
    $skip=-1
    for($i=$from;$i -le $to;$i++){
        $event=$Events[$i]
        if($i -le $skip){continue}
        if($event.k -eq 'text'){[void]$text.Append($event.t);continue}
        if($event.k -eq 'br'){[void]$text.Append("`n");$breaks.Add($event.s);continue}
        if($i -eq $end){
            [void]$text.Append('⟪/'+$ids[$ids.Count-1]+'⟫')
            $skip=$outer
            $end=-1
            continue
        }
        if($event.k -ne 'open' -or !$match.ContainsKey($i) -or $end -ge 0){
            $key='[[K'+($raw.Count+1)+']]'
            $raw[$key]=Get-YakuEventSource $event $Doc $Encode
            [void]$text.Append($key)
            if($event.k -eq 'open'){$keys[$i]=$key}
            elseif($match.ContainsKey($i)){$pairs[$key]=$keys[$match[$i]]}
            continue
        }
        # 隙間なく重なった書式（<a><b>…</b></a>）は 1 組にまとめる。
        $outer=$match[$i]
        $end=$outer
        $open=Get-YakuEventSource $event $Doc $Encode
        $close=Get-YakuEventSource $Events[$end] $Doc $Encode
        while($Events[$i+1].k -eq 'open' -and $match[$i+1] -eq $end-1){
            $i++
            $end--
            $open+=Get-YakuEventSource $Events[$i] $Doc $Encode
            $close=(Get-YakuEventSource $Events[$end] $Doc $Encode)+$close
        }
        $id='s'+($ids.Count+1)
        $ids.Add($id)
        $raw["⟪$id⟫"]=$open
        $raw["⟪/$id⟫"]=$close
        $pairs["⟪/$id⟫"]="⟪$id⟫"
        [void]$text.Append("⟪$id⟫")
    }
    if($raw.Count -gt 24){
        # 印が多すぎる行（目次など）は、文の部分ごとに分けて訳す。
        return -join @(foreach($event in $Events){if($event.k -eq 'text'){Add-YakuSegment $Doc @($event) $Encode}else{Get-YakuEventSource $event $Doc $Encode}})
    }
    $whole=$text.ToString()
    if(!(Test-YakuWorthTranslating $whole $Doc.direction $Doc.strict)){return & $source 0 ($Events.Count-1)}
    $body=$whole.Trim()
    $at=$whole.IndexOf($body,[StringComparison]::Ordinal)
    $lead=$whole.Substring(0,$at)
    # 和文の字下げは、英文では付けない。
    if($Doc.direction -eq 'ja_to_en'){$lead=$lead.Replace('　','')}
    $slots=foreach($chunk in $(if($raw.Count){[pscustomobject]@{text=$body;after=''}}else{Split-YakuLongText $body})){
        $Doc.segments.Add(@{text=$chunk.text;ids=$ids.ToArray();raw=$raw;pairs=$pairs;breaks=$breaks.ToArray();encode=$Encode})
        ($script:YakuSlot -f ($Doc.segments.Count-1))+(ConvertTo-YakuEncodedText $chunk.after.Replace("`n",$Doc.eol) $Doc $Encode)
    }
    (& $source 0 ($from-1))+(ConvertTo-YakuEncodedText $lead $Doc $Encode)+(-join @($slots))+(ConvertTo-YakuEncodedText $whole.Substring($at+$body.Length) $Doc $Encode)+(& $source ($to+1) ($Events.Count-1))
}
function Test-YakuMarkNesting([string[]]$Pieces,[hashtable]$Pairs){
    # 書式の始まりと終わりが、交差せずに並んでいるか。Pairs は「終わりの印 → 始まりの印」。
    $stack=[Collections.Generic.Stack[string]]::new()
    foreach($piece in $Pieces){
        if($Pairs.ContainsKey($piece)){if(!$stack.Count -or $stack.Pop() -cne $Pairs[$piece]){return $false}}
        elseif($Pairs.Values -ccontains $piece){$stack.Push($piece)}
    }
    !$stack.Count
}
function Format-YakuSegment($Segment,[string]$Value,$Doc){
    # 訳文を、書式・URL・改行を元の書き方に戻しながら組み立てる。書式の前後が入れ替わっていたら、内側の書式だけを外す。
    # 書式の内側の端に付いた空白は、外側へ出す（** 語 ** は太字にならない）。
    $Value=[regex]::Replace([regex]::Replace($Value.Replace("`r`n","`n").Replace("`r","`n"),' *(⟪s\d+⟫) +',' $1'),' +(⟪/s\d+⟫) *','$1 ').Trim(' ')
    $pieces=@([regex]::Split($Value,'(⟪/?s\d+⟫|\[\[K\d+\]\]|\n)') | Where-Object {$_ -ne ''})
    if($Segment.pairs.Count -and !(Test-YakuMarkNesting $pieces $Segment.pairs)){
        $inner=@($Segment.pairs.Keys)+@($Segment.pairs.Values) | Where-Object {$_[0] -eq '['}
        $pieces=@($pieces | Where-Object {$_ -cnotin $inner})
    }
    $out=[Text.StringBuilder]::new()
    $break=0
    foreach($piece in $pieces){
        if($Segment.raw.ContainsKey($piece)){[void]$out.Append($Segment.raw[$piece])}
        elseif($piece -eq "`n"){
            if($break -lt $Segment.breaks.Count){[void]$out.Append($Segment.breaks[$break]);$break++}
            elseif($Segment.encode -in 'html','attr','cell'){[void]$out.Append(' ')}
            elseif($Segment.encode -eq 'json'){[void]$out.Append('\n')}
            else{[void]$out.Append($Doc.eol)}
        }else{[void]$out.Append((ConvertTo-YakuEncodedText $piece $Doc $Segment.encode))}
    }
    $out.ToString()
}
function Get-YakuLines([string]$Text){
    foreach($m in [regex]::Matches($Text,'(?<line>[^\r\n]*)(?<eol>\r\n|\r|\n)|(?<line>[^\r\n]+)\z')){[pscustomobject]@{text=$m.Groups['line'].Value;eol=$m.Groups['eol'].Value}}
}
function ConvertTo-YakuLineMark([string]$Mark,$Direction){
    # 行頭の印。英訳では、日本語の記号を英文の記号にそろえる。
    if($Direction -ne 'ja_to_en'){return $Mark}
    $out=ConvertTo-YakuEnglishTypography (ConvertTo-YakuMaskNormalizedText $Mark)
    $out=$out.Replace('※','* ').Replace('▪','-')
    if($out -match '\S\z'){$out+' '}else{$out}
}

# ---- 形式ごとの取り出し
function Split-YakuPlainText($Doc,[string]$Text){
    # 空行で区切った段落と、箇条書きの 1 項目を、訳す単位にする。
    $out=[Text.StringBuilder]::new()
    $run=[Collections.Generic.List[string]]::new()
    $eol=''
    foreach($line in @(Get-YakuLines $Text)+[pscustomobject]@{text='';eol=''}){
        $mark=[regex]::Match($line.text,'\A\s*(?:[-*+•●○■□◆◇▪・※][ \t　]*|(?:\d{1,3}[.)．）]|[（(]\d{1,3}[)）]|[①-⑳])[ \t　]*(?!\d))(?=\S)').Value
        if($run.Count -and ($mark -or !$line.text.Trim())){
            [void]$out.Append((Add-YakuSegment $Doc @(Get-YakuInlineEvents ($run -join "`n") plain) plain)).Append($eol)
            $run.Clear()
        }
        if(!$line.text.Trim()){[void]$out.Append($line.text).Append($line.eol);continue}
        if($mark){[void]$out.Append((ConvertTo-YakuLineMark $mark $Doc.direction))}
        $run.Add($line.text.Substring($mark.Length))
        $eol=$line.eol
    }
    $out.ToString()
}
function Split-YakuMarkdown($Doc,[string]$Text){
    $out=[Text.StringBuilder]::new()
    $run=[Collections.Generic.List[string]]::new()
    $eol=''
    $fence=''
    $front=$false
    $list=$false
    $blank=$true
    $index=0
    $flush={if($run.Count){[void]$out.Append((Add-YakuSegment $Doc @(Get-YakuInlineEvents ($run -join "`n") md) plain)).Append($eol);$run.Clear()}}
    $single={param($s,$encode) Add-YakuSegment $Doc @(Get-YakuInlineEvents $s md) $encode}
    foreach($line in @(Get-YakuLines $Text)){
        $body=$line.text
        $index++
        $literal=$false
        if($fence){
            $literal=$true
            if($body.Trim() -match '\A(`{3,}|~{3,})\z' -and $body.Trim().StartsWith($fence)){$fence=''}
        }elseif($index -eq 1 -and $body -match '\A---\s*\z'){$front=$true;$literal=$true}
        elseif($front){
            $literal=$true
            if($body -match '\A(?:---|\.\.\.)\s*\z'){$front=$false}
            elseif($body -match '\A(\s*(?:title|subtitle|description|summary|caption)\s*:\s*)(["'']?)(.+?)(\2\s*)\z'){
                [void]$out.Append($Matches[1]+$Matches[2]+(& $single $Matches[3] cell).Replace('\|','|')+$Matches[4]+$line.eol)
                continue
            }
        }elseif($body -match '\A\s*(`{3,}|~{3,})'){$fence=$Matches[1];$literal=$true}
        elseif(!$body.Trim()){& $flush;[void]$out.Append($body+$line.eol);$blank=$true;continue}
        elseif($body -match '\A\s*(?:(?:[-*_]\s*){3,}|=+|-+)\z' -or $body -match '\A\s*\[[^\]]+\]:\s*\S' -or $body -match '\A\s*<!--.*-->\s*\z' -or
            $body -match '\A\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)*\|?\s*\z' -or ($blank -and !$list -and $body -match '\A(?: {4}|\t)')){$literal=$true}
        $blank=$false
        if($literal){& $flush;[void]$out.Append($body+$line.eol);continue}
        if($body -match '\A\s*\|'){
            & $flush
            foreach($cell in [regex]::Split($body,'((?<!\\)\|)')){[void]$out.Append($(if($cell -eq '|'){$cell}else{& $single $cell.Replace('\|','|') cell}))}
            [void]$out.Append($line.eol)
            continue
        }
        if($body -match '\A(\s{0,3}#{1,6}\s+)(.+?)(\s+#+\s*|\s*)\z'){
            & $flush
            $list=$false
            $heading=$Matches[1],$Matches[2],$Matches[3]
            [void]$out.Append($heading[0]+(& $single $heading[1] plain)+$heading[2]+$line.eol)
            continue
        }
        $mark=[regex]::Match($body,'\A\s*(?:>[ \t]?)*[ \t]*(?:(?:[-*+]|\d{1,9}[.)])[ \t]+(?:\[[ xX]\][ \t]+)?)?').Value
        if($mark.Trim()){
            & $flush
            $list=$mark.TrimStart()[0] -ne '>'
            [void]$out.Append($mark)
            if($mark.Length -eq $body.Length){[void]$out.Append($line.eol);continue}
        }elseif($run.Count -eq 0){
            if(!$mark){$list=$false}
            [void]$out.Append($mark)
        }
        $run.Add($(if($mark.Trim() -or !$run.Count){$body.Substring($mark.Length)}else{$body.Trim()}))
        $eol=$line.eol
    }
    & $flush
    $out.ToString()
}
function Split-YakuJson($Doc,[string]$Text){
    # 日本語などを \u 表記で書いてあるファイルには、訳文も同じ表記で書く。
    $Doc.ascii=$Text -notmatch '[^\x00-\x7F]' -and $Text -match '\\u[0-9a-fA-F]{4}'
    [regex]::Replace($Text,'"((?:[^"\\\r\n]|\\.)*)"(\s*:)?',{
        param($m)
        if($m.Groups[2].Success){return $m.Value}
        $value=[regex]::Replace($m.Groups[1].Value,'\\(?:u([0-9a-fA-F]{4})|(.))',{
            param($e)
            if($e.Groups[1].Success){return [string][char][Convert]::ToInt32($e.Groups[1].Value,16)}
            switch -CaseSensitive ($e.Groups[2].Value){'n'{"`n"} 'r'{"`r"} 't'{"`t"} 'b'{"`b"} 'f'{"`f"} default{$e.Groups[2].Value}}
        }).Replace("`r`n","`n")
        if(!(Test-YakuWorthTranslating $value $Doc.direction $true)){return $m.Value}
        '"'+(Add-YakuSegment $Doc @(Get-YakuInlineEvents $value code) json)+'"'
    })
}
function Protect-YakuAttributes($Doc,[string]$Tag){
    # 画面に出る属性（代替文字列・入力欄の説明など）も訳す。ページの言語も訳文の言語へ直す。
    $names='alt|title|placeholder|aria-label'
    if($Tag -match '(?i)\A<meta\b' -and $Tag -match '(?i)\b(?:name|property)\s*=\s*["'']?(?:description|og:title|og:description|twitter:title|twitter:description)\b'){$names='content'}
    if($Tag -match '(?i)\A<html\b'){$Tag=[regex]::Replace($Tag,'(?i)(\s(?:xml:)?lang\s*=\s*["''])[a-z-]+(["''])','${1}'+$(if($Doc.direction -eq 'ja_to_en'){'en'}else{'ja'})+'$2')}
    [regex]::Replace($Tag,"(?i)(\s(?:$names)\s*=\s*)(?:`"([^`"]*)`"|'([^']*)')",{
        param($m)
        $quote=$m.Value.Substring($m.Value.Length-1)
        $value=[Net.WebUtility]::HtmlDecode($m.Groups[2].Value+$m.Groups[3].Value)
        if(!(Test-YakuWorthTranslating $value $Doc.direction $false)){return $m.Value}
        $m.Groups[1].Value+$quote+(Add-YakuSegment $Doc @(@{k='text';t=[regex]::Replace($value,'\s+',' ')}) attr)+$quote
    })
}
function Split-YakuHtml($Doc,[string]$Text){
    $pattern='(?is)(?<note><!--.*?-->|<!\[CDATA\[.*?\]\]>|<![^>]*>|<\?.*?\?>)|(?<raw><(?<name>script|style|pre|textarea|noscript|template)\b[^>]*>.*?</\k<name>\s*>)|(?<code><(?<name>code|kbd|samp|var|svg|math)\b[^>]*>.*?</\k<name>\s*>)|(?<tag></?[a-z](?:[^<>"'']|"[^"]*"|''[^'']*'')*>)|(?<text>[^<]+|<)'
    $out=[Text.StringBuilder]::new()
    $events=[Collections.Generic.List[object]]::new()
    $flush={if($events.Count){[void]$out.Append((Add-YakuSegment $Doc $events.ToArray() html));$events.Clear()}}
    foreach($m in [regex]::Matches($Text,$pattern)){
        if($m.Groups['text'].Success){
            # ソースの改行と字下げは空白 1 つと同じ。日本語どうしの間では詰める。
            $plain=[regex]::Replace([Net.WebUtility]::HtmlDecode($m.Value),'(?<=[぀-ヿ㐀-䶿一-鿿、。])[ \t]*[\r\n][ \t\r\n]*(?=[぀-ヿ㐀-䶿一-鿿])','')
            $events.Add(@{k='text';s=$m.Value;t=[regex]::Replace($plain,'[ \t\r\n]+',' ')})
        }elseif($m.Groups['code'].Success){$events.Add(@{k='void';s=$m.Value})}
        elseif($m.Groups['tag'].Success){
            $name=[regex]::Match($m.Value,'[A-Za-z][\w:-]*').Value.ToLowerInvariant()
            $tag=if($m.Value[1] -eq '/'){$m.Value}else{Protect-YakuAttributes $Doc $m.Value}
            if($name -eq 'br'){$events.Add(@{k='br';s=$tag})}
            elseif($name -in $script:YakuVoidTags){$events.Add(@{k='void';s=$tag})}
            elseif($name -in $script:YakuInlineTags){$events.Add(@{k=$(if($m.Value[1] -eq '/'){'close'}else{'open'});s=$tag;n=$name})}
            else{& $flush;[void]$out.Append($tag)}
        }elseif($m.Groups['note'].Success -and $m.Value.StartsWith('<!--') -and $events.Count){$events.Add(@{k='void';s=$m.Value})}
        else{& $flush;[void]$out.Append($m.Value)}
    }
    & $flush
    $out.ToString()
}
function Split-YakuXml($Doc,[string]$Text){
    [regex]::Replace($Text,'(?s)<!--.*?-->|<!\[CDATA\[(?<cdata>.*?)\]\]>|<![^>]*>|<\?.*?\?>|</?[^\s<>/!?](?:[^<>"'']|"[^"]*"|''[^'']*'')*>|(?<text>[^<]+)',{
        param($m)
        if($m.Groups['text'].Success){
            $value=[Net.WebUtility]::HtmlDecode($m.Value)
            if(!(Test-YakuWorthTranslating $value $Doc.direction $true)){return $m.Value}
            return Add-YakuSegment $Doc @(foreach($event in Get-YakuInlineEvents $value.Replace("`r`n","`n") code){if($event.k -ne 'text'){$event.s=ConvertTo-YakuEncodedText $event.s $Doc html};$event}) html
        }
        if($m.Groups['cdata'].Success -and (Test-YakuWorthTranslating $m.Groups['cdata'].Value $Doc.direction $true)){
            return '<![CDATA['+(Add-YakuSegment $Doc @(Get-YakuInlineEvents $m.Groups['cdata'].Value.Replace("`r`n","`n") code) cdata)+']]>'
        }
        $m.Value
    })
}
function Split-YakuSubtitles($Doc,[string]$Text){
    # 時刻の行の次から空行までが、画面に出る文。番号・時刻・見出し・注記はそのまま残す。
    $out=[Text.StringBuilder]::new()
    $cue=[Collections.Generic.List[object]]::new()
    $inside=$false
    foreach($line in @(Get-YakuLines $Text)+[pscustomobject]@{text='';eol=''}){
        if($line.text -match '\A\s*(?:\d+:)?\d{1,2}:\d{2}[,.]\d{1,3}\s*-->'){$inside=$true;[void]$out.Append($line.text+$line.eol);continue}
        if($inside -and $line.text.Trim()){$cue.Add($line);continue}
        if($cue.Count){
            $events=@(for($i=0;$i -lt $cue.Count;$i++){Get-YakuInlineEvents $cue[$i].text subtitle;if($i -lt $cue.Count-1){@{k='br';s=$cue[$i].eol}}})
            [void]$out.Append((Add-YakuSegment $Doc $events plain)+$cue[$cue.Count-1].eol)
            $cue.Clear()
        }
        $inside=$false
        [void]$out.Append($line.text+$line.eol)
    }
    $out.ToString()
}
function Get-YakuReadableText([string]$Text,[string]$Kind){
    # 訳す向きを決めるための、記法を除いた本文。
    switch($Kind){
        {$_ -in 'html','xml'} {return [regex]::Replace($Text,'(?is)<(script|style|code|pre)\b[^>]*>.*?</\1\s*>|<!--.*?-->|<[^>]*>',' ')}
        'json' {return @([regex]::Matches($Text,'"((?:[^"\\\r\n]|\\.)*)"(\s*:)?') | Where-Object {!$_.Groups[2].Success} | ForEach-Object {[regex]::Replace($_.Groups[1].Value,'\\u([0-9a-fA-F]{4})',{param($e) [string][char][Convert]::ToInt32($e.Groups[1].Value,16)})}) -join ' '}
        'md' {return [regex]::Replace($Text,'(?s)```.*?```|`[^`\r\n]*`|https?://\S+',' ')}
        'subtitle' {return [regex]::Replace($Text,'(?m)^.*-->.*$|<[^>]*>',' ')}
    }
    $Text
}

# ---- 翻訳と差し戻し
function Test-YakuDocumentParses([string]$Text,[string]$Kind){
    try{
        if($Kind -eq 'json'){
            Add-Type -AssemblyName System.Web.Extensions
            $reader=[Web.Script.Serialization.JavaScriptSerializer]::new()
            $reader.MaxJsonLength=[int]::MaxValue
            $null=$reader.DeserializeObject($Text)
        }else{
            $settings=[Xml.XmlReaderSettings]::new()
            $settings.DtdProcessing='Ignore'
            $settings.XmlResolver=$null
            $xml=[Xml.XmlReader]::Create([IO.StringReader]::new($Text),$settings)
            try{while($xml.Read()){}}finally{$xml.Dispose()}
        }
        $true
    }catch{$false}
}
function Invoke-YakuTextFileTranslation($Client,$Body){
    $extension=[IO.Path]::GetExtension($Body.name).ToLowerInvariant()
    $kind=@{'.txt'='text';'.md'='md';'.json'='json';'.html'='html';'.htm'='html';'.xml'='xml';'.srt'='subtitle';'.vtt'='subtitle'}[$extension]
    if(!$kind){throw 'file_type'}
    $file=Read-YakuTextBytes ([Convert]::FromBase64String($Body.data)) $extension
    $text=$file.Text
    if($text -match '[\uE000\uE001]'){throw 'invalid_text_file'}
    $direction=Resolve-YakuDirection (Get-YakuReadableText $text $kind) $Body.direction
    $doc=@{kind=$kind;direction=$direction;strict=($kind -in 'json','xml');ascii=$false;eol=$(if($text -match '\r\n'){"`r`n"}elseif($text -match '\r'){"`r"}else{"`n"});segments=[Collections.Generic.List[object]]::new()}
    $layout=switch($kind){
        'md' {Split-YakuMarkdown $doc $text}
        'json' {Split-YakuJson $doc $text}
        'html' {Split-YakuHtml $doc $text}
        'xml' {Split-YakuXml $doc $text}
        'subtitle' {Split-YakuSubtitles $doc $text}
        default {Split-YakuPlainText $doc $text}
    }
    $style=Resolve-YakuStyle $Body.style
    $hints=@{md='文書の見出し・段落・箇条書き・表の一部です。見出しと表の短い語は名詞句にしてください。';html='文書の見出し・段落・箇条書き・表の一部です。見出しと表の短い語は名詞句にしてください。'
        json='アプリの表示文言や設定の値です。短い語は、ボタンやラベルとして自然な短さにしてください。';xml='アプリの表示文言や文書の一部です。短い語は、ラベルとして自然な短さにしてください。'
        subtitle='字幕です。項目は画面に出る順に並んでいます。前後とのつながりを踏まえ、読み切れる短い文にしてください。'}
    $frame=@{style=$style;manner=$Body.manner;notes='off';glossary=[bool]$Body.useGlossary;hint=[string]$hints[$kind]}
    $cells=@(foreach($segment in $doc.segments){
        $value=if($direction -eq 'en_to_ja'){ConvertTo-YakuJapaneseAmounts $segment.text}else{$segment.text}
        @{text=$value;role='body';sheet='';address='';ctx='';styleIds=$segment.ids;layer=$(if($Body.useGlossary){0}else{2});textLinkSource=$false}
    })
    $entries=@(if($cells.Count){Invoke-YakuBatchTranslation $Client $cells $direction $Body.unitMode full $null @{Rule=$frame;Soft=$true;Entries=$true}})
    $failed=@($entries | Where-Object {$_['Failed']}).Count
    if($entries.Count -and $failed -eq $entries.Count){throw 'translation_audit'}
    if($Client.Cancel){throw 'cancelled'}
    $values=@(for($i=0;$i -lt $entries.Count;$i++){
        $segment=$doc.segments[$i]
        $value=if($entries[$i]['Failed']){$segment.text}else{[string]$entries[$i].Value}
        if(!$entries[$i]['Exact'] -and !$segment.breaks.Count -and $segment.text.Contains("`n")){$value=Restore-YakuLineLayout $segment.text $value}
        Format-YakuSegment $segment $value $doc
    })
    # 属性の訳は、書式の中にもう一段入っていることがある。
    $fill={param($m) $values[[int]$m.Groups[1].Value]}
    $result=[string]$layout
    while($result -match $script:YakuSlotPattern){$result=[regex]::Replace($result,$script:YakuSlotPattern,$fill)}
    if($kind -in 'json','xml' -and (Test-YakuDocumentParses $text $kind) -and !(Test-YakuDocumentParses $result $kind)){throw 'text_file_integrity'}
    $bytes=ConvertTo-YakuTextBytes $result $file.Encoding $kind
    $warnings=@(
        if(!$entries.Count){'訳す文が見つからなかったため、元の内容のままです。'}
        if($failed){"訳せなかった箇所が $failed か所あり、原文のまま残しています。"}
        if($bytes.Wide){'元の文字コードで表せない文字があるため、UTF-8 で保存しました。'}
    )
    $limit=20000
    @{status='completed';data=[Convert]::ToBase64String($bytes.Bytes);textPreview=$(if($result.Length -gt $limit){$result.Substring(0,$limit)}else{$result});previewTruncated=($result.Length -gt $limit)
        resolvedDirection=$direction;styleUsed=$style.id;translatedItems=($entries.Count-$failed);warnings=$warnings}
}
