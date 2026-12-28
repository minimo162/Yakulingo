. "$PSScriptRoot\Paths.ps1"
function Read-YakuCsvFields([string]$Text){
    $pattern=[regex]::new('\G(?<cell>"(?:[^"]|"")*"|[^",\r\n]*)(?<sep>,|\r\n|\r|\n|\z)')
    $index=0
    while($index -lt $Text.Length){
        $m=$pattern.Match($Text,$index)
        if(!$m.Success -or !$m.Length){throw 'invalid_csv'}
        $raw=$m.Groups['cell'].Value
        $quoted=$raw.StartsWith('"')
        $value=if($quoted){$raw.Substring(1,$raw.Length-2).Replace('""','"')}else{$raw}
        [pscustomobject]@{Raw=$raw;Value=$value;Quoted=$quoted;Sep=$m.Groups['sep'].Value}
        $index+=$m.Length
    }
}
function Invoke-YakuCsvTranslation {
    [CmdletBinding(DefaultParameterSetName='Translator')]
    param([Parameter(Position=0,Mandatory)]$Source,[Parameter(Position=1,Mandatory)]$Destination,
        [Parameter(Position=2,Mandatory,ParameterSetName='Translator')][scriptblock]$Translator,
        [Parameter(Position=3)][ValidateSet('ja_to_en','en_to_ja')]$Direction='ja_to_en',
        [Parameter(Mandatory,ParameterSetName='Client')]$Client,
        [Parameter(ParameterSetName='Client')][ValidateSet('oku','bn')]$UnitMode='oku',
        [Parameter(ParameterSetName='Client')][ValidateSet('full','brief')]$Style='full',
        [Parameter(ParameterSetName='Client')][string]$Rule='')
    if([IO.Path]::GetFullPath($Source) -eq [IO.Path]::GetFullPath($Destination)){throw 'same_file'}
    $bytes=[IO.File]::ReadAllBytes($Source)
    $bom=$bytes.Length -ge 3 -and [BitConverter]::ToString($bytes,0,3) -eq 'EF-BB-BF'
    $encoding=[Text.UTF8Encoding]::new($bom,$true)
    $offset=$encoding.GetPreamble().Length
    try{$text=$encoding.GetString($bytes,$offset,$bytes.Length-$offset)}
    catch [Text.DecoderFallbackException]{
        if($bom){throw}
        $encoding=[Text.Encoding]::GetEncoding(932,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)
        $text=$encoding.GetString($bytes)
    }
    $fields=@(Read-YakuCsvFields $text)
    $output=[Text.StringBuilder]::new()
    $pattern=if($Direction -eq 'ja_to_en'){'[ぁ-ヿ一-龯]'}else{'[a-zA-Z]{2,}'}
    $batch=$PSCmdlet.ParameterSetName -eq 'Client'
    $targets=@(foreach($field in $fields){
        if($batch -and $Client.Cancel){throw 'cancelled'}
        if($field.Value -match $pattern -and (!$batch -or !(Test-YakuPassthroughCell $field.Value $Direction))){$field}
    })
    if($batch){
        $cells=@(foreach($field in $targets){
            @{text=$field.Value;role=(Get-YakuTextRole $field.Value);sheet='';address='';ctx='';styleIds=@();layer=0;textLinkSource=$false}
        })
        $answers=@(Invoke-YakuBatchTranslation $Client $cells $Direction $UnitMode $Style $null @{Rule=$Rule})
    }
    for($i=0;$i -lt $targets.Count;$i++){
        $field=$targets[$i]
        $value=if($batch){$answers[$i]}else{[string](& $Translator $field.Value)}
        if(!$value.Trim()){throw 'empty_translation'}
        if($value -cne $field.Value){
            if($value -match '^\s*[=+@-]'){$value="'"+$value}
            $field.Value=$value
            $field.Raw=if($field.Quoted -or $value -match '[",\r\n]'){'"'+$value.Replace('"','""')+'"'}else{$value}
        }
    }
    foreach($field in $fields){[void]$output.Append($field.Raw).Append($field.Sep)}
    $part=$Destination+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
    try{
        [IO.File]::WriteAllText($part,$output.ToString(),$encoding)
        $again=@(Read-YakuCsvFields ([IO.File]::ReadAllText($part,$encoding)))
        if($again.Count -ne $fields.Count){throw 'csv_shape'}
        for($i=0;$i -lt $fields.Count;$i++){
            if($fields[$i].Value -cne $again[$i].Value -or $fields[$i].Sep -cne $again[$i].Sep){throw 'csv_roundtrip'}
        }
        if($batch -and $Client.Cancel){throw 'cancelled'}
        Publish-YakuFile $part $Destination
    }finally{[IO.File]::Delete($part)}
}
