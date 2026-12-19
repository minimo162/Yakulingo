foreach ($code in 'utf8-bom','utf8','cp932') {
    Invoke-Case Files "CsvRoundtrip-$code" {
        $encoding = if ($code -eq 'cp932') { [Text.Encoding]::GetEncoding(932) } else { [Text.UTF8Encoding]::new(($code -eq 'utf8-bom'),$true) }
        $source = "$sandbox\input.csv"
        $dest = "$sandbox\result.csv"
        $nl = [Environment]::NewLine
        $csv = '"００１２３","12,34","1""2",' + $nl + '"3' + $nl + '4",5,-12.5,@2026' + $nl
        [IO.File]::WriteAllText($source,$csv,$encoding)
        $hash = (Get-FileHash $source).Hash
        . "$app\src\CsvPipeline.ps1"
        Invoke-YakuCsvTranslation -Source $source -Destination $dest -Translator { throw 'unexpected translation' }
        Assert-Phase ((Get-FileHash $dest).Hash -eq $hash) 'CSV bytes changed'
        Assert-Phase ((Get-FileHash $source).Hash -eq $hash) 'source changed'
    }
    Invoke-Case Files "FormulaAndLiterals-$code" {
        $encoding = if ($code -eq 'cp932') { [Text.Encoding]::GetEncoding(932) } else { [Text.UTF8Encoding]::new(($code -eq 'utf8-bom'),$true) }
        $source = "$sandbox\input.csv"
        $dest = "$sandbox\result.csv"
        $csv = '"合計","加算","減算","参照",-12.5,@2026,"00123","備考"'
        [IO.File]::WriteAllText($source,$csv,$encoding)
        $translations = @{'合計'='=SUM(A1)';'加算'='+A2';'減算'='-A3';'参照'='@A4';'備考'='確認済み'}
        . "$app\src\CsvPipeline.ps1"
        Invoke-YakuCsvTranslation -Source $source -Destination $dest -Translator {
            param($value)
            if (!$translations.ContainsKey($value)) { throw 'unexpected translated cell' }
            $translations[$value]
        }
        $bytes = [IO.File]::ReadAllBytes($dest)
        Assert-Phase (([BitConverter]::ToString($bytes,0,3) -eq 'EF-BB-BF') -eq ($code -eq 'utf8-bom')) 'BOM mismatch'
        $reader = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($dest,$encoding,$true)
        try {
            $reader.SetDelimiters(',')
            $reader.TrimWhiteSpace = $false
            $row = $reader.ReadFields()
            $expected = @("'=SUM(A1)","'+A2","'-A3","'@A4",'-12.5','@2026','00123','確認済み')
            Assert-Phase ($row.Count -eq $expected.Count -and $reader.EndOfData) 'row or column count'
            for ($i=0; $i -lt $expected.Count; $i++) {
                Assert-Phase ($row[$i] -ceq $expected[$i]) "wrong value at column $i"
            }
            Write-Host "$code $($row -join ' | ')"
        } finally { $reader.Close() }
    }
}
