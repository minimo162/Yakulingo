# ExcelJump.ps1 — 完了画面の「Excel で開く／Excel で見る」補助（閲覧のみ。保存は一切しない）。

function Assert-YakuExcelBookPath {
    # Excel で開いてよいのは .xlsx / .xlsm のブックだけ（.exe・.lnk・.bat 等を Start-Process で実行させない）。
    param([string]$Path)
    $ext = [IO.Path]::GetExtension([string]$Path).ToLowerInvariant()
    if ($ext -notin @('.xlsx', '.xlsm')) { throw (New-YakuCodedException -Code 'ERR_PATH_NOT_ALLOWED' -Message 'Excel ブック（.xlsx / .xlsm）以外は開けません。' -Detail $Path) }
}

function Open-YakuExcelPath {
    param([string]$Path, [bool]$RevealInExplorer = $false)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ファイルが見つかりません。' -Detail $Path) }
    # フォルダ表示（エクスプローラー）以外はブックに限る。判定は YAKULINGO_NO_SHELL_OPEN より先に行う。
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { Assert-YakuExcelBookPath -Path $Path }
    if ([string]$env:YAKULINGO_NO_SHELL_OPEN -eq '1') { return }
    if ($RevealInExplorer -or (Test-Path -LiteralPath $Path -PathType Container)) {
        if (Test-Path -LiteralPath $Path -PathType Container) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $Path + '"') | Out-Null }
        else { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $Path + '"') | Out-Null }
        return
    }
    Start-Process -FilePath $Path | Out-Null
}

function Get-YakuExcelApplication {
    try { return [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { }
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true
    return $xl
}

function Get-YakuExcelJumpMessage {
    <#
      Excel の COM 例外を、画面に出せる日本語の案内へ変換する。
        0x80010001 / 0x8001010A（RPC_E_CALL_REJECTED / SERVERCALL_RETRYLATER）＝ セル編集中・ダイアログ表示中
        0x800A03EC 等 ＝ 保護シート・非表示シート・選択不可
    #>
    param($ErrorRecord, [string]$SheetName = '', [string]$Stage = 'select')
    $ex = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    $hr = 0
    $e = $ex
    while ($null -ne $e) { if ($e.HResult -ne 0) { $hr = $e.HResult }; if ($e -is [Runtime.InteropServices.COMException]) { break }; $e = $e.InnerException }
    $hex = ('0x{0:X8}' -f $hr)
    if ($hex -in @('0x80010001', '0x8001010A')) { return 'Excel がセルの編集中か、別の画面（ダイアログ）を表示しています。Excel で Esc キーを押して編集を終えてから、もう一度お試しください。' }
    if ($Stage -eq 'sheet') { return ('シート「{0}」が見つからないか、非表示のため表示できません。Excel でシートの再表示を行ってからお試しください。' -f $SheetName) }
    return ('シート「{0}」は保護または非表示のため、該当箇所を選択できませんでした。Excel でシートを開いて直接ご確認ください。' -f $SheetName)
}

function Invoke-YakuExcelJump {
    # 出力ブックの該当シート・セル／図形を選択表示する。既に開いていればそのブックを使う。
    # 保護・非表示シートやセル編集中でも 500 にせず、日本語の案内（ERR_EXCEL_JUMP_UNAVAILABLE）を返す。COM 参照は必ず解放する。
    param([string]$Path, [string]$SheetName, [string]$TargetKind = 'cell', [string]$Address)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ファイルが見つかりません。' -Detail $Path) }
    Assert-YakuExcelBookPath -Path $Path
    $full = (Resolve-Path -LiteralPath $Path).Path
    $xl = $null; $books = $null; $wb = $null; $ws = $null; $target = $null
    $failure = $null
    try { do {
        try { $xl = Get-YakuExcelApplication } catch { $failure = Get-YakuExcelJumpMessage -ErrorRecord $_ -SheetName $SheetName -Stage 'open'; break }
        try {
            $books = $xl.Workbooks
            foreach ($w in @($books)) {
                if ($null -eq $wb -and [string]$w.FullName -ieq $full) { $wb = $w } else { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
            }
            if ($null -eq $wb) { $wb = $books.Open($full, 0, $false) }
            $xl.Visible = $true
        } catch { $failure = Get-YakuExcelJumpMessage -ErrorRecord $_ -SheetName $SheetName -Stage 'open'; break }
        try { $ws = $wb.Worksheets.Item($SheetName); $ws.Activate() } catch { $failure = Get-YakuExcelJumpMessage -ErrorRecord $_ -SheetName $SheetName -Stage 'sheet'; break }
        try {
            if ($TargetKind -eq 'cell') {
                $a = ([string]$Address).Split(':')[0]
                if ($a -match '^[A-Za-z]{1,3}\d+$') { $target = $ws.Range($a); [void]$target.Select() }
            } else {
                $name = [regex]::Replace([string]$Address, '\s\(\d+\)$', '')
                $target = $ws.Shapes.Item($name); [void]$target.Select()
            }
        } catch { $failure = Get-YakuExcelJumpMessage -ErrorRecord $_ -SheetName $SheetName -Stage 'select' }
        try { $h = [IntPtr]([long]$xl.Hwnd); [void](Show-YakuWindow -Hwnd $h) } catch { }
    } while ($false) } finally {
        foreach ($o in @($target, $ws, $wb, $books, $xl)) { if ($null -ne $o -and [Runtime.InteropServices.Marshal]::IsComObject($o)) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} } }
        $target = $null; $ws = $null; $wb = $null; $books = $null; $xl = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    if ($null -ne $failure) { throw (New-YakuCodedException -Code 'ERR_EXCEL_JUMP_UNAVAILABLE' -Message $failure -Detail ("$SheetName!$Address")) }
}

function Test-YakuOpenInExcel {
    # 原本・出力が Excel で開かれているか（書込排他の有無で判定）。
    param([string]$Path)
    return (Test-YakuFileLocked -Path $Path)
}
