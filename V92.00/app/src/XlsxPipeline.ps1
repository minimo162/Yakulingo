# XlsxPipeline.ps1 — ファイル検査・バッチ実行・checkpoint 再開・S4 再書込・ロック処理。

$script:YakuActiveStatuses = @('queued', 'extracting', 'translating_pass1', 'auditing_pass2', 'writing_openxml', 'verifying_openxml')

function Initialize-YakuOpenXml {
    if ('Yaku92.Api' -as [type]) { return }
    $src = [IO.File]::ReadAllText((Join-Path (Get-YakuAppRoot) 'src\OpenXmlCore.cs'))
    Add-Type -TypeDefinition $src -ReferencedAssemblies @('System.Xml', 'System.Xml.Linq', 'System.Core', 'System.IO.Compression', 'System.Web.Extensions')
}

function Get-YakuReasonLabel {
    param([string]$Code, [int]$Count = 0, [double]$Ratio = 0)
    switch ($Code) {
        'formula_lookup_key'  { return '数式の検索キー・条件範囲（VLOOKUP/SUMIFS 等）' }
        'formula_string'      { return '文字列を生成する数式' }
        'table_header'        { return 'テーブルの見出し（数式参照を守るため）' }
        'pivot_table'         { return 'ピボットテーブル' }
        'data_validation_key' { return '入力規則リストの選択肢' }
        'image_skipped'       { return '画像（PNG/EMF 等）' }
        'smartart_skipped'    { return 'SmartArt' }
        'ole_object'          { return '埋め込みオブジェクト' }
        'length_overflow'     { if ($Ratio -gt 0) { return ('長め訳（列幅に対して約{0:N1}倍）' -f $Ratio) } else { return '長め訳（枠に対して長め）' } }
        'height_overflow_risk' { return '行の高さが固定のため、折り返すと文字が隠れるおそれ' }
        'font_shrunk'         { return '文字サイズを縮小しました' }
        'style_span_fallback' { return '一部の文字装飾位置を自動特定できなかったため標準書式で出力しました' }
        'audit_flagged_manual_check' { return '別パス監査からの確認依頼' }
        'unresolved_term'     { return '用語の確認候補' }
        'numeric_mismatch_kept_source' { return '数値を確定できなかったため原文のまま残しました' }
        default { return $Code }
    }
}

function Get-YakuFixTypeLabel {
    # Pass 2 監査の FIX 種別（内部コード）を画面表示用の日本語へ。
    param([AllowNull()][string]$FixType)
    switch (([string]$FixType).Trim().ToLowerInvariant()) {
        'omission'  { return '訳抜けの可能性' }
        'negation'  { return '否定の欠落・反転の可能性' }
        'condition' { return '条件・比較の変化の可能性' }
        'direction' { return '増減・符号の逆転の可能性' }
        'audit_unverified' { return '監査応答未確認' }
        default     { return '内容の確認が必要' }
    }
}

function Format-YakuAuditNote {
    # S4 に表示する「別パス監査からの確認依頼」。種別は日本語化し、伏せ字は実値へ戻し、内部タグ・制御記号は除去する。
    param([AllowNull()][string]$FixType, [AllowNull()][string]$Note, $Map = $null)
    if (([string]$FixType).Trim().ToLowerInvariant() -eq 'audit_unverified') {
        return '別パス監査の応答形式を確認できなかったため手動確認が必要です'
    }
    $t = [string]$Note
    if ($null -ne $Map) { $t = Restore-YakuNumericMask -Text $t -Map $Map }
    $t = [regex]::Replace($t, '⟪/?s\d+⟫', '')
    $t = [regex]::Replace($t, '\[\[(?:ID|FIX):\d+\]\]', '')
    $t = [regex]::Replace($t, 'YAKULINGO_END:[A-Za-z0-9_\-]+', '')
    $t = [regex]::Replace($t, '(?i)^\s*type=[a-z]+\s*\|\|\s*', '')
    $t = [regex]::Replace($t, '⟦#[A-Z]{3}⟧', '…')
    $t = $t.Replace('⏎', ' ').Replace("`r", '').Replace("`n", ' ')
    $t = [regex]::Replace($t, '\s{2,}', ' ').Trim()
    $label = '別パス監査の指摘（' + (Get-YakuFixTypeLabel $FixType) + '）'
    if ([string]::IsNullOrWhiteSpace($t)) { return $label }
    return ($label + '：修正候補「' + $t + '」')
}

function Get-YakuItemProtectedTokens {
    <#
      S4 の保護数値トークン。原文のまま残った kept_source 項目（訳の上書きなし）は、原文の表記（▲461億円）ではなく
      換算済みの訳側表記（(461) oku / (46.1)bn）で示す。それ以外は現在の訳文から求める。
    #>
    param($Item, [AllowNull()][string]$CurrentText)
    $hasOverride = $null -ne (Get-YakuItemOverride $Item 'text')
    if ([string]$Item.status -eq 'kept_source' -and -not $hasOverride -and -not [string]::IsNullOrWhiteSpace([string]$Item.masked)) {
        $converted = Restore-YakuNumericMask -Text ([regex]::Replace([string]$Item.masked, '⟪/?s\d+⟫', '')) -Map (ConvertTo-YakuHashtable $Item.map)
        return (Get-YakuProtectedNumberTokens -Text $converted)
    }
    return (Get-YakuProtectedNumberTokens -Text $CurrentText)
}

function New-YakuId {
    param([string]$Prefix)
    return ($Prefix + '_' + (Get-Date).ToString('yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
}

# ---------------------------------------------------------------- ソース解決・形式検査

function Resolve-YakuSource {
    param($Shared, $Source)
    $kind = [string]$Source.kind
    if ($kind -eq 'local_path') {
        $p = [string]$Source.path
        if ([string]::IsNullOrWhiteSpace($p) -or -not (Test-Path -LiteralPath $p -PathType Leaf)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '指定されたファイルが見つかりません。' -Detail $p) }
        $full = (Resolve-Path -LiteralPath $p).Path
        return [pscustomobject]@{ Kind = 'local_path'; Path = $full; Name = [IO.Path]::GetFileName($full); OriginDir = (Split-Path -Parent $full); Source = [ordered]@{ kind = 'local_path'; path = $full }; LastWrite = (Get-Item -LiteralPath $full).LastWriteTime }
    }
    if ($kind -eq 'staged_upload') {
        $id = [string]$Source.uploadId
        if ($id -notmatch '^up_[0-9a-f]{8,40}$') { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'アップロードされたファイルが見つかりません。' -Detail $id) }
        $dir = Join-Path (Get-YakuStagingDir) $id
        $meta = Read-YakuJsonFile -Path (Join-Path $dir 'meta.json')
        if ($null -eq $meta -or -not (Test-Path -LiteralPath (Join-Path $dir ([string]$meta.storedName)) -PathType Leaf)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'アップロードの保存期限が切れました。もう一度ファイルをドロップしてください。' -Detail $id) }
        $path = Join-Path $dir ([string]$meta.storedName)
        $lm = Get-Date
        try { $lm = [DateTimeOffset]::Parse([string]$meta.lastModifiedIso).LocalDateTime } catch {}
        return [pscustomobject]@{ Kind = 'staged_upload'; Path = $path; Name = [string]$meta.originalName; OriginDir = $null; Source = [ordered]@{ kind = 'staged_upload'; uploadId = $id; originalName = [string]$meta.originalName; lastModifiedIso = [string]$meta.lastModifiedIso }; LastWrite = $lm }
    }
    throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '不明なファイル指定です。' -Detail $kind)
}

function Assert-YakuWorkbookFile {
    param([string]$Path, [string]$Name, [long]$MaxBytes = 104857600)
    $ext = [IO.Path]::GetExtension($Name).ToLowerInvariant()
    if ($ext -notin @('.xlsx', '.xlsm')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message 'この形式は翻訳できません。Excel で .xlsx（マクロ付きは .xlsm）に保存し直してください。' -Detail $Name) }
    $size = (Get-Item -LiteralPath $Path).Length
    if ($size -gt $MaxBytes) { throw (New-YakuCodedException -Code 'ERR_FILE_TOO_LARGE' -Message 'ファイルが大きすぎます（上限 100MB）。' -Detail "$Name $size bytes") }
    Initialize-YakuOpenXml
    $det = [Yaku92.Api]::Detect($Path) | ConvertFrom-Json
    if ($det.format -eq 'ole2') { throw (New-YakuCodedException -Code 'ERR_FILE_PASSWORD_PROTECTED' -Message '開封パスワードが設定されたブックは翻訳できません。Excel でパスワードを解除したコピーを投入してください。' -Detail "OLE2 EncryptedPackage header detected: $Name") }
    if ($det.format -ne 'zip' -or -not $det.hasWorkbook) { throw (New-YakuCodedException -Code 'ERR_FILE_CORRUPT' -Message 'ファイルが壊れているか、Excel ブックではありません。' -Detail $Name) }
    return $ext
}

function Get-YakuOutputSuffix { param([string]$Direction) if ($Direction -eq 'en_to_ja') { return '_JA' } else { return '_EN' } }

# ---------------------------------------------------------------- S2 プレフライト

function Invoke-YakuInspect {
    <#
      -Direction auto|ja_to_en|en_to_ja：手動で方向を切り替えた場合はその方向で走査し、シート別件数（itemCount）を
      New-YakuFileJob / 実行時の Extract と同じ方向で数える（auto は自動判定の方向）。
    #>
    param($Shared, [object[]]$Sources, [AllowNull()][string]$OutputDirOverride, [string]$Direction = 'auto')
    Initialize-YakuOpenXml
    if ($null -eq $Sources -or @($Sources).Count -eq 0) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ファイルが指定されていません。') }
    if ($Direction -notin @('auto', 'ja_to_en', 'en_to_ja')) { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message '翻訳方向の指定が正しくありません。' -Detail $Direction) }
    # 前回のジョブ表示（完了・失敗・中断）は新しい内容確認で置き換える。実行中のジョブは保持する。
    if (-not (Test-YakuJobRunning -Shared $Shared)) { $Shared.ActiveJobId = $null }
    $files = New-Object System.Collections.Generic.List[object]
    $internal = New-Object System.Collections.Generic.List[object]
    $i = 0; $detected = $null
    foreach ($src in @($Sources)) {
        $i++
        $res = Resolve-YakuSource -Shared $Shared -Source $src
        $ext = Assert-YakuWorkbookFile -Path $res.Path -Name $res.Name
        # auto：1 件目で判定した方向を、ジョブと同じく全ファイルの走査方向に使う。
        $scanDir = if ($Direction -ne 'auto') { $Direction } elseif ($null -ne $detected) { $detected } else { 'auto' }
        $insp = [Yaku92.Api]::Inspect($res.Path, $scanDir) | ConvertFrom-Json
        if ($null -eq $detected) { $detected = [string]$insp.detectedDirection }
        $openInExcel = ($res.Kind -eq 'local_path') -and (Test-YakuFileLocked -Path $res.Path)
        $defaultDir = if ($res.Kind -eq 'local_path') { $res.OriginDir } else { Get-YakuDefaultOutputDir }
        $writable = Test-YakuDirWritable -Dir $defaultDir
        $effective = $defaultDir
        if (-not [string]::IsNullOrWhiteSpace($OutputDirOverride) -and (Test-YakuDirWritable -Dir $OutputDirOverride)) { $effective = $OutputDirOverride }
        elseif (-not $writable) { $effective = Get-YakuDefaultOutputDir }
        $base = [IO.Path]::GetFileNameWithoutExtension($res.Name)
        $sheets = New-Object System.Collections.Generic.List[object]
        $protKeys = 0; $protStr = 0; $images = 0; $pivots = 0
        foreach ($s in @($insp.sheets)) {
            $sheets.Add([ordered]@{
                name = [string]$s.name; index = [int]$s.index; visible = [bool]$s.visible; defaultSelected = ([bool]$s.visible -and ([int]$s.itemCount -gt 0))
                sheetProtected = [bool]$s.sheetProtected; textCells = [int]$s.textCells; shapesAndCharts = [int]$s.shapesAndCharts
                protectedFormulaStrings = [int]$s.protectedFormulaStrings; protectedLookupKeys = [int]$s.protectedLookupKeys; pivots = [int]$s.pivots; images = [int]$s.images
                comments = [int]$s.comments; headerFooter = [int]$s.headerFooter; itemCount = [int]$s.itemCount
            })
            $protKeys += [int]$s.protectedLookupKeys; $protStr += [int]$s.protectedFormulaStrings; $images += [int]$s.images; $pivots += [int]$s.pivots
        }
        $notices = New-Object System.Collections.Generic.List[object]
        if ($openInExcel) { $notices.Add([ordered]@{ level = 'warn'; code = 'OPEN_IN_EXCEL'; text = ('現在 Excel で開かれています。最終保存（{0}）時点の内容を翻訳します。未保存の編集がある場合は Excel で保存してから［再読み込み］を押してください。' -f $res.LastWrite.ToString('HH:mm')) }) }
        if (($protKeys + $protStr + $images + $pivots) -gt 0) {
            $parts = @()
            if ($protKeys -gt 0) { $parts += "数式の検索キー・見出し $protKeys 件" }
            if ($protStr -gt 0) { $parts += "文字列を作る数式 $protStr 件" }
            if ($pivots -gt 0) { $parts += "ピボットテーブル $pivots 件" }
            if ($images -gt 0) { $parts += "画像 $images 件" }
            $notices.Add([ordered]@{ level = 'info'; code = 'PROTECTED_ITEMS'; text = (($parts -join '・') + ' は、ブックを壊さないようそのまま残します。') })
        }
        if ($insp.hasMacros) { $notices.Add([ordered]@{ level = 'info'; code = 'MACROS_KEPT'; text = 'マクロはそのまま保持し、マクロ付きブック（.xlsm）として保存します。' }) }
        if ($res.Kind -eq 'local_path' -and -not $writable) { $notices.Add([ordered]@{ level = 'warn'; code = 'OUTPUT_FALLBACK'; text = ('元のフォルダに保存できないため、{0} に保存します。' -f $effective) }) }
        $fileKey = 'f_{0:D2}' -f $i
        $files.Add([ordered]@{
            fileKey = $fileKey; source = $res.Source; name = $res.Name; extension = $ext; hasMacros = [bool]$insp.hasMacros
            sizeBytes = [long](Get-Item -LiteralPath $res.Path).Length; savedAtIso = (ConvertTo-YakuIso $res.LastWrite); openInExcel = [bool]$openInExcel
            defaultOutputDir = $defaultDir; outputDirWritable = [bool]$writable; effectiveOutputDir = $effective
            plannedOutputName = ($base + (Get-YakuOutputSuffix $(if ($Direction -eq 'auto') { $detected } else { $Direction })) + $ext); sheets = @($sheets.ToArray()); notices = @($notices.ToArray())
        })
        $internal.Add(@{ fileKey = $fileKey; path = $res.Path; name = $res.Name; ext = $ext; kind = $res.Kind; effectiveOutputDir = $effective; hasMacros = [bool]$insp.hasMacros; itemCounts = @{} })
        foreach ($s in @($insp.sheets)) { $internal[$internal.Count - 1].itemCounts[[string]$s.name] = [int]$s.itemCount }
    }
    $inspectId = 'ins_' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $scanned = if ($Direction -eq 'auto') { $detected } else { $Direction }
    $view = [ordered]@{ ok = $true; inspectId = $inspectId; detectedDirection = $detected; requestedDirection = $Direction; countedDirection = $scanned; files = @($files.ToArray()) }
    $Shared.Inspects[$inspectId] = @{ View = $view; Files = @($internal.ToArray()); OutputDirOverride = $OutputDirOverride; CreatedAt = Get-Date; Direction = $scanned }
    $Shared.ActiveInspectId = $inspectId
    return $view
}

# ---------------------------------------------------------------- ジョブ状態

function New-YakuEmptyLedger {
    return [ordered]@{
        structureFormulaVba = [ordered]@{ state = 'pending'; matched = 0; total = 0; label = '' }
        inlineNumbersAndSigns = [ordered]@{ state = 'pending'; matched = 0; total = 0; label = '' }
        completenessAudit = [ordered]@{ state = 'pending'; autoFixed = 0; flagged = 0; label = '' }
        layoutReviewCandidates = [ordered]@{ state = 'pending'; count = 0; label = '' }
        untranslatedProtected = [ordered]@{ state = 'pending'; count = 0; label = '' }
    }
}

function Get-YakuJobDir { param([string]$JobId) return (Join-Path (Get-YakuJobsDir) $JobId) }

function Save-YakuJobState {
    param($Job)
    $dir = Get-YakuJobDir $Job.jobId
    $copy = @{}
    foreach ($k in @($Job.Keys)) { if ($k -notin @('cancelRequested', 'runner')) { $copy[$k] = $Job[$k] } }
    Write-YakuAtomicJson -Path (Join-Path $dir 'job.json') -Object $copy -Depth 30
}

function Get-YakuJob {
    param($Shared, [string]$JobId)
    if ($JobId -notmatch '^job_[0-9_]+_[0-9a-f]{8}$') { return $null }
    if ($Shared.Jobs.ContainsKey($JobId)) { return $Shared.Jobs[$JobId] }
    $p = Join-Path (Get-YakuJobDir $JobId) 'job.json'
    $o = Read-YakuJsonFile -Path $p
    if ($null -eq $o) { return $null }
    $h = [hashtable]::Synchronized(@{})
    foreach ($prop in $o.PSObject.Properties) { $h[$prop.Name] = $prop.Value }
    if ($script:YakuActiveStatuses -contains [string]$h.status) { $h.status = 'paused'; $h.resumable = $true }
    $Shared.Jobs[$JobId] = $h
    return $h
}

function ConvertTo-YakuJobView {
    param($Job)
    $keys = @('jobId', 'status', 'phaseStep', 'directionResolved', 'unitMode', 'overflowMode', 'resumable', 'currentPreview', 'sheetsProgress', 'outputs', 'ledger', 'reviewItems', 'untranslatedItems', 'error')
    $v = [ordered]@{}
    foreach ($k in $keys) { $v[$k] = $Job[$k] }
    foreach ($k in @('sheetsProgress', 'outputs', 'reviewItems', 'untranslatedItems')) { if ($null -eq $v[$k]) { $v[$k] = @() } else { $v[$k] = @($v[$k]) } }
    return $v
}

function Get-YakuRecentJobs {
    param([int]$Max = 5)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($d in @(Get-ChildItem -LiteralPath (Get-YakuJobsDir) -Directory -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)) {
        $j = Read-YakuJsonFile -Path (Join-Path $d.FullName 'job.json')
        if ($null -eq $j -or [string]$j.status -notin @('completed', 'completed_incomplete')) { continue }
        foreach ($o in @($j.outputs)) {
            $list.Add([ordered]@{ jobId = [string]$j.jobId; outputName = [string]$o.outputName; outputPath = [string]$o.outputPath; status = [string]$j.status; reviewCount = @($j.reviewItems | Where-Object { -not $_.resolved }).Count; completedAtIso = [string]$j.completedAtIso })
        }
    }
    return @($list.ToArray() | Sort-Object { [string]$_.completedAtIso } -Descending | Select-Object -First $Max)
}

function Get-YakuResumableJob {
    # 一時停止中、または前回の異常終了で実行状態のまま残ったジョブ（この起動で実行していないもの）。
    param($Shared = $null)
    foreach ($d in @(Get-ChildItem -LiteralPath (Get-YakuJobsDir) -Directory -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)) {
        $j = Read-YakuJsonFile -Path (Join-Path $d.FullName 'job.json')
        if ($null -eq $j) { continue }
        $st = [string]$j.status
        $live = $null
        if ($null -ne $Shared -and $Shared.Jobs.ContainsKey([string]$j.jobId)) { $live = $Shared.Jobs[[string]$j.jobId]; $st = [string]$live.status }
        $orphan = ($script:YakuActiveStatuses -contains $st) -and ($null -eq $live -or -not [bool]$live.runningInProcess)
        if ($st -eq 'paused' -or $orphan) {
            return [ordered]@{ jobId = [string]$j.jobId; fileNames = @($j.fileNames); completedItems = [int]$j.completedItems; totalItems = [int]$j.totalItems; updatedAtIso = (ConvertTo-YakuIso $d.LastWriteTime) }
        }
    }
    return $null
}

function New-YakuFileJob {
    param($Shared, $Request)
    if ($null -ne $Request.resumeJobId -and -not [string]::IsNullOrWhiteSpace([string]$Request.resumeJobId)) {
        $job = Get-YakuJob -Shared $Shared -JobId ([string]$Request.resumeJobId)
        if ($null -eq $job -or [string]$job.status -ne 'paused') { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '再開できる翻訳が見つかりません。' -Detail ([string]$Request.resumeJobId)) }
        $job.status = 'queued'; $job.resumable = $false; $job.error = $null; $job.cancelRequested = $false
        return $job
    }
    $ins = $Shared.Inspects[[string]$Request.inspectId]
    if ($null -eq $ins) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '内容確認の情報が見つかりません。もう一度ファイルを選んでください。' -Detail ([string]$Request.inspectId)) }
    $sel = $Request.selectedSheetsByFile
    $files = New-Object System.Collections.Generic.List[object]
    $total = 0
    foreach ($f in $ins.Files) {
        $names = @()
        if ($null -ne $sel -and $sel.PSObject.Properties.Name -contains $f.fileKey) { $names = @($sel.($f.fileKey)) }
        if ($names.Count -eq 0) { continue }
        $cnt = 0; foreach ($n in $names) { if ($f.itemCounts.ContainsKey([string]$n)) { $cnt += [int]$f.itemCounts[[string]$n] } }
        $total += $cnt
        $outDir = $f.effectiveOutputDir
        if (-not [string]::IsNullOrWhiteSpace([string]$Request.outputDirOverride) -and (Test-YakuDirWritable -Dir ([string]$Request.outputDirOverride))) { $outDir = [string]$Request.outputDirOverride }
        $files.Add(@{ fileKey = $f.fileKey; path = $f.path; name = $f.name; ext = $f.ext; sheets = @($names | ForEach-Object { [string]$_ }); outputDir = $outDir; hasMacros = $f.hasMacros })
    }
    if ($files.Count -eq 0 -or $total -eq 0) { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message '選んだシートに翻訳する文字がありません。') }
    $direction = [string]$Request.direction
    if ($direction -notin @('auto', 'ja_to_en', 'en_to_ja')) { $direction = 'auto' }
    $resolved = if ($direction -eq 'auto') { [string]$ins.View.detectedDirection } else { $direction }
    if ($null -ne $ins.Direction -and [string]$ins.Direction -ne $resolved) {
        # 内容確認と異なる方向で開始された：実行時と同じ方向で件数を数え直す（S2 表示と開始件数を一致させる）。
        $total = 0
        foreach ($f in $files) {
            $insp = [Yaku92.Api]::Inspect([string]$f.path, $resolved) | ConvertFrom-Json
            foreach ($s in @($insp.sheets)) { if (@($f.sheets) -contains [string]$s.name) { $total += [int]$s.itemCount } }
        }
        if ($total -eq 0) { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message '選んだシートに翻訳する文字がありません。') }
    }
    $jobId = New-YakuId 'job'
    $job = [hashtable]::Synchronized(@{
        jobId = $jobId; status = 'queued'; phaseStep = 1; directionResolved = $resolved; unitMode = $(if ([string]$Request.unitMode -in @('oku', 'bn', '100M_yen')) { [string]$Request.unitMode } else { 'oku' })
        overflowMode = $(if ([string]$Request.overflowMode -eq 'allow_shrink_7pt') { 'allow_shrink_7pt' } else { 'wrap_and_report' }); resumable = $false; currentPreview = ''
        sheetsProgress = @(); outputs = @(); ledger = (New-YakuEmptyLedger); reviewItems = @(); untranslatedItems = @(); error = $null
        files = @($files.ToArray()); fileNames = @($files | ForEach-Object { $_.name }); completedItems = 0; totalItems = $total
        createdAtIso = (Get-YakuIsoNow); completedAtIso = $null; cancelRequested = $false; runningInProcess = $true
    })
    New-Item -ItemType Directory -Path (Get-YakuJobDir $jobId) -Force | Out-Null
    $Shared.Jobs[$jobId] = $job
    Save-YakuJobState $job
    return $job
}

function Set-YakuJobStatus {
    param($Job, [string]$Status)
    $Job.status = $Status
    $Job.phaseStep = switch ($Status) { 'queued' { 1 } 'extracting' { 1 } 'translating_pass1' { 2 } 'auditing_pass2' { 3 } 'writing_openxml' { 4 } 'verifying_openxml' { 4 } default { 4 } }
    Save-YakuJobState $Job
}

function Update-YakuJobProgress {
    param($Job, $Items)
    $groups = @{}
    $order = New-Object System.Collections.Generic.List[string]
    foreach ($it in $Items) {
        $k = $it.fileKey + '|' + $it.sheet
        if (-not $groups.ContainsKey($k)) { $groups[$k] = @{ fileKey = $it.fileKey; fileName = $it.fileName; sheetName = $it.sheet; done = 0; total = 0; nm = 0; nt = 0 }; $order.Add($k) }
        $g = $groups[$k]; $g.total++; $g.nt += [int]$it.maskedCount
        if ($it.status -in @('glossary', 'ok', 'style_fallback', 'kept_source')) { $g.done++ }
        if ($it.status -in @('glossary', 'ok', 'style_fallback')) { $g.nm += [int]$it.maskedCount }
    }
    $list = New-Object System.Collections.Generic.List[object]
    $done = 0
    foreach ($k in $order) {
        $g = $groups[$k]; $done += $g.done
        $state = if ($g.done -ge $g.total) { 'done' } elseif ($g.done -gt 0) { 'running' } else { 'pending' }
        $list.Add([ordered]@{ fileKey = $g.fileKey; fileName = $g.fileName; sheetName = $g.sheetName; doneItems = $g.done; totalItems = $g.total; numbersMatched = $g.nm; numbersTotal = $g.nt; state = $state })
    }
    $Job.sheetsProgress = @($list.ToArray())
    $Job.completedItems = $done
    $Job.totalItems = @($Items).Count
}

# ---------------------------------------------------------------- ジョブ本体（バックグラウンド runspace で実行）

function Invoke-YakuFileJobRun {
    param($Shared, [string]$JobId)
    $job = $Shared.Jobs[$JobId]
    $dir = Get-YakuJobDir $JobId
    $shouldCancel = { [bool]$job.cancelRequested }.GetNewClosure()
    try {
        Initialize-YakuOpenXml
        $job.runningInProcess = $true
        $dirn = [string]$job.directionResolved; $unit = [string]$job.unitMode
        # ---- 原本スナップショット（FileShare.ReadWrite|Delete）と抽出
        $itemsPath = Join-Path $dir 'items.json'
        $items = $null
        if (Test-Path -LiteralPath $itemsPath) { $items = @(([IO.File]::ReadAllText($itemsPath) | ConvertFrom-Json)) }
        if ($null -eq $items) {
            $untrans = New-Object System.Collections.Generic.List[object]
            $all = New-Object System.Collections.Generic.List[object]
            $eid = 0
            Set-YakuJobStatus $job 'queued'
            foreach ($f in $job.files) {
                $snap = Join-Path $dir ('source_snapshot_' + $f.fileKey + $f.ext)
                Copy-YakuSharedReadFile -Source $f.path -Destination $snap
                Set-YakuObjectProperty $f 'snapshot' $snap; Set-YakuObjectProperty $f 'snapshotSha256' (Get-YakuFileSha256 -Path $snap)
            }
            Set-YakuJobStatus $job 'extracting'
            foreach ($f in $job.files) {
                $opt = @{ direction = $dirn; sheets = @($f.sheets) } | ConvertTo-Json -Compress
                $ex = [Yaku92.Api]::Extract($f.snapshot, $opt) | ConvertFrom-Json
                foreach ($u in @($ex.untranslated)) {
                    $addr = @($u.addresses)
                    $label = if ($addr.Count -gt 6) { (($addr | Select-Object -First 6) -join ', ') + ' ほか' } else { $addr -join ', ' }
                    $untrans.Add([ordered]@{ fileKey = $f.fileKey; sheetName = [string]$u.sheet; address = $label; reasonCode = [string]$u.reasonCode; reasonLabel = (Get-YakuReasonLabel ([string]$u.reasonCode)); count = [int]$u.count })
                }
                foreach ($it in @($ex.items)) {
                    $sheetTexts = @()
                    if ($ex.sheetTexts.PSObject.Properties.Name -contains [string]$it.sheet) { $sheetTexts = @($ex.sheetTexts.([string]$it.sheet)) }
                    $plain = [regex]::Replace([string]$it.text, '⟪/?s\d+⟫', '')
                    $entry = [ordered]@{
                        itemId = ($f.fileKey + '::' + [string]$it.itemId); localId = [string]$it.itemId; fileKey = $f.fileKey; fileName = $f.name; sheet = [string]$it.sheet
                        targetKind = [string]$it.targetKind; address = [string]$it.address; role = [string]$it.role; sourceText = $plain; text = [string]$it.text
                        styleIds = @($it.styleIds); layer = [int]$it.layer; presetFallback = [bool]$it.presetFallback; fontSizePt = [double]$it.fontSizePt; ctx = [string]$it.ctx
                        textLinkSource = [bool]$it.textLinkSource; shapeName = [string]$it.shapeName
                        engineId = 0; masked = ''; map = @{}; maskedCount = 0; ctxSheet = ''; ctxText = ''; ctxAddr = ''; status = 'pending'; finalText = $null; auditFlagged = $false; autoFixed = $false; auditNote = ''
                        overrides = @{}; writeResult = $null; resolved = $false; proposedShortText = $null
                    }
                    # Step 0：ローカル辞書即置換（タグ付き・行対応の項目は AI へ）
                    if ($entry.layer -le 1 -and @($entry.styleIds).Count -eq 0) {
                        $g = Resolve-YakuGlossaryExact -Text $plain.Trim() -Direction $dirn -UnitMode $unit -TextLink:([bool]$it.textLinkSource) -SheetTexts $sheetTexts
                        if ($null -ne $g) { $entry.status = 'glossary'; $entry.finalText = $g }
                    }
                    if ($entry.status -eq 'pending') {
                        $eid++
                        $mi = New-YakuMaskedItem -Id $eid -Text ([string]$it.text) -Direction $dirn -UnitMode $unit -Role $entry.role -Sheet $entry.sheet -Addr $entry.address -CtxText $entry.ctx -GroupKey ($f.fileKey + '::' + $entry.sheet) -StyleIds @($entry.styleIds)
                        $entry.engineId = $eid; $entry.masked = $mi.Masked; $entry.map = $mi.Map; $entry.maskedCount = [int]$mi.MaskedCount; $entry.ctxSheet = $mi.CtxSheet; $entry.ctxText = $mi.CtxText; $entry.ctxAddr = $mi.Addr
                    }
                    $all.Add($entry)
                }
            }
            if ($all.Count -eq 0) { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message '選んだシートに翻訳する文字がありません。') }
            $job.untranslatedItems = @($untrans.ToArray())
            Write-YakuAtomicJson -Path $itemsPath -Object @($all.ToArray()) -Depth 12
            $items = @(([IO.File]::ReadAllText($itemsPath) | ConvertFrom-Json))
            Save-YakuJobState $job
        }
        $byEngine = @{}
        foreach ($it in $items) { if ([int]$it.engineId -gt 0) { $byEngine[[string]$it.engineId] = $it } }
        Update-YakuJobProgress -Job $job -Items $items

        # ---- checkpoint
        $cpPath = Join-Path $dir 'checkpoint.json'
        $cp = Read-YakuJsonFile -Path $cpPath
        $doneBatches = @{}; $pass2Done = @{}; $pass2Plan = $null
        if ($null -ne $cp) {
            foreach ($b in @($cp.doneBatches)) { $doneBatches[[string]$b] = $true }
            foreach ($b in @($cp.pass2DoneChunks)) { $pass2Done[[string]$b] = $true }
            # Pass 2 のチャンク割当は Pass 1 完了時点で固定・保存したものを使う（再開時に自動補正で長さが変わってもズレない）。
            if ($cp.PSObject.Properties.Name -contains 'pass2Plan' -and $null -ne $cp.pass2Plan) {
                $pass2Plan = New-Object System.Collections.Generic.List[object]
                foreach ($c in @($cp.pass2Plan)) { $pass2Plan.Add([ordered]@{ chunk = [int]$c.chunk; ids = @(@($c.ids) | ForEach-Object { [int]$_ }) }) }
            }
            foreach ($p in @($cp.results)) {
                $it = $byEngine[[string]$p.engineId]
                if ($null -ne $it) { $it.status = [string]$p.status; $it.finalText = $p.finalText; $it.auditFlagged = [bool]$p.auditFlagged; $it.autoFixed = [bool]$p.autoFixed; $it.auditNote = [string]$p.auditNote; $it | Add-Member -NotePropertyName maskedFinal -NotePropertyValue ([string]$p.maskedFinal) -Force }
            }
        }
        $saveCheckpoint = {
            $res = @()
            foreach ($it in $items) {
                if ([int]$it.engineId -le 0 -or [string]$it.status -eq 'pending') { continue }
                $mf = ''; if ($it.PSObject.Properties.Name -contains 'maskedFinal') { $mf = [string]$it.maskedFinal }
                $res += [ordered]@{ engineId = [int]$it.engineId; status = [string]$it.status; finalText = $it.finalText; maskedFinal = $mf; auditFlagged = [bool]$it.auditFlagged; autoFixed = [bool]$it.autoFixed; auditNote = [string]$it.auditNote }
            }
            $plan = $null; if ($null -ne $pass2Plan) { $plan = @($pass2Plan.ToArray()) }
            Write-YakuAtomicJson -Path $cpPath -Object ([ordered]@{ jobId = $JobId; doneBatches = @($doneBatches.Keys); pass2DoneChunks = @($pass2Done.Keys); pass2Plan = $plan; results = $res; savedAtIso = (Get-YakuIsoNow) }) -Depth 10
        }

        # ---- Pass 1
        Set-YakuJobStatus $job 'translating_pass1'
        $engineItems = @()
        foreach ($it in $items) {
            if ([int]$it.engineId -le 0) { continue }
            $engineItems += [pscustomobject]@{ Id = [int]$it.engineId; Masked = [string]$it.masked; StyleIds = @($it.styleIds); Role = [string]$it.role; CtxSheet = [string]$it.ctxSheet; Addr = [string]$it.ctxAddr; CtxText = [string]$it.ctxText; GroupKey = ($it.fileKey + '::' + $it.sheet) }
        }
        $settings = $Shared.Settings
        $batches = Split-YakuBatches -Items $engineItems -MaxItems ([int]$Shared.Config.batchMaxItems) -MaxChars ([int]$Shared.Config.batchMaxChars)
        $budget = @{}
        for ($bi = 0; $bi -lt $batches.Count; $bi++) {
            if ($doneBatches.ContainsKey([string]$bi)) { continue }
            if (& $shouldCancel) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
            $batch = @($batches[$bi])
            $first = $byEngine[[string]$batch[0].Id]
            $job.currentPreview = ('{0} ! {1} — {2}を翻訳中…' -f $first.sheet, $first.address, $(if ($first.sourceText.Length -gt 24) { $first.sourceText.Substring(0, 24) } else { $first.sourceText }))
            $res = Invoke-YakuPass1Batch -Shared $Shared -Batch $batch -Direction $dirn -UnitMode $unit -SingleRetryBudget $budget -ShouldCancel $shouldCancel
            foreach ($k in $res.Keys) {
                $it = $byEngine[[string]$k]; $r = $res[$k]
                $it.status = [string]$r.Status
                if ($r.Status -eq 'kept_source') { $it.finalText = $null }
                else {
                    $it | Add-Member -NotePropertyName maskedFinal -NotePropertyValue ([string]$r.Text) -Force
                    $it.finalText = Complete-YakuTranslatedText -MaskedTranslation ([string]$r.Text) -Map (ConvertTo-YakuHashtable $it.map) -Direction $dirn
                }
            }
            $doneBatches[[string]$bi] = $true
            & $saveCheckpoint
            Update-YakuJobProgress -Job $job -Items $items
            Save-YakuJobState $job
        }

        # ---- Pass 2（別ターン監査・60 ペア／3,600 文字ずつ）
        Set-YakuJobStatus $job 'auditing_pass2'
        $newPair = {
            param($it)
            $mf = if ($it.PSObject.Properties.Name -contains 'maskedFinal') { [string]$it.maskedFinal } else { '' }
            return [pscustomobject]@{ Id = [int]$it.engineId; Masked = [string]$it.masked; Translation = $mf; StyleIds = $(if ([string]$it.status -eq 'ok') { @($it.styleIds) } else { @() }) }
        }
        if ($null -eq $pass2Plan) {
            # 初回：Pass 1 完了時点の訳文長でチャンクを確定し、項目ごとのチャンク番号を checkpoint に固定保存する。
            $pairs = @()
            foreach ($it in $items) {
                if ([int]$it.engineId -le 0 -or [string]$it.status -notin @('ok', 'style_fallback')) { continue }
                $ei = [pscustomobject]@{ Masked = [string]$it.masked }
                if (-not (Test-YakuNeedsPass2 $ei)) { continue }
                $pairs += (& $newPair $it)
            }
            $pass2Plan = New-Object System.Collections.Generic.List[object]
            $cur = New-Object System.Collections.Generic.List[int]; $chars = 0
            foreach ($p in $pairs) {
                $len = $p.Masked.Length + $p.Translation.Length
                if ($cur.Count -gt 0 -and ($cur.Count -ge [int]$Shared.Config.auditMaxPairs -or ($chars + $len) -gt [int]$Shared.Config.auditMaxChars)) { $pass2Plan.Add([ordered]@{ chunk = $pass2Plan.Count; ids = @($cur.ToArray()) }); $cur = New-Object System.Collections.Generic.List[int]; $chars = 0 }
                $cur.Add([int]$p.Id); $chars += $len
            }
            if ($cur.Count -gt 0) { $pass2Plan.Add([ordered]@{ chunk = $pass2Plan.Count; ids = @($cur.ToArray()) }) }
            $pass2Done = @{}
            & $saveCheckpoint
        }
        for ($ci = 0; $ci -lt $pass2Plan.Count; $ci++) {
            if ($pass2Done.ContainsKey([string]$ci)) { continue }
            if (& $shouldCancel) { throw (New-YakuCodedException -Code 'ERR_JOB_CANCELLED' -Message '中断しました。') }
            $job.currentPreview = ('別パス監査 {0} / {1}' -f ($ci + 1), $pass2Plan.Count)
            $chunkPairs = @()
            foreach ($eid in @($pass2Plan[$ci].ids)) {
                $it = $byEngine[[string]$eid]
                if ($null -eq $it -or [string]$it.status -notin @('ok', 'style_fallback')) { continue }
                $chunkPairs += (& $newPair $it)
            }
            if ($chunkPairs.Count -eq 0) { $pass2Done[[string]$ci] = $true; & $saveCheckpoint; continue }
            # チャンクは確定済みなので、内部で再分割させない（上限を十分大きくして 1 ターンで送る）。
            $p2 = Invoke-YakuPass2Audit -Shared $Shared -Pairs $chunkPairs -Direction $dirn -MaxPairs ([Math]::Max($chunkPairs.Count, [int]$Shared.Config.auditMaxPairs)) -MaxChars ([int]::MaxValue) -ShouldCancel $shouldCancel
            foreach ($k in $p2.Keys) {
                $it = $byEngine[[string]$k]; $r = $p2[$k]
                if ($r.AutoFixed) {
                    $it.autoFixed = $true
                    $it | Add-Member -NotePropertyName maskedFinal -NotePropertyValue ([string]$r.Text) -Force
                    $it.finalText = Complete-YakuTranslatedText -MaskedTranslation ([string]$r.Text) -Map (ConvertTo-YakuHashtable $it.map) -Direction $dirn
                } elseif ($r.Flagged) { $it.auditFlagged = $true; $it.auditNote = (Format-YakuAuditNote -FixType ([string]$r.FixType) -Note ([string]$r.Note) -Map (ConvertTo-YakuHashtable $it.map)) }
            }
            $pass2Done[[string]$ci] = $true
            & $saveCheckpoint
        }

        # ---- 書戻し・検証・公開
        Write-YakuAtomicJson -Path $itemsPath -Object @($items) -Depth 12
        Invoke-YakuRenderOutputs -Shared $Shared -Job $job -Items $items -Initial
        $job.completedAtIso = Get-YakuIsoNow
        $job.currentPreview = ''
        $incomplete = @($items | Where-Object { [string]$_.status -eq 'kept_source' }).Count -gt 0
        Set-YakuJobStatus $job $(if ($incomplete) { 'completed_incomplete' } else { 'completed' })
    } catch {
        $code = Get-YakuErrorCode $_
        Write-YakuLog ("file job stopped. job=$JobId code=$code " + $_.Exception.Message + ' ' + $_.ScriptStackTrace) 'WARN'
        if ($code -in @('ERR_JOB_CANCELLED', 'ERR_COPILOT_UNREACHABLE', 'ERR_COPILOT_SIGNIN_REQUIRED', 'ERR_COPILOT_LIMIT', 'ERR_COPILOT_CAPTCHA', 'ERR_COPILOT_BUSY', 'ERR_COPILOT_ERROR')) {
            $job.resumable = $true
            $job.currentPreview = ''
            if ($code -ne 'ERR_JOB_CANCELLED') { $job.error = [ordered]@{ code = $code; message = [string]$_.Exception.Data['YakuMessage']; detail = [string]$_.Exception.Data['YakuDetail']; meta = @{} } }
            Set-YakuJobStatus $job 'paused'
        } else {
            if ([string]::IsNullOrWhiteSpace($code)) { $code = 'ERR_OPENXML_INTEGRITY_FAILED' }
            $msg = [string]$_.Exception.Data['YakuMessage']
            if ([string]::IsNullOrWhiteSpace($msg)) { $msg = '翻訳を完了できませんでした。' }
            $job.error = [ordered]@{ code = $code; message = $msg; detail = [string]$_.Exception.Message; meta = @{} }
            $job.resumable = $false
            Set-YakuJobStatus $job 'failed'
        }
    } finally {
        $job.runningInProcess = $false
        $job.cancelRequested = $false
        Save-YakuJobState $job
    }
}

function Set-YakuObjectProperty {
    param($Object, [string]$Name, $Value)
    if ($Object -is [System.Collections.IDictionary]) { $Object[$Name] = $Value } else { $Object | Add-Member -NotePropertyName $Name -NotePropertyValue $Value -Force }
}

function ConvertTo-YakuHashtable {
    param($Object)
    if ($null -eq $Object) { return @{} }
    if ($Object -is [hashtable]) { return $Object }
    $h = @{}
    foreach ($p in $Object.PSObject.Properties) { $h[$p.Name] = $p.Value }
    return $h
}

function Get-YakuItemOverride {
    param($Item, [string]$Name)
    $o = $Item.overrides
    if ($null -eq $o) { return $null }
    if ($o -is [hashtable]) { if ($o.ContainsKey($Name)) { return $o[$Name] } else { return $null } }
    if ($o.PSObject.Properties.Name -contains $Name) { return $o.$Name }
    return $null
}

function Set-YakuItemOverride {
    param($Item, [string]$Name, $Value)
    $h = ConvertTo-YakuHashtable $Item.overrides
    $h[$Name] = $Value
    $Item.overrides = $h
}

function Invoke-YakuRenderOutputs {
    <#
      全項目の最終訳から各ファイルの出力を作り、OpenXML 検証に合格したものだけを公開する。
      -Initial：初回（自動レイアウト判定あり・出力名決定）／それ以外：S4 調整後の再生成。
      戻り値：ロック中で公開できなかった fileKey の一覧。
    #>
    param($Shared, $Job, $Items, [switch]$Initial, [string[]]$OnlyFileKeys = @())
    $dir = Get-YakuJobDir $Job.jobId
    $dirn = [string]$Job.directionResolved
    if ($Initial) { $Job.currentPreview = ''; Set-YakuJobStatus $Job 'writing_openxml' }
    $outputs = New-Object System.Collections.Generic.List[object]
    $locked = New-Object System.Collections.Generic.List[string]
    # 検証件数はファイル別に保持し、合算して台帳に出す（S4 で 1 ファイルだけ再生成しても他ファイル分が消えない）。
    $verifyCounts = @{}
    if ($null -ne $Job.verifyCounts) {
        if ($Job.verifyCounts -is [System.Collections.IDictionary]) { foreach ($k in @($Job.verifyCounts.Keys)) { $verifyCounts[[string]$k] = $Job.verifyCounts[$k] } }
        else { foreach ($p in $Job.verifyCounts.PSObject.Properties) { $verifyCounts[$p.Name] = $p.Value } }
    }
    foreach ($f in $Job.files) {
        $fk = [string]$f.fileKey
        $prevOut = @($Job.outputs | Where-Object { [string]$_.fileKey -eq $fk }) | Select-Object -First 1
        if ($OnlyFileKeys.Count -gt 0 -and $OnlyFileKeys -notcontains $fk) { if ($prevOut) { $outputs.Add($prevOut) }; continue }
        $reqItems = New-Object System.Collections.Generic.List[object]
        foreach ($it in @($Items | Where-Object { [string]$_.fileKey -eq $fk })) {
            $ov = Get-YakuItemOverride $it 'text'
            $text = if ($null -ne $ov) { [string]$ov } else { $it.finalText }
            $keep = ($null -eq $text)
            $r = [ordered]@{ itemId = [string]$it.localId; text = $text; keepSource = $keep; autoLayout = [bool]$Initial }
            if (-not $Initial) {
                $wr = $it.writeResult
                $w = Get-YakuItemOverride $it 'wrap'
                $fs = Get-YakuItemOverride $it 'fontSizePt'
                $r.wrap = [bool]($(if ($null -ne $w) { $w } elseif ($null -ne $wr) { [bool]$wr.wrapApplied } else { $false }))
                if ($null -ne $fs) { $r.fontSizePt = [double]$fs } elseif ($null -ne $wr -and $null -ne $wr.currentFontSizePt) { $r.fontSizePt = [double]$wr.currentFontSizePt }
            }
            $reqItems.Add($r)
        }
        $req = [ordered]@{ direction = $dirn; overflowMode = [string]$Job.overflowMode; items = @($reqItems.ToArray()) } | ConvertTo-Json -Depth 8 -Compress
        $tmp = Join-Path $dir ('render_' + $fk + '_' + [guid]::NewGuid().ToString('N').Substring(0, 6) + [string]$f.ext)
        $wres = [Yaku92.Api]::Write([string]$f.snapshot, $tmp, $req) | ConvertFrom-Json
        $byLocal = @{}; foreach ($x in @($wres.results)) { $byLocal[[string]$x.itemId] = $x }
        foreach ($it in @($Items | Where-Object { [string]$_.fileKey -eq $fk })) { if ($byLocal.ContainsKey([string]$it.localId)) { $it.writeResult = $byLocal[[string]$it.localId] } }
        if ($Initial) { $Job.currentPreview = ''; Set-YakuJobStatus $Job 'verifying_openxml' }
        $ver = [Yaku92.Api]::Verify([string]$f.snapshot, $tmp) | ConvertFrom-Json
        if (-not $ver.ok) {
            Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
            Write-YakuLog ("integrity failed: " + (@($ver.reasons) -join '; ')) 'ERROR'
            throw (New-YakuCodedException -Code 'ERR_OPENXML_INTEGRITY_FAILED' -Message '書き出したブックの検証で原本との不一致を検知したため、ファイルを出力しませんでした。' -Detail (@($ver.reasons) -join '; '))
        }
        $verifyCounts[$fk] = [ordered]@{ formula = [int]$ver.formulaCells; numeric = [int]$ver.numericCells }
        $verified = Join-Path $dir ('output_verified_' + $fk + [string]$f.ext)
        Move-Item -LiteralPath $tmp -Destination $verified -Force
        $incomplete = @($Items | Where-Object { [string]$_.fileKey -eq $fk -and [string]$_.status -eq 'kept_source' -and $null -eq (Get-YakuItemOverride $_ 'text') }).Count -gt 0
        if ($Initial -or $null -eq $prevOut) {
            $pub = Publish-YakuOutput -Job $Job -File $f -VerifiedPath $verified -Incomplete:$incomplete
            $outputs.Add($pub)
        } else {
            $o = [ordered]@{}; foreach ($p in $prevOut.PSObject.Properties) { $o[$p.Name] = $p.Value }
            if ($prevOut -is [System.Collections.IDictionary]) { $o = [ordered]@{}; foreach ($k in $prevOut.Keys) { $o[$k] = $prevOut[$k] } }
            $ok = Copy-YakuOverwriteOutput -Source $verified -Target ([string]$o.outputPath)
            $o.pendingUnpublishedChanges = (-not $ok)
            $o.incomplete = [bool]$incomplete
            if (-not $ok) { $locked.Add($fk) }
            $outputs.Add($o)
        }
    }
    $Job.outputs = @($outputs.ToArray())
    $verifyTotals = [ordered]@{ formula = 0; numeric = 0; ok = $true }
    foreach ($k in @($verifyCounts.Keys)) { $vc = $verifyCounts[$k]; $verifyTotals.formula += [int]$vc.formula; $verifyTotals.numeric += [int]$vc.numeric }
    $Job.verifyCounts = $verifyCounts
    $Job.verifyTotals = $verifyTotals
    # S4 の訳文調整で未解決の kept_source が 0 件になったら、ジョブを「完了」へ更新する。
    if (-not $Initial -and [string]$Job.status -eq 'completed_incomplete') {
        $unresolved = @($Items | Where-Object { [string]$_.status -eq 'kept_source' -and $null -eq (Get-YakuItemOverride $_ 'text') }).Count
        if ($unresolved -eq 0) { $Job.status = 'completed' }
    }
    Update-YakuLedgerAndReview -Job $Job -Items $Items
    Write-YakuAtomicJson -Path (Join-Path $dir 'items.json') -Object @($Items) -Depth 12
    Save-YakuJobState $Job
    return @($locked.ToArray())
}

function Copy-YakuOverwriteOutput {
    # アトミック上書き（一時名 → Replace）。Excel が開いていてロック中なら $false。
    param([string]$Source, [string]$Target)
    if (Test-YakuFileLocked -Path $Target) { return $false }
    $dir = Split-Path -Parent $Target
    $tmp = Join-Path $dir ('.yaku-tmp-' + [guid]::NewGuid().ToString('N') + [IO.Path]::GetExtension($Target))
    try {
        Copy-Item -LiteralPath $Source -Destination $tmp -Force
        if (Test-Path -LiteralPath $Target) { [IO.File]::Replace($tmp, $Target, [NullString]::Value) } else { [IO.File]::Move($tmp, $Target) }
        return $true
    } catch {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        return $false
    }
}

function Publish-YakuOutput {
    # 出力名：元名_EN.xlsx（未完了は _EN_INCOMPLETE）。ロック中なら (2),(3)… へ、書込不可ならドキュメント\Yakulingo へ。
    param($Job, $File, [string]$VerifiedPath, [switch]$Incomplete)
    $ext = [string]$File.ext
    $base = [IO.Path]::GetFileNameWithoutExtension([string]$File.name) + (Get-YakuOutputSuffix ([string]$Job.directionResolved))
    if ($Incomplete) { $base += '_INCOMPLETE' }
    $outDir = [string]$File.outputDir
    $fallback = $false
    if ([string]::IsNullOrWhiteSpace($outDir) -or -not (Test-YakuDirWritable -Dir $outDir)) { $outDir = Get-YakuDefaultOutputDir; $fallback = $true }
    $renamed = $false
    $n = 1
    while ($true) {
        $name = if ($n -eq 1) { $base + $ext } else { '{0} ({1}){2}' -f $base, $n, $ext }
        $target = Join-Path $outDir $name
        if (Test-YakuFileLocked -Path $target) { $n++; $renamed = $true; if ($n -gt 50) { throw (New-YakuCodedException -Code 'ERR_OUTPUT_LOCKED_BY_EXCEL' -Message '出力先のファイルがすべて開かれています。') }; continue }
        if (Copy-YakuOverwriteOutput -Source $VerifiedPath -Target $target) { break }
        $n++; $renamed = $true
        if ($n -gt 50) { throw (New-YakuCodedException -Code 'ERR_OUTPUT_LOCKED_BY_EXCEL' -Message '出力先に保存できませんでした。') }
    }
    return [ordered]@{ fileKey = [string]$File.fileKey; sourceName = [string]$File.name; outputPath = $target; outputName = $name; incomplete = [bool]$Incomplete; fallbackUsed = $fallback; renamedDueToLock = $renamed; pendingUnpublishedChanges = $false }
}

function Format-YakuCount { param([long]$N) return $N.ToString('#,0', [Globalization.CultureInfo]::InvariantCulture) }

function Update-YakuLedgerAndReview {
    param($Job, $Items)
    $review = New-Object System.Collections.Generic.List[object]
    $prev = @{}
    foreach ($r in @($Job.reviewItems)) { if ($null -ne $r) { $prev[[string]$r.itemId] = $r } }
    $numTotal = 0; $numMatched = 0; $autoFixed = 0; $flagged = 0; $layout = 0
    foreach ($it in $Items) {
        $mc = [int]$it.maskedCount
        $hasOverrideText = $null -ne (Get-YakuItemOverride $it 'text')
        $numTotal += $mc
        if ([string]$it.status -ne 'kept_source' -or $hasOverrideText) { $numMatched += $mc }
        if ([bool]$it.autoFixed) { $autoFixed++ }
        if ([bool]$it.auditFlagged) { $flagged++ }
        $wr = $it.writeResult
        $reason = $null; $severity = 'warn'
        if ([string]$it.status -eq 'kept_source' -and -not $hasOverrideText) { $reason = 'numeric_mismatch_kept_source'; $severity = 'error' }
        elseif ($null -ne $wr -and [string]$wr.reasonCode -in @('length_overflow', 'height_overflow_risk', 'font_shrunk')) { $reason = [string]$wr.reasonCode }
        elseif (([string]$it.status -eq 'style_fallback' -or [bool]$it.presetFallback -or ($null -ne $wr -and [bool]$wr.styleFallback)) -and -not $hasOverrideText) { $reason = 'style_span_fallback' }
        elseif ([bool]$it.auditFlagged) { $reason = 'audit_flagged_manual_check' }
        if ($null -eq $reason) {
            if ($prev.ContainsKey([string]$it.itemId)) { $reason = [string]$prev[[string]$it.itemId].reasonCode; $severity = [string]$prev[[string]$it.itemId].severity } else { continue }
        }
        if ($reason -in @('length_overflow', 'height_overflow_risk', 'font_shrunk', 'style_span_fallback')) { $layout++ }
        $current = Get-YakuItemOverride $it 'text'
        if ($null -eq $current) { $current = if ($null -ne $it.finalText) { [string]$it.finalText } else { [string]$it.sourceText } }
        $current = [regex]::Replace([string]$current, '⟪/?s\d+⟫', '')
        $ratio = if ($null -ne $wr -and $null -ne $wr.ratio) { [double]$wr.ratio } else { 0 }
        $label = Get-YakuReasonLabel -Code $reason -Ratio $ratio
        if ($reason -eq 'audit_flagged_manual_check' -and -not [string]::IsNullOrWhiteSpace([string]$it.auditNote)) { $label = [string]$it.auditNote }
        $resolved = $false
        if ($prev.ContainsKey([string]$it.itemId)) { $resolved = [bool]$prev[[string]$it.itemId].resolved }
        if ([bool]$it.resolved) { $resolved = $true }
        $orig = if ($null -ne $wr -and $null -ne $wr.originalFontSizePt) { [double]$wr.originalFontSizePt } else { [double]$it.fontSizePt }
        $curSz = if ($null -ne $wr -and $null -ne $wr.currentFontSizePt) { [double]$wr.currentFontSizePt } else { $orig }
        $isCell = [string]$it.targetKind -eq 'cell'
        $review.Add([ordered]@{
            itemId = [string]$it.itemId; fileKey = [string]$it.fileKey; sheetName = [string]$it.sheet; targetKind = [string]$it.targetKind; address = [string]$it.address; role = [string]$it.role
            severity = $severity; reasonCode = $reason; reasonLabel = $label; sourceText = [string]$it.sourceText; currentText = $current; proposedShortText = $it.proposedShortText
            protectedTokens = @(Get-YakuItemProtectedTokens -Item $it -CurrentText $current); wrapApplied = [bool]($null -ne $wr -and [bool]$wr.wrapApplied)
            originalFontSizePt = $orig; currentFontSizePt = $curSz
            canWrap = [bool]($isCell -and -not ($null -ne $wr -and [bool]$wr.wrapApplied)); canShrink = [bool]($isCell -and ($curSz - 0.5) -ge 7.0); resolved = $resolved
        })
    }
    $sorted = @($review.ToArray() | Sort-Object @{ Expression = { if ($_.severity -eq 'error') { 0 } else { 1 } } }, @{ Expression = { $_.fileKey } }, @{ Expression = { $_.sheetName } })
    $Job.reviewItems = $sorted
    $untrans = 0; foreach ($u in @($Job.untranslatedItems)) { $untrans += [int]$u.count }
    $vt = $Job.verifyTotals
    $structTotal = if ($null -ne $vt) { [int]$vt.formula + [int]$vt.numeric } else { 0 }
    $ledger = [ordered]@{
        structureFormulaVba = [ordered]@{ state = 'ok'; matched = $structTotal; total = $structTotal; label = ('{0} / {1} 不変' -f (Format-YakuCount $structTotal), (Format-YakuCount $structTotal)) }
        inlineNumbersAndSigns = [ordered]@{ state = $(if ($numMatched -eq $numTotal) { 'ok' } else { 'error' }); matched = $numMatched; total = $numTotal; label = ('{0} / {1} 一致' -f (Format-YakuCount $numMatched), (Format-YakuCount $numTotal)) }
        completenessAudit = [ordered]@{ state = $(if ($flagged -eq 0) { 'ok' } else { 'warn' }); autoFixed = $autoFixed; flagged = $flagged; label = ('別パス監査 完了（自動補正 {0} 件・要確認 {1} 件）' -f $autoFixed, $flagged) }
        layoutReviewCandidates = [ordered]@{ state = $(if ($layout -eq 0) { 'ok' } else { 'warn' }); count = $layout; label = ('{0} 箇所' -f $layout) }
        untranslatedProtected = [ordered]@{ state = $(if ($untrans -eq 0) { 'ok' } else { 'info' }); count = $untrans; label = ('{0} 箇所' -f $untrans) }
    }
    $Job.ledger = $ledger
}

# ---------------------------------------------------------------- 中断・破棄・S4 調整

function Stop-YakuFileJob {
    param($Shared, [string]$JobId)
    $job = Get-YakuJob -Shared $Shared -JobId $JobId
    if ($null -eq $job) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ジョブが見つかりません。') }
    if ($script:YakuActiveStatuses -contains [string]$job.status) {
        $job.cancelRequested = $true
        $dl = New-YakuDeadline -Seconds 60
        while ([bool]$job.runningInProcess -and -not (Test-YakuDeadlineExpired -Deadline $dl)) { Start-Sleep -Milliseconds 150 }
    }
    return $job
}

function Remove-YakuFileJob {
    param($Shared, [string]$JobId)
    $job = Get-YakuJob -Shared $Shared -JobId $JobId
    if ($null -eq $job) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ジョブが見つかりません。') }
    if ($script:YakuActiveStatuses -contains [string]$job.status) { $null = Stop-YakuFileJob -Shared $Shared -JobId $JobId }
    $job.status = 'cancelled'; $job.resumable = $false
    Save-YakuJobState $job
    if ($Shared.ActiveJobId -eq $JobId) { $Shared.ActiveJobId = $null }
    return $job
}

function Get-YakuJobItems {
    param([string]$JobId)
    return @(([IO.File]::ReadAllText((Join-Path (Get-YakuJobDir $JobId) 'items.json')) | ConvertFrom-Json))
}

function New-YakuLockedError {
    param($Job, [string]$FileKey)
    $o = @($Job.outputs | Where-Object { [string]$_.fileKey -eq $FileKey }) | Select-Object -First 1
    $path = [string]$o.outputPath
    $ex = New-YakuCodedException -Code 'ERR_OUTPUT_LOCKED_BY_EXCEL' -Message 'このファイルは現在 Excel で開かれているため上書きできません。' -Detail $path
    $ex.Data['YakuMeta'] = [ordered]@{ lockedPath = $path; suggestedCopyPath = (Get-YakuAdjustedCopyPath -Path $path); pendingSavedInSession = $true }
    return $ex
}

function Get-YakuAdjustedCopyPath {
    param([string]$Path)
    $dir = Split-Path -Parent $Path
    # 既に「_調整済」「_調整済 (2)」の名前なら、それを外してから採番する（_調整済_調整済 の連鎖を防ぐ）。
    $stem = [regex]::Replace([IO.Path]::GetFileNameWithoutExtension($Path), '_調整済(\s*\(\d+\))?$', '')
    $base = $stem + '_調整済'
    $ext = [IO.Path]::GetExtension($Path)
    $n = 1
    while ($true) {
        $name = if ($n -eq 1) { $base + $ext } else { '{0} ({1}){2}' -f $base, $n, $ext }
        $p = Join-Path $dir $name
        if (-not (Test-Path -LiteralPath $p)) { return $p }
        $n++
    }
}

function Invoke-YakuReviewAction {
    param($Shared, [string]$JobId, $Body)
    $job = Get-YakuJob -Shared $Shared -JobId $JobId
    if ($null -eq $job) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ジョブが見つかりません。') }
    if ([string]$job.status -notin @('completed', 'completed_incomplete')) { throw (New-YakuCodedException -Code 'ERR_JOB_ALREADY_RUNNING' -Message '翻訳の完了後に操作してください。') }
    $items = Get-YakuJobItems -JobId $JobId
    $it = @($items | Where-Object { [string]$_.itemId -eq [string]$Body.itemId }) | Select-Object -First 1
    if ($null -eq $it) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '確認候補が見つかりません。' -Detail ([string]$Body.itemId)) }
    $action = [string]$Body.action
    $dirn = [string]$job.directionResolved
    $rewrite = $false
    switch ($action) {
        'propose_short' {
            $current = Get-YakuItemOverride $it 'text'
            if ($null -eq $current) { $current = [string]$it.finalText }
            if ([string]::IsNullOrWhiteSpace($current)) { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message '短縮できる訳文がありません。') }
            $map = ConvertTo-YakuHashtable $it.map
            $masked = if ([string]::IsNullOrWhiteSpace([string]$it.masked)) { (New-YakuMaskedItem -Id 1 -Text ([string]$it.sourceText) -Direction $dirn -UnitMode ([string]$job.unitMode) -Role ([string]$it.role)) } else { $null }
            if ($null -ne $masked) { $map = $masked.Map; $maskedSource = $masked.Masked } else { $maskedSource = [string]$it.masked }
            $maskedCur = ConvertTo-YakuMaskedWithMap -Text ([regex]::Replace($current, '⟪/?s\d+⟫', '')) -Map $map
            $proposal = $null
            for ($a = 1; $a -le 2 -and $null -eq $proposal; $a++) {
                $rid = New-YakuRequestId
                $plainMaskedSource = [regex]::Replace($maskedSource, '⟪/?s\d+⟫', '')
                $raw = Invoke-YakuTranslatorTurn -Shared $Shared -Prompt (New-YakuShortenPrompt -MaskedSource $plainMaskedSource -MaskedCurrent $maskedCur -Role ([string]$it.role) -RequestId $rid -Direction $dirn) -RequestId $rid -Kind 'shorten' -Direction $dirn
                $parsed = ConvertFrom-YakuItemResponse -Text $raw -RequestId $rid
                if (-not $parsed.Items.ContainsKey('1')) { continue }
                # 通常訳と同じ決定論的監査（NG 語・未訳・空訳）→ 論理保存判定の順に通す。
                $chk = Test-YakuShortenCandidate -MaskedSource $plainMaskedSource -Previous $maskedCur -Candidate ([string]$parsed.Items['1']) -Direction $dirn
                if ($chk.Ok) { $proposal = Complete-YakuTranslatedText -MaskedTranslation ([string]$chk.Text) -Map $map -Direction $dirn }
            }
            $it.proposedShortText = $proposal
        }
        'apply_text' {
            $new = [string]$Body.newText
            $current = Get-YakuItemOverride $it 'text'
            if ($null -eq $current) { $current = if ($null -ne $it.finalText) { [string]$it.finalText } else { [string]$it.sourceText } }
            $curPlain = [regex]::Replace([string]$current, '⟪/?s\d+⟫', '')
            # 原文のまま残った kept_source は換算済みの表記（(461) oku 等）で数値の欠落を検査する（▲461億円 の 461 と比べない）。
            if ([string]$it.status -eq 'kept_source' -and $null -eq (Get-YakuItemOverride $it 'text') -and -not [string]::IsNullOrWhiteSpace([string]$it.masked)) {
                $curPlain = Restore-YakuNumericMask -Text ([regex]::Replace([string]$it.masked, '⟪/?s\d+⟫', '')) -Map (ConvertTo-YakuHashtable $it.map)
            }
            $chk = Test-YakuReviewEditNumbers -SourceText ([string]$it.sourceText) -CurrentText $curPlain -NewText $new
            if (-not $chk.Ok) {
                $ex = New-YakuCodedException -Code 'ERR_REVIEW_NUMBER_MISSING' -Message ('原文の数値「' + ($chk.Missing -join '」「') + '」が抜けています。') -Detail ($chk.Missing -join ',')
                $ex.Data['YakuMeta'] = [ordered]@{ missingTokens = @($chk.Missing) }
                throw $ex
            }
            if ([string]::IsNullOrWhiteSpace($new)) { throw (New-YakuCodedException -Code 'ERR_REVIEW_NUMBER_MISSING' -Message '訳文が空です。') }
            Set-YakuItemOverride $it 'text' $new
            $rewrite = $true
        }
        'apply_wrap' { if ([string]$it.targetKind -ne 'cell') { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message 'セル以外には折り返しを適用できません。') }; Set-YakuItemOverride $it 'wrap' $true; $rewrite = $true }
        'apply_shrink' {
            if ([string]$it.targetKind -ne 'cell') { throw (New-YakuCodedException -Code 'ERR_NO_TRANSLATABLE_ITEMS' -Message 'セル以外には縮小を適用できません。') }
            $sz = [double]$Body.fontSizePt
            if ($sz -lt 7.0) { throw (New-YakuCodedException -Code 'ERR_REVIEW_NUMBER_MISSING' -Message '7.0pt 未満には縮小できません。') }
            Set-YakuItemOverride $it 'fontSizePt' ([Math]::Round($sz * 2) / 2)
            $rewrite = $true
        }
        'dismiss' { $it.resolved = $true }
        default { throw (New-YakuCodedException -Code 'ERR_FILE_UNSUPPORTED_FORMAT' -Message '不明な操作です。' -Detail $action) }
    }
    if ($action -in @('apply_text', 'apply_wrap', 'apply_shrink')) { $it.resolved = $true }
    $locked = @()
    if ($rewrite) {
        $rendered = @(Invoke-YakuRenderOutputs -Shared $Shared -Job $job -Items $items -OnlyFileKeys @([string]$it.fileKey))
        $locked = @($rendered | Where-Object { $_ -is [string] -and $_ -match '^f_\d+$' })
        Write-YakuLog ("review-action rendered: " + (@($rendered | ForEach-Object { if ($null -eq $_) { 'null' } else { $_.GetType().Name + ':' + [string]$_ } }) -join ' | '))
    } else {
        Update-YakuLedgerAndReview -Job $job -Items $items
        Write-YakuAtomicJson -Path (Join-Path (Get-YakuJobDir $JobId) 'items.json') -Object @($items) -Depth 12
        Save-YakuJobState $job
    }
    $view = @($job.reviewItems | Where-Object { [string]$_.itemId -eq [string]$it.itemId }) | Select-Object -First 1
    if ($null -ne $view -and $action -eq 'propose_short') { $view.proposedShortText = $it.proposedShortText }
    if ($locked.Count -gt 0) { throw (New-YakuLockedError -Job $job -FileKey $locked[0]) }
    return [ordered]@{ ok = $true; status = [string]$job.status; item = $view; ledger = $job.ledger; outputs = @($job.outputs) }
}

function Invoke-YakuPublishPending {
    param($Shared, [string]$JobId, $Body)
    $job = Get-YakuJob -Shared $Shared -JobId $JobId
    if ($null -eq $job) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message 'ジョブが見つかりません。') }
    $fk = [string]$Body.fileKey
    $verified = Join-Path (Get-YakuJobDir $JobId) ('output_verified_' + $fk + ([string](@($job.files | Where-Object { [string]$_.fileKey -eq $fk }) | Select-Object -First 1).ext))
    if (-not (Test-Path -LiteralPath $verified)) { throw (New-YakuCodedException -Code 'ERR_FILE_NOT_FOUND' -Message '保存待ちの調整がありません。') }
    $outs = New-Object System.Collections.Generic.List[object]
    $target = $null
    foreach ($o0 in @($job.outputs)) {
        $o = [ordered]@{}
        if ($o0 -is [System.Collections.IDictionary]) { foreach ($k in $o0.Keys) { $o[$k] = $o0[$k] } } else { foreach ($p in $o0.PSObject.Properties) { $o[$p.Name] = $p.Value } }
        if ([string]$o.fileKey -eq $fk) {
            if ([string]$Body.mode -eq 'save_as_new') {
                $newPath = Get-YakuAdjustedCopyPath -Path ([string]$o.outputPath)
                Copy-Item -LiteralPath $verified -Destination $newPath -Force
                $o.outputPath = $newPath; $o.outputName = [IO.Path]::GetFileName($newPath); $o.renamedDueToLock = $true; $o.pendingUnpublishedChanges = $false
            } else {
                if (-not (Copy-YakuOverwriteOutput -Source $verified -Target ([string]$o.outputPath))) { $job.outputs = @($job.outputs); throw (New-YakuLockedError -Job $job -FileKey $fk) }
                $o.pendingUnpublishedChanges = $false
            }
            $target = [string]$o.outputPath
        }
        $outs.Add($o)
    }
    $job.outputs = @($outs.ToArray())
    Save-YakuJobState $job
    if ([bool]$Body.openInExcel -and $null -ne $target -and [string]$env:YAKULINGO_NO_SHELL_OPEN -ne '1') { Start-Process -FilePath $target | Out-Null }
    return [ordered]@{ ok = $true; outputs = @($job.outputs) }
}
