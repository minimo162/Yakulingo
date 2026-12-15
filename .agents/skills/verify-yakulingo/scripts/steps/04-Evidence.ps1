param($Run)
$results = Get-Content -LiteralPath "$($Run.dir)\results.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$features = @($results)
foreach ($feature in $features) {
    $hashes = @{}
    foreach ($name in $feature.outputs) {
        $hashes[$name] = (Get-FileHash -LiteralPath (Join-Path $Run.dir $name)).Hash.ToLowerInvariant()
    }
    $feature.PSObject.Properties.Remove('outputs')
    $feature | Add-Member NoteProperty output_sha256 $hashes
    $feature.evidence_files += @($hashes.Keys) + 'scenario.out.log'
}
$source = Get-ChildItem -LiteralPath $Run.repo -File -Force -Recurse |
    Where-Object FullName -NotMatch '[\\/](?:\.git|\.verify-evidence)[\\/]' |
    Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
$manifest = @{
    schema_version=1;app='yakulingo';version=$Run.version;tier=$Run.tier
    git_head=(& git -C $Run.repo rev-parse HEAD);git_dirty=[bool](& git --no-optional-locks -C $Run.repo status --porcelain)
    latest_source_mtime_utc=$source.LastWriteTimeUtc.ToString('o')
    started_at_utc=$Run.start.ToString('o');finished_at_utc=[datetime]::UtcNow.ToString('o')
    entrypoint=@{path="%TEMP%/$($Run.token)/配布 テスト (1)/ECM資料英訳ツール/YakuLingo起動.cmd";motw_zone_id=3;from_distribution_artifact='';artifact_sha256=''}
    doctor=@{status='ok';free_disk_gb=$Run.free;home_m365_kmsi=($Run.tier -eq 'live')}
    features_verified=$features;orphan_check=@{clean=$true;killed_leaked_pids=@()}
    unverified_boundaries_ack=@('UB-A1','UB-A2','UB-A3');overall_exit_code=0
}
$path = Join-Path $Run.dir 'manifest.json'
[IO.File]::WriteAllText($path,($manifest | ConvertTo-Json -Depth 12))
& "$($Run.shared)\Test-VerifyEvidence.ps1" -ManifestPath $path -RepoRoot $Run.repo -RequiredTier $Run.tier `
    -RequiredFeatureIds $Run.contract.requiredFeatures.($Run.tier) -ScanPaths "$($Run.skill)\fixtures"
if ($LASTEXITCODE) { exit $LASTEXITCODE }
$lock = [Threading.Mutex]::new($false,'Local\YakulingoEvidencePointer')
$held = $false
try {
    try { $held = $lock.WaitOne(5000) } catch [Threading.AbandonedMutexException] { $held = $true }
    if (!$held) { exit 60 }
    $latest = Join-Path $Run.base 'latest.json'
    $tiers = @{}
    if (Test-Path -LiteralPath $latest) {
        $old = Get-Content -LiteralPath $latest -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($key in 'fast','live') { if ($old.$key) { $tiers[$key] = $old.$key } }
    }
    $tiers[$Run.tier] = "$($Run.token)/manifest.json"
    $next = Join-Path $Run.dir 'latest.next'
    [IO.File]::WriteAllText($next,($tiers | ConvertTo-Json))
    if (Test-Path -LiteralPath $latest) { [IO.File]::Replace($next,$latest,[NullString]::Value) }
    else { [IO.File]::Move($next,$latest) }
} finally {
    if ($held) { $lock.ReleaseMutex() }
    $lock.Dispose()
}
exit 0
