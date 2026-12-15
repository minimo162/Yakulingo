---
name: verify-yakulingo
description: 【旧情報・現役ゲートではない】Verify the distributed YakuLingo launcher, browser UI and translation outputs on Windows.
---
# YakuLingo 配布検証

※旧情報（2026-12-13 TAKT machine-checks 一本化により pstack 必須化・Test-VerifyEvidence.ps1 は廃止。自宅 M365 Tier Live 等の一部検証スクリプト参照用としてのみ一時保持）

リポジトリ直下から Windows PowerShell 5.1 で実行します。Python 3.10 以上、既存の Microsoft Edge、Python の playwright と openpyxl、共通 assert-evidence スキルが必要です。Fast の Excel 経路は現行版の実行環境に従います。

```powershell
$skill = '.agents/skills/verify-yakulingo'
& "$skill/scripts/Invoke-Verify.ps1" -Tier Fast
$gate = Join-Path $env:USERPROFILE '.agents/skills/assert-evidence/scripts/Test-VerifyEvidence.ps1'
& $gate -RepoRoot (Get-Location).Path -RequiredTier fast -RequiredFeatureIds @('F-01','F-02') -ScanPaths "$skill/fixtures"
```

通常変更は Fast を実行します。Copilot・Office COM・起動ラッパーを変更した場合とリリース前は Live を直列で実行します。Live は同じ入口に `-Tier Live` を指定し、専用 Edge で自宅の M365 Copilot Business を使用します。Excel の合成5行を1バッチで送り、数値・書式・訳語を照合します。テキストと CSV の個別経路は Fast が検証します。Live の必須 Feature ID は F-02 です。

証跡は `.verify-evidence/` に保存されます。共通ゲートの exit 0 と `VERIFY-EVIDENCE-OK` を確認します。出口コードは 10 が前提条件、20 が起動、30 が操作、40 がタイムアウト、50 が孤児、60 が無効な証跡です。

社内固有の残る境界は [未検証境界](boundaries/UNVERIFIED_BOUNDARIES.md) を参照してください。
