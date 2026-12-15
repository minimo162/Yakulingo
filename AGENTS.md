# AGENTS.md

- M365 Copilot の異常通知（上限・混雑・エラー・セキュリティ確認）の検知は会話の吹き出し内を除外し、上限判定は新規チャット確立後に行う。

- 現行版の PowerShell・プロンプト・Web 資産・設定テンプレートは UTF-8 BOM と eol-baseline.txt の改行形式を維持し、配布前に Windows PowerShell 5.1 で V91.60/app/tools/Check-Encoding.ps1 を通す。
- 配布物は New-YakuUploadFolder.ps1 でリポジトリ外に生成する。
