# AGENTS.md

- M365 Copilot の異常通知（上限・混雑・エラー・セキュリティ確認）の検知は会話の吹き出し内を除外し、上限判定は新規チャット確立後に行う。

- 現行版の PowerShell・プロンプト・Web 資産・設定テンプレートは UTF-8 BOM と eol-baseline.txt の改行形式を維持し、配布前に Windows PowerShell 5.1 で V91.60/app/tools/Check-Encoding.ps1 を通す。
- 配布は New-YakuUploadFolder.ps1 でリポジトリ外に生成し、通常ビルドでは verify-yakulingo の Fast と証跡ゲート通過を必須とする。
- 通常修正は Fast、Copilot・Office COM・起動ラッパーの変更およびリリース前は Live も実行し、要求 Tier の Test-VerifyEvidence.ps1 が exit 0 と VERIFY-EVIDENCE-OK を返した時点で完了とする。
- Claude 用スキルのジャンクションはリポジトリ直下で `New-Item -ItemType Directory -Path .claude/skills -Force; New-Item -ItemType Junction -Path .claude/skills/verify-yakulingo -Target (Resolve-Path .agents/skills/verify-yakulingo).Path` で再作成する。
