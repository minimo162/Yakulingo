# YakuLingo（ECM資料英訳ツール）

現行版は `v0.0.1` です。業務版 Microsoft 365 Copilot を使って、文章、Excel、CSV、PDF、画面の選択範囲を翻訳します。Windows PowerShell 5.1、.NET Framework 4.8、Microsoft Edge が必要です。

## 起動と更新

1. 共有フォルダの `YakuLingo起動.cmd` を開きます。
2. 初回は「サインインを確認」を選び、設定画面から業務版 Copilot にサインインします。
3. 翻訳結果は画面を閉じる前に保存してください。操作方法と送信内容は [利用ガイド](v0.0.1/README.md) を参照してください。

標準の配布方法は共有フォルダの `bootstrap.ps1` です。`current.txt` が指す版をローカルに複製し、初回導入時に `manifest.json` のサイズと SHA-256 を照合します。共有先の更新は次回起動時に反映されます。

[minimo162/Yakulingo の最新の正式リリース](https://github.com/minimo162/Yakulingo/releases/latest)（タグ例 `v0.0.1`）からの更新確認は既定で有効です。起動時に新版を自動で確認し、適用は設定画面で行います。起動前に環境変数 `YAKULINGO_V0_PUBLIC_UPDATE=0` を設定すると、更新の確認と適用を無効にできます。

## 開発と配布

| 場所 | 内容 |
| --- | --- |
| `v0.0.1/app/src/` | 起動、ローカル HTTP サーバー、翻訳、ファイル処理 |
| `v0.0.1/app/www/` | Edge で表示する HTML、CSS、JavaScript |
| `v0.0.1/app/config/settings.default.json` | 設定の既定値 |
| `v0.0.1/app/data/`、`v0.0.1/app/prompts/` | 同梱用語集とプロンプト |
| `v0.0.1/dev/` | 開発用の検査とテスト。配布対象外 |

配布前に Windows PowerShell 5.1 で `v0.0.1/dev/Check-Encoding.ps1` と回帰テストを実行します。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\v0.0.1\dev\Check-Encoding.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\v0.0.1\dev\Invoke-Phase1Tests.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\v0.0.1\dev\Invoke-Phase2Tests.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\v0.0.1\dev\Invoke-Phase3Tests.ps1
```

現行版のテキストは UTF-8 BOM 付き、改行は CRLF で保存します。`YakuLingo.cmd` は ASCII と CRLF を維持します。
配布物は `New-YakuUploadFolder.ps1` でリポジトリ外に生成します。[共有フォルダ配置手順](共有フォルダ配置手順.md) に従って内容を確認してください。

- 本リポジトリの `.gitattributes` で改行コードの自動変換を無効化しています。配布物のバイト列をそのまま保持してください。
