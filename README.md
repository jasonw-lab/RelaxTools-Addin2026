# RelaxTools-Addin 2026 (RelaxToolsNext)

[![.NET](https://img.shields.io/badge/.NET-8.0-512BD4)](https://dotnet.microsoft.com/)
[![Excel-DNA](https://img.shields.io/badge/Excel--DNA-1.10-217346)](https://excel-dna.net/)
[![Status](https://img.shields.io/badge/phase-0%20MVP%20Code%20complete-green)]()
[![Tests](https://img.shields.io/badge/tests-105%20passing-brightgreen)]()

VBA 実装の Excel アドイン [RelaxTools-Addin](https://software.opensquare.net/relaxtools/) (2022年7月で更新停滞) の事実上の後継として、C# / .NET 8 + Excel-DNA で再構築する個人開発プロジェクト。

> **Phase 0 ステータス (2026-05-08 時点)**: 全 7 機能の Code 実装完了 (累計 14h / 80h 予算)。Session 8 統合テスト実行中。詳細は `docs/06_progress.md` / `docs/10_session8-smoke-checklist.md`。

## Phase 0 MVP 7 機能（全て Code 実装済）

| ID | 機能 | リボン位置 | 主な技術 |
|---|---|---|---|
| F-MVP-01 | リボン UI 骨組み | （4 グループ 11 ボタン） | Fluent Ribbon XML |
| F-MVP-02 | 全シート A1 保存 | セル操作 | Excel.Application + Worksheet ループ |
| F-MVP-03 | 文字種変換 (6 モード) | 文字列処理 | Unicode シフト + ASCII 範囲計算 |
| F-MVP-04 | 十字カーソル | セル操作 | 条件付き書式 (`=ROW()=CELL("row")`) |
| F-MVP-05 | 認め印 | セル操作 | Shapes.AddShape + 縦書き TextFrame2 |
| F-MVP-06 | 段落番号 (1.1.1) | データ整形 | IndentLevel ベース + 階層番号生成 (idempotent) |
| F-MVP-07 | ライセンス認証スケルトン | 設定 | `LicenseTier` enum + `[ProFeature]` 属性 |

## 開発環境

| 項目 | バージョン |
|---|---|
| OS | Windows 10 (1809+) / Windows 11 |
| .NET SDK | 8.0 (LTS) または 9.0 |
| .NET ランタイム | .NET 8 Desktop Runtime |
| IDE | Visual Studio 2022 (Community 以上) |
| Excel | Microsoft 365 / 2019 / 2021（32bit / 64bit 両対応） |

## ビルド手順

```powershell
# テンプレート初回導入（プロジェクト clone 後 1 回のみ）
dotnet new install ExcelDna.Templates

# ビルド
dotnet build RelaxTools.sln -c Debug
```

ビルド成果物は `src/RelaxToolsNext/bin/Debug/net8.0-windows/` に生成される。

| ファイル | 用途 |
|---|---|
| `RelaxToolsNext-AddIn.xll` | 32bit Excel 用（開発時） |
| `RelaxToolsNext-AddIn64.xll` | 64bit Excel 用（開発時） |
| `publish/RelaxToolsNext-AddIn-packed.xll` | 32bit 配布用（依存 DLL を内包） |
| `publish/RelaxToolsNext-AddIn64-packed.xll` | 64bit 配布用（依存 DLL を内包） |

## Excel への読込手順

1. Excel を起動
2. ファイル → オプション → アドイン → 一番下「管理: Excel アドイン」→ **設定**
3. 参照 → 上記 `.xll` を選択（64bit Excel なら `*64.xll`）
4. 「RelaxToolsNext」タブが表示され、`My Button` を押すと `Hello!` ダイアログが出れば成功

> **トラブルシュート**:
> - 32bit / 64bit を Excel と合わせる（不一致だとロード失敗）
> - 信頼できる場所に置くか、Trust Center で `.xll` を許可
> - `.NET 8 Desktop Runtime` がインストールされている必要あり

## ディレクトリ構成（Phase 0 MVP）

```
RelaxTools2026/
├── RelaxTools.sln
├── src/RelaxToolsNext/
│   ├── RelaxToolsNext.csproj
│   ├── MyRibbon.cs            # リボンハンドラ
│   ├── MyCommands.cs          # Excel-DNA Command (UDF Macro)
│   ├── MyFunctions.cs         # Excel-DNA UDF (関数)
│   ├── RibbonResources/
│   │   ├── Ribbon.xml         # リボン UI 定義
│   │   └── Image1.png
│   ├── Features/              # 機能別フォルダ（MVP 7 機能）
│   │   ├── A1Save/
│   │   ├── CharConvert/
│   │   ├── CrossCursor/
│   │   ├── Hanko/
│   │   └── ParagraphNumber/
│   ├── License/
│   └── UI/
├── tests/                     # xUnit テスト（Phase 1 で本格化）
└── docs/
    ├── feature/               # 戦略文書（市場調査・ADR・要件・進行ガイド）
    └── 06_progress.md         # 日次進捗ログ
```

Phase 1 着手時に ADR-008 の 7 プロジェクト構成へリファクタリング予定。

## ライセンス

All Rights Reserved（Phase 0）。商用化フェーズで正式ライセンスを定義予定。
