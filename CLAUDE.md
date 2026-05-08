# CLAUDE.md — RelaxTools2026 プロジェクト規約

このファイルは Claude Code が本リポジトリで作業する際の常時参照ガイド。

## プロジェクト概要

- **何を作っているか**: VBA 製アドイン RelaxTools-Addin (2022年7月で更新停滞) の C# / .NET 8 + Excel-DNA 後継ツール
- **誰が作るか**: 個人開発（副業）、開発者 1 名
- **現在のフェーズ**: Phase 0 (撤退判定 MVP)。80h で 7 機能のデモを動かせるかを試す段階
- **戦略文書の場所**: `docs/feature/` 配下 5 文書（市場調査・機能比較・ADR・要件・進行ガイド）と `docs/06_progress.md`（日次ログ）と `docs/07_mvp-roadmap.md`（実装ロードマップ）

## 技術スタック（ADR 確定済 — 勝手に変えない）

| レイヤ | 採用 | 不採用（既決） | 根拠 ADR |
|---|---|---|---|
| メインフレームワーク | Excel-DNA (`.xll`) | VSTO, Office.js 単独, COM Native, VBA | ADR-001 |
| 言語/ランタイム | C# / .NET 8 LTS（最終形は net8.0-windows + net462 マルチターゲット） | .NET 9, .NET Framework 4.8 単独, F#, VB.NET | ADR-002 |
| クロスプラットフォーム | Office.js は **Phase 4** で補助追加 | Phase 1〜3 では使わない | ADR-003 |
| バックエンド | Phase 3 から ASP.NET Core 8 + Azure | AWS, Cloudflare, Supabase, Firebase, VPS | ADR-004 |
| コード保護 | ExcelDnaPack + .NET Reactor + EV 署名 | 単独防御は時間稼ぎのみ | ADR-005 |
| ライセンス | オンライン認証 + HWID + 30 日オフライン猶予 | オフライン単独, オンライン単独, SaaS 完全クラウド | ADR-006 |
| UI | Fluent Ribbon XML + WPF タスクペイン | WinForms 専用, MAUI | ADR-007 |
| プロジェクト構成 | 機能フラグ方式 (Free/Pro 単一バイナリ) | ビルドフラグ分割 | ADR-008 |

ADR を変更したい場合は、新しい ADR を追加し既存 ADR を `Superseded by ADR-XXX` にする方針（既存 ADR 本文は原則修正禁止）。

## ディレクトリ構成（Phase 0）

```
RelaxTools2026/
├── CLAUDE.md                  # 本ファイル（プロジェクト規約）
├── README.md                  # 公開向けドキュメント
├── RelaxTools.sln
├── .claude/agents/            # プロジェクト固有のサブエージェント定義
├── src/RelaxToolsNext/        # 単一プロジェクト（Phase 1 で 7 プロジェクト構成へ昇格）
│   ├── RelaxToolsNext.csproj  # net8.0-windows
│   ├── MyRibbon.cs            # リボンエントリ（onAction ルーター）
│   ├── MyCommands.cs          # Excel-DNA Command（マクロエントリポイント）
│   ├── MyFunctions.cs         # Excel-DNA UDF
│   ├── RibbonResources/
│   │   ├── Ribbon.xml         # CustomUI XML
│   │   └── Image1.png
│   ├── Features/{機能名}/     # 各機能は Command + Core に分離
│   │   ├── A1Save/
│   │   ├── CharConvert/
│   │   ├── CrossCursor/
│   │   ├── Hanko/
│   │   └── ParagraphNumber/
│   ├── License/               # LicenseService スケルトン
│   └── UI/                    # 共通ダイアログ（Phase 1 以降）
├── tests/RelaxToolsNext.Tests/  # xUnit
└── docs/                      # 戦略文書 + 進捗 + ロードマップ + 質問ログ
```

## 機能スケルトン規約

各 MVP 機能は以下 2 ファイルに分割する:

- `Features/{Name}/{Name}Command.cs` — Excel COM (Application/Workbook/Range/Shapes 等) に直接アクセスするレイヤ。**xUnit テスト対象外**
- `Features/{Name}/{Name}Core.cs` — Excel COM 非依存の純粋ロジック。**xUnit テスト対象**

**Why**: Excel COM オブジェクトはモック困難なので、ロジックを Core に切り出してテスト可能にする。Command は薄いラッパに留める。

## ビルド / テスト / 実行コマンド

```powershell
# 初回セットアップ（マシン 1 台につき 1 回）
dotnet new install ExcelDna.Templates

# ビルド（root から）
dotnet build RelaxTools.sln -c Debug

# テスト
dotnet test RelaxTools.sln -c Debug --nologo

# packed 配布物の場所（ビルド後）
src/RelaxToolsNext/bin/Debug/net8.0-windows/publish/RelaxToolsNext-AddIn64-packed.xll

# Excel への手動読込
# Excel → ファイル → オプション → アドイン → 管理: Excel アドイン → 設定 → 参照 → 上記 .xll
```

## 禁止事項（Hard Rules）

- **`develop` / `main` ブランチに直接 commit しない**（必ず feature ブランチを切る）
- **`git reset --hard` 禁止**（ローカル変更を失う）
- **`git clean -fd` 禁止**（未追跡ファイルを失う）
- **大量削除禁止**（1 コミット 50 ファイル超の削除は事前確認）
- **既存 ADR の本文変更禁止**（新 ADR で Supersede するか、ステータス変更のみ）
- **大規模リファクタ禁止**（Phase 0 では動くものを優先、Phase 1 でリファクタ機会を取る）
- **RelaxTools オリジナルのコード/UI 文言を流用しない**（要件定義 §9.3、著作権リスク）
- **`--no-verify` / `--no-gpg-sign` でフックを skip しない**

## 不明点の扱い

実装中に判断が分かれる点が出たら:

1. **`docs/questions.md` に追記**（質問 + 仮置きで採用した選択肢 + 撤回可能性）
2. 作業は止めない、合理的な仮定で進める
3. セッション終了時にユーザーへサマリ報告

## 進捗ログ規約

- 1 セッションにつき 1 セクション `docs/06_progress.md` に追記
- 形式: 日付 / 累計時間 / 完了 Task / 詰まった点 / 次回課題

## コーディング規約（Phase 0 簡易版）

- ファイルスコープ namespace（`namespace Foo;` 形式）
- `Nullable` 有効、`ImplicitUsings` 有効（csproj 既定）
- `public` API には XML コメント
- 例外は具体的な型で投げる（`InvalidOperationException` / `ArgumentException` 等）
- `MessageBox` は Command レイヤのみで使用、Core では使わない（テスタビリティ）
- Excel COM オブジェクトは using/try-finally で `Marshal.ReleaseComObject` に頼らず GC 任せ（Excel-DNA 推奨）

## Phase 0 撤退判定基準（要件定義 §14.2）

- 80h で MVP 7 機能のうち **4 機能以上が動かない場合 → 撤退**
- 4 機能（リボン / A1 保存 / 文字種変換 / 十字カーソル）動けば及第点 → Phase 1 へ
- 詳細: `docs/feature/relaxtools-MVP進行ガイド.md` §6

## 参照優先順位

1. **本 CLAUDE.md**（運用ルール）
2. `docs/feature/relaxtools-技術アーキテクチャ.md`（ADR）
3. `docs/feature/relaxtools-要件定義.md`（機能要件）
4. `docs/feature/RelaxTools_VSTO_機能比較表.md`（機能仕様）
5. `docs/feature/relaxtools-MVP進行ガイド.md`（実装プロセス）
