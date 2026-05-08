# Phase 0 MVP 進捗ログ

> 80 時間 MVP の日次記録。要件定義書 §6.2.1 と進行ガイド §3 を参照。

## 累計サマリ

| 項目 | 値 |
|---|---|
| 累計時間 | 約 7h / 80h（8.75%） |
| 完成機能 (Core) | 3 / 7（CharConvert・ParagraphNumber・LicenseService Core 実装済 + 38 テスト緑） |
| 完成機能 (Excel COM 含む E2E) | 1 / 7（A1Save が Excel 適用まで実装、未実機検証） |
| スケルトン配置 | 7 / 7（全機能のクラス骨組み配置済、リボン UI に 9 ボタン配置） |
| ペース判定 | 順調（前倒し気味） |

---

## 2026-05-08 (Day 2) — 約 3h

### 今日の目標
CLAUDE.md・サブエージェント定義・MVP ロードマップを整備し、7 機能のスケルトン (Command + Core 分離) と xUnit テストを配置して build/test を緑にする。

### やったこと

#### プロジェクト規約・ガイド整備
- `CLAUDE.md` 作成: 技術スタック表 (ADR と紐付け)、ディレクトリ構成、ビルド/テストコマンド、禁止事項 (develop 直 commit / reset --hard / clean -fd / ADR 改変 等)、Command+Core 分離規約、コーディング規約、撤退判定基準を記載
- `.claude/agents/` 作成: プロジェクト固有のサブエージェント 3 種
  - `excel-dna-implementer.md` — MVP 機能の実装担当
  - `csharp-reviewer.md` — C# / Excel-DNA コードレビュー (実装はせず指摘のみ)
  - `test-writer.md` — xUnit テスト作成
- `docs/07_mvp-roadmap.md` 作成: 7 機能の実装順序 + 工数 + マイルストーン (M0〜M4) + 各機能の DoD + 80h 超過時のカット優先順位
- `docs/questions.md` 作成: 不明点を記録するログ (Q-001〜Q-008 を初期投入)

#### スケルトン実装 (13 source files)
全機能を `Features/{Name}/{Name}Command.cs` (Excel COM 層) + `Features/{Name}/{Name}Core.cs` (テスト対象の純粋ロジック) に分離。

| ID | 機能 | 実装状況 |
|---|---|---|
| F-MVP-01 | リボン UI 骨組み | ✅ Ribbon.xml 4 グループ 9 ボタン配置、MyRibbon.cs に SafeRun + 9 ハンドラ |
| F-MVP-02 | 全シート A1 保存 | ✅ A1SaveCore (sheet 選択ロジック) + A1SaveCommand (Excel COM 適用) 完了 |
| F-MVP-03 | 文字種変換 | ✅ ToHalfWidthAscii / ToFullWidthAscii / ToUpper / ToLower 実装、Hiragana/Katakana は Q-003 通り NotImplementedException |
| F-MVP-04 | 十字カーソル | 🟡 スケルトン (toggle 状態管理のみ、条件付き書式適用は次回) |
| F-MVP-05 | 認め印 | 🟡 スケルトン (NotImplementedException + 仕様コメント) |
| F-MVP-06 | 段落番号 | ✅ ParagraphNumberCore.Generate(levels) 実装、Excel 適用部は次回 |
| F-MVP-07 | ライセンス認証 | ✅ LicenseService.GetTier() = Free, ProFeatureAttribute 定義、ShowInfo() ダイアログ |

#### xUnit テストプロジェクト追加
- `tests/RelaxToolsNext.Tests/RelaxToolsNext.Tests.csproj` (net8.0-windows, xunit 2.9.2)
- ソリューションへ追加
- 4 テストファイル / **38 テストケース全緑**:
  - `CharConvertCoreTests` (16 ケース、Theory 多用)
  - `ParagraphNumberCoreTests` (9 ケース、エッジ含む)
  - `A1SaveCoreTests` (5 ケース)
  - `LicenseServiceTests` (3 ケース)

#### .gitignore 修正
`.claude` を全除外する書き方が不適切だったため `.claude/*` + `!.claude/agents/**` に修正し、サブエージェント定義のみ track。

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー / 8.24 秒

dotnet test RelaxTools.sln -c Debug --nologo
→ テストの実行に成功しました。
  テストの合計数: 38
       成功: 38
  合計時間: 4.86 秒
```

### 自己レビュー (静的)
- ✅ Command/Core 分離規約遵守 — Core は Excel COM 非依存
- ✅ ADR 整合 — net8.0-windows / Fluent Ribbon XML / 機能フラグ準備 (`[ProFeature]`) すべて ADR に従う
- ✅ 禁止事項違反なし — feature ブランチで作業、reset/clean 未使用、既存 ADR 未改変
- ⚠️ Minor: `CrossCursorCommand._enabled` が static フィールド — Phase 0 では許容、Phase 1 で `IUiState` 等にリファクタ
- ⚠️ Minor: `MyCommands.cs` / `MyFunctions.cs` のテンプレート既定 (DumpData / SayHello) は未削除 — Excel-DNA 学習サンプルとして残置
- 過剰実装なし — DI コンテナ、抽象 interface、Moq 等は導入せず Phase 0 として最小限

### 詰まった点 / 学び
- xUnit テンプレ既定が `net9.0` だった → `net8.0-windows` + `UseWindowsForms=true` に揃えてプロジェクト参照を通した
- `.gitignore` の `.claude/` (ディレクトリ除外) では中身を `!` で再 include できない仕様 → `.claude/*` で contents 除外し再 include で解決
- ExcelDna.AddIn は今回も 1.10.0-preview4 が解決された (Q-001 仮置き継続)

### 次回の課題 (Day 3 想定)
- F-MVP-04 十字カーソル: 条件付き書式の付与/削除を Command 側に実装 (Q-005 で方針決定済)
- F-MVP-05 認め印: InputBox + Excel.Shapes.AddShape で円形シェイプ実装
- F-MVP-06 段落番号: Excel 適用部の Command 実装 (選択列のセルから階層を読み取り、Core に渡し、結果を書き戻す)
- A1Save と CharConvert の Excel 実機ロード確認 (`RelaxToolsNext-AddIn64-packed.xll`)
- ExcelDna.AddIn のバージョン固定要否を決定 (Q-001)


### 今日の目標
進行ガイド「初日のチェックリスト」（§付録）の項目すべてをクリアし、Hello World アドインを Excel で読み込ませる手前まで到達する。

### やったこと

#### Task 1: 開発環境の検証
- OS: Windows 11 Pro 26100 ✅
- .NET SDK: **9.0.306**（注: ADR-002 では .NET 8 LTS をメインに想定するが、SDK 9 は targeting pack 同梱で `net8.0-windows` をビルド可能。Runtime は 8.0.21 / 9.0.10 共存）
- .NET Runtime: 8.0.21（Microsoft.NETCore.App / WindowsDesktop / AspNetCore すべて）✅
- Git: 2.51.0（user.name=jason.w, user.email=jasonw.lab@gmail.com）✅
- Node.js: v24.15.0 / npm 11.12.1 ✅
- Visual Studio Professional 2022 17.14（`D:\Environment\App\Microsoft Visual Studio\2022\Professional`）✅

#### Task 2: Excel-DNA テンプレート導入
```powershell
dotnet new install ExcelDna.Templates
# → ExcelDna.Templates 1.9.0 インストール
# → テンプレート: excelfunc / exceladdin
```

#### Task 3: プロジェクト初期化（進行ガイド §2.5 準拠）
- `dotnet new exceladdin -n RelaxToolsNext -o src/RelaxToolsNext`
- 生成された `csproj` の `TargetFramework` を `net6.0-windows` → **`net8.0-windows`** に変更（ADR-002 整合）
- §2.5 のディレクトリ構成に合わせ以下を追加:
  - `src/RelaxToolsNext/Features/{A1Save, CharConvert, CrossCursor, Hanko, ParagraphNumber}/`
  - `src/RelaxToolsNext/License/`
  - `src/RelaxToolsNext/UI/`
  - `tests/`
- ソリューションファイル `RelaxTools.sln` 作成、プロジェクト追加

#### Task 4: ビルドと .xll 生成検証
```
dotnet build RelaxTools.sln -c Debug
→ 0 警告 / 0 エラー / 18 秒
```
生成物（`src/RelaxToolsNext/bin/Debug/net8.0-windows/`）:

| ファイル | サイズ | 用途 |
|---|---|---|
| `RelaxToolsNext-AddIn.xll` | 1.20 MB | 32bit Excel 開発用 |
| `RelaxToolsNext-AddIn64.xll` | 1.21 MB | 64bit Excel 開発用 |
| `publish/RelaxToolsNext-AddIn-packed.xll` | 1.21 MB | 32bit 配布用（IL 内包） |
| `publish/RelaxToolsNext-AddIn64-packed.xll` | 1.22 MB | 64bit 配布用（IL 内包） |

> 配布形態の確認: ExcelDnaPack が自動的に packed 版を生成しており、ADR-005 の「単一 .xll 配布」要件を初日から満たしている。

#### Task 5: .gitignore / README.md 整備
- `.gitignore` は既に Visual Studio + Excel-DNA + NuGet + OS 固有を網羅済み（変更なし）
- `README.md` を仮置きの `# RelaxTools-Addin2026` から、開発環境・ビルド手順・Excel 読込手順・ディレクトリ構成を含む正式版へ刷新

#### Task 6: 初回コミット
- `chore: initial project setup with Excel-DNA template` で `RelaxTools.sln` / `src/` / `tests/` / 更新済 `README.md` をコミット

#### Task 7: 進捗ログ作成
- 本ファイル `docs/06_progress.md` 作成（このログ）

### Excel での動作確認手順（手動・次セッションで実施）

1. Excel（できれば 64bit Microsoft 365）を起動
2. **ファイル → オプション → アドイン → 管理: Excel アドイン → 設定**
3. **参照** → `D:\Git\jasonw-lab\RelaxTools2026\src\RelaxToolsNext\bin\Debug\net8.0-windows\RelaxToolsNext-AddIn64.xll` を選択
4. リボンに「RelaxToolsNext」タブが表示され、「My Button」を押すと `Hello!` の MessageBox が出れば OK

### 詰まった点 / 学び
- テンプレートデフォルトが `net6.0-windows` だった → ADR-002 整合のため `net8.0-windows` に手動変更（1 行）
- `.NET 8 SDK` 単体は未導入だが、`.NET 9 SDK` が targeting pack 込みで `net8.0-windows` をビルド可能。ADR-002 厳格には SDK 8 を入れた方がよいが、Phase 0 では工数優先で見送り
- Excel-DNA 1.10.0-preview4 が NuGet 解決時に取得された（`*-*` 指定のため）。Phase 1 でバージョンを固定する判断要

### 次回の課題（Day 2 想定）
- Excel に実機で読込確認、`Hello!` ダイアログまで到達
- F-MVP-01「リボン UI 骨組み」着手: 既存 `Ribbon.xml` を Free 版機能カテゴリ（セル操作・文字列処理・データ整形 等）に再設計
- xUnit テストプロジェクト雛形を `tests/RelaxToolsNext.Tests/` に追加するか判断（進行ガイド的には Phase 1 でも可）
- ExcelDna.AddIn の固定バージョン採否を決定
