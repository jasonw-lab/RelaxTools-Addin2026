# Phase 0 MVP 進捗ログ

> 80 時間 MVP の日次記録。要件定義書 §6.2.1 と進行ガイド §3 を参照。

## 累計サマリ

| 項目 | 値 |
|---|---|
| 累計時間 | 約 4h / 80h（5%） |
| 完成機能 | 0 / 7（環境構築 + Hello World 動作確認まで） |
| ペース判定 | 順調 |

---

## 2026-05-08 (Day 1) — 約 4h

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
