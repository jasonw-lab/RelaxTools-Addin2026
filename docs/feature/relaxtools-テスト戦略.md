# RelaxTools2026 テスト戦略 / E2E 自動化提案書

| 項目 | 内容 |
|---|---|
| 文書バージョン | 1.1 |
| 作成日 | 2026-05-08 |
| 改訂日 | 2026-05-08 |
| 関連 ADR | ADR-009（自動テスト戦略）|
| 関連要件 | §7.1（性能）、§7.5（互換性）、§7.6（保守性 / カバレッジ 70%、CI/CD）|
| ステータス | Draft（Phase 0 撤退判定後にレビュー）|

### 改訂履歴

| Ver | 日付 | 変更内容 |
|---|---|---|
| 1.0 | 2026-05-08 | 初版 |
| 1.1 | 2026-05-08 | `review/0508_1356_codex.md` 指摘 5 件 + Open Questions 2 件への対応。§1/§2/§7 の L2/L3 実行頻度を統一、§2 と §5.2 の L2 Interop 参照を `ExcelDna.Interop` に揃え（ADR-009 §727 と等価性注記）、§7.1 GitHub Actions サンプルの `schedule:` トリガー欠落と `pull_request.types: labeled` を修正、§4.2 F-MVP-03 を「必須（roadmap DoD と一致）」と「参考・加点（Phase 1 持ち越し）」に分割し §4.4 撤退判定 DoD と接続、§6.1 の L3 ツール推奨を「Phase 2 着手時の再評価候補（ADR-009 維持）」に修正、固定バージョン (`Appium.WebDriver 4.4` / `FlaUI 4.0`) を「最新安定版を Phase 2 着手時に確認」に変更、§3 の Phase 1/2 機能数を要件 §6.2.2/§6.2.3 と一致（コア 6 + 拡充 24 = 累計 30）、§10.2 を「追記済み」に更新。 |

> 本書は ADR-009 を実装手順レベルにブレイクダウンしたもの。**ADR-009 が「何を採るか / 採らないか」を決め、本書が「いつ / どう書くか」を示す**という関係。

---

## 目次

1. [テストピラミッド（Excel-DNA 版）](#1-テストピラミッドexcel-dna-版)
2. [各層の責務とツール選定](#2-各層の責務とツール選定)
3. [Phase 別ロードマップと工数](#3-phase-別ロードマップと工数)
4. [Phase 0: 手動スモークテスト チェックリスト](#4-phase-0-手動スモークテスト-チェックリスト)
5. [Phase 1: L2 統合テスト 実装ガイド](#5-phase-1-l2-統合テスト-実装ガイド)
6. [Phase 2+: L3 UI E2E 実装ガイド](#6-phase-2-l3-ui-e2e-実装ガイド)
7. [CI/CD 戦略](#7-cicd-戦略)
8. [既知の落とし穴とアンチパターン](#8-既知の落とし穴とアンチパターン)
9. [カバレッジ目標とゲート](#9-カバレッジ目標とゲート)
10. [意思決定ログと未解決事項](#10-意思決定ログと未解決事項)

---

## 1. テストピラミッド（Excel-DNA 版）

```
                ┌──────────────────────────────┐
                │  L3: UI E2E (WinAppDriver)   │   Phase 2+ / 5 機能のみ
                │  リボン実クリック→結果検証    │   実行 ~30s/case、壊れやすい
                ├──────────────────────────────┤
                │  L2: 統合 (COM Interop)      │   Phase 1 から / 全 MVP 機能
                │  Excel.exe 起動→Command 駆動  │   実行 ~3s/case、Excel 依存
                ├──────────────────────────────┤
                │  L1: ユニット (xUnit Pure)   │   Phase 0 から / Core 全網羅
                │  POCO 入出力のみ              │   実行 <50ms/case、CI 高速
                └──────────────────────────────┘

  比率の目安:  L1 : L2 : L3 = 80 : 18 : 2  （ケース数ベース）
  実行頻度:    L1 = 全 PR、L2 = nightly + リリース PR + label `run-l2` 付与時、L3 = リリース PR / リリースタグ時のみ
```

> **実行頻度の統一**: §2.L2/L3 の表、§7.1 の Actions サンプル、§7.3 の PR ゲート表すべてこの行と一致させる。Q-T01（CI で Excel 365 をどう調達するか / セルフホストランナー仮置き）の調達コスト下、L2 を「全 PR」で回すと Excel ライセンスが詰まるため、ラベル + nightly 主体とする。

**設計原則**:
- **Core で書けることは L2 に書かない**（重複防止）
- **Command で書けることは L3 に書かない**（壊れやすい UIA を最小化）
- **境界値・例外系は必ず L1 に**（実 Excel 起動は遅すぎる）
- **L3 はゴールデンパスのみ**（リボン → 機能発火 → 1 アサート の最短経路）

---

## 2. 各層の責務とツール選定

### L1: ユニット（xUnit / Core）

| 項目 | 内容 |
|---|---|
| 対象 | `Features/{Name}/{Name}Core.cs`、`License/LicenseService.cs`（Pure 部分）、ユーティリティ全般 |
| ツール | xUnit 2.9 + `Microsoft.NET.Test.Sdk` 17.12（既存の `RelaxToolsNext.Tests` に集約） |
| 入出力 | POCO のみ（`SheetInfo`、`string`、`int[]` 等） |
| Excel 依存 | **無し**（依存したら設計違反） |
| 実行 | `dotnet test` で全件 < 5 秒目標 |
| カバレッジ計測 | `coverlet.collector` 6.0（既導入）、`reportgenerator` で HTML 出力 |
| サンプル | `tests/RelaxToolsNext.Tests/Features/A1Save/A1SaveCoreTests.cs`（既存） |

### L2: 統合（COM Interop / 実 Excel）

| 項目 | 内容 |
|---|---|
| 対象 | `Features/{Name}/{Name}Command.cs`、リボン `onAction` ルーティング、Excel 状態の永続化（保存/ズーム/View） |
| ツール | xUnit + `Microsoft.Office.Interop.Excel`（namespace） / NuGet は `ExcelDna.Interop`（types 内包済、`EmbedInteropTypes=true` 不要） |
| 入出力 | テスト用 `.xlsx` フィクスチャを開き、Command を呼び、Workbook 状態を assert |
| Excel 依存 | **必須**（実 Excel.exe を `Excel.Application` で起動） |
| プロジェクト | 別プロジェクト `tests/RelaxToolsNext.IntegrationTests/`（L1 と分離して通常 CI から除外可能に）|
| 実行 | label `run-l2` 付与の PR + nightly + リリース PR。1 ケース ~3 秒 |
| 並列実行 | **不可**（同一 Excel プロセスを共有するため `[Collection("Excel")]` で直列化） |

> **ADR-009 との関係**: ADR-009 §659 は L2 ツールを `Microsoft.Office.Interop.Excel`（namespace 指定）と決定し、§727 (Negative) で Office バージョン依存対策として `EmbedInteropTypes=true` が必要と記載。本書は NuGet 入手手段として `ExcelDna.Interop`（types を internalize 済の Microsoft 公式 PIA 再パッケージ）を採用し、`EmbedInteropTypes` 設定を package 側で吸収する。**namespace と mitigation 効果は ADR-009 と等価**であり、ADR の supersede は不要。

### L3: UI E2E（WinAppDriver / リボン経由）

| 項目 | 内容 |
|---|---|
| 対象 | リボン XML 配線、Pro 主要機能 5 つ（Phase 2 で確定）、ライセンス UI ダイアログ |
| ツール（ADR-009 決定） | WinAppDriver + Appium.WebDriver (.NET)（**Phase 2 着手時点の最新安定版を確認**、固定バージョンは記載しない） |
| 再評価候補 | FlaUI（WebDriver プロトコル不要、ローカル直叩き、保守活発）— Phase 2 開始時に WinAppDriver の保守状況と併せ再評価し、切替が妥当なら ADR-010 で ADR-009 を Supersede |
| 実行 | リリース PR / リリースタグ時のみ（nightly 化は Phase 2 で再評価、Q-T03） |
| 制約 | 日本語/英語環境で `AutomationId` が分岐するため `Name` プロパティ + リボン Label の両方で要素検索 |
| 想定ケース数 | Phase 2 で 5、Phase 4 で 10 程度（増やしすぎ厳禁） |

---

## 3. Phase 別ロードマップと工数

| Phase | 期間 | L1 | L2 | L3 | 手動 | 工数（テスト基盤） |
|---|---|---|---|---|---|---|
| **Phase 0**（80h MVP / 撤退判定中） | 〜2026-06 | ✅ Core 全機能 | ❌（手動） | ❌ | ✅ チェックリスト | **既存予算内（追加 0h）** |
| **Phase 1**（無料コア 6 機能、要件 §6.2.2） | 2026-06〜2026-09 | ✅ 維持 | ✅ MVP 7 + 無料コア 6 | ❌ | ✅ Excel 互換性検証 | 基盤 12h + 機能毎 1h × 13 ≒ 25h |
| **Phase 2**（無料拡充 24 機能 + Pro 20 機能、要件 §6.2.3 / §6.2.4） | 2026-09〜2026-12 | ✅ | ✅ Pro 中核 + 無料拡充 主要 | ✅ Pro 5 機能ゴールデンパス | ✅ | 基盤 16h + 機能毎 0.5h × 44 ≒ 38h |
| **Phase 3**（商用配布 / Azure 連携） | 2027-01〜2027-06 | ✅ | ✅ + ライセンス API モック対 | ✅ + 認証ダイアログ 2 ケース | ✅ EV 署名後の動作確認 | 8h |
| **Phase 4**（Office.js + AppSource） | 2027-07〜 | ✅ | ✅ 維持 | ✅ 維持 | ✅ Mac Excel 検証 | Office.js 用 Playwright 別途 ADR |

**Phase 1 のテスト基盤 12h 内訳（参考）**:
- L2 プロジェクト雛形 + `ExcelInteropFixture` 作成: 4h
- フィクスチャ `.xlsx` テンプレート 3 種作成: 1h
- A1 保存 / 文字種変換 / 段落番号の L2 テスト着地: 4h
- CI に L2 ジョブ追加（self-hosted Windows + Excel 365、Q-T01 仮置き）: 2h
- ドキュメント更新: 1h

> 「機能毎 1h × 13」は MVP 7 機能（既存）+ 無料コア 6 機能（新規 Phase 1）。Phase 2 では無料拡充 24（要件 §6.2.3）+ Pro 20（要件 §6.2.4 想定）の 44 機能に L2 を広げる。

---

## 4. Phase 0: 手動スモークテスト チェックリスト

> Phase 0 撤退判定セッション（80h 中の最終 8h）で開発者が逐次チェック。**チェック項目数 = 撤退判定の客観性**。

### 4.1 環境準備

- [ ] Windows 11 22H2 以上、Excel Microsoft 365 (x64)、別ドライブの新規ユーザープロファイル推奨
- [ ] `dotnet build RelaxTools.sln -c Debug` 成功
- [ ] `src/RelaxToolsNext/bin/Debug/net8.0-windows/publish/RelaxToolsNext-AddIn64-packed.xll` 生成確認
- [ ] Excel → オプション → アドイン → 上記 .xll 読込成功（**起動 1 秒以内** §7.1）
- [ ] リボンに「RelaxToolsNext」タブ出現

### 4.2 機能別スモーク

各項目は **必須**（撤退判定 DoD = `docs/07_mvp-roadmap.md` 各機能 DoD と完全一致）と **参考・加点**（仕様の探索目的、Phase 1 持ち越し可）に分かれる。撤退判定（§4.4）は **必須項目のみ**を緑/部分/赤で評価する。

#### F-MVP-01 リボン UI 骨組み
- [ ] 7 ボタンが 4 グループに正しく配置されている
- [ ] 各ボタン押下でハンドラが起動（NotImplemented でも例外メッセージが出ること）
- [ ] アイコン未設定でも UI が崩れない

#### F-MVP-02 全シート A1 保存
- [ ] 3 シート x 各シート E5 セル選択状態のブックで実行 → 全シート A1 にカーソル
- [ ] ズーム 75% → 実行後 100% に統一されている
- [ ] ページレイアウトビュー → 実行後標準ビュー
- [ ] 最初のシートがアクティブで終了
- [ ] 保護シートを含むブック → 保護シートはスキップ、警告なしで完了
- [ ] 50 シートブック → **1 秒以内に完了** §7.1
- [ ] 上書き保存ダイアログが出ない（既存 .xlsm で macroFree 警告は除外）
- [ ] 新規ブック（未保存） → 保存ダイアログが出る、または明確なエラー

#### F-MVP-03 文字種変換

**必須（roadmap §F-MVP-03 DoD と一致）**
- [ ] `ABC123` → `ＡＢＣ１２３`（半角→全角 ASCII）
- [ ] `ＡＢＣ１２３` → `ABC123`（全角→半角 ASCII）
- [ ] `abc` → `ABC` / `ABC` → `abc`（大小変換、System.String 標準）
- [ ] `かたかな` → `カタカナ` / `カタカナ` → `かたかな`（Session 4 で実装、Q-003 解決済）
- [ ] 空セル混在範囲 → 空セルは無変更
- [ ] 数式セル → スキップ（`cell.HasFormula` 除外、Session 4 実装済）
- [ ] xUnit テスト ≥10 ケース緑（実績 56 件、CharConvert 系 30+ 件）

**参考・加点（Phase 1 持ち越し、撤退判定には数えない）**
- [ ] `ｱｲｳｴｵ` → `アイウエオ`（半角カナ → 全角カナ） — Q-012 で Phase 1 実装
- [ ] 結合セル → エラーで中断せず警告 — roadmap DoD 外、Phase 1 で仕様化
- [ ] アンドゥで元に戻る — Q-010 で Phase 1 実装、Phase 0 では未実装
- [ ] リボンドロップダウン UI — Q-011 で Phase 1 着手

#### F-MVP-04 十字カーソル
- [ ] ボタン押下で行/列ハイライト ON、再押下で OFF
- [ ] 別ブックに切替 → 状態がブック単位で独立
- [ ] 既存の条件付き書式が消えない（重ねて適用）
- [ ] OFF 後、追加した条件付き書式のみ消える

#### F-MVP-05 認め印
- [ ] InputBox に「山田」入力 → 縦書き赤円シェイプが選択セル付近に出現
- [ ] 直径が約 1cm
- [ ] 入力キャンセル → 何も挿入されない、エラーなし

#### F-MVP-06 段落番号
- [ ] 5 行選択して階層 2 で実行 → `1`, `2`, `3`, `4`, `5`
- [ ] 階層 3 で `1.1.1` 形式
- [ ] 既存値があった場合 上書き
- [ ] 1 行のみ選択 → エラーなしで `1` のみ

#### F-MVP-07 ライセンス認証スケルトン
- [ ] `LicenseService.GetTier()` が `Free` を返す（コード経由 / メニュー経由のいずれか）
- [ ] `[ProFeature]` 属性が定義されている（コンパイル可能）

### 4.3 横断確認

- [ ] **アドイン無効化 → リボンタブ消失 → アドインフォルダ削除で完全除去**（§7.7 アンインストール要件）
- [ ] 連続 30 回機能実行で Excel プロセスが落ちない
- [ ] エラーダイアログのメッセージが日本語で対処法を含む（§7.3）
- [ ] `MessageBox` が Command レイヤのみで使われている（CLAUDE.md 規約 / コードレビュー）

### 4.4 撤退判定への接続

進行ガイド §6.2 / `docs/07_mvp-roadmap.md` の判定マトリクスに以下を追加で記録:

| ID | 機能 | 動く | 部分的 | 動かない | スモーク所要 |
|---|---|---|---|---|---|
| F-MVP-01〜07 | （上記）| ☐ | ☐ | ☐ | （実測 min）|

**撤退判定の DoD**:
- 「動く」 = §4.2 の **必須項目すべて緑**（roadmap DoD と一致、参考・加点項目は不問）
- 「部分的」 = 必須項目に 1 つ以上の赤 / 黄
- 「動かない」 = 必須項目に複数赤、もしくは Excel が落ちる

**部分的は『及第』には数えない**（進行ガイド §6.2 / roadmap §「撤退判定マトリクス」と一致）。参考・加点項目は撤退判定に影響しない（Phase 1 持ち越し記録のみ）。

---

## 5. Phase 1: L2 統合テスト 実装ガイド

### 5.1 プロジェクト構成

```
tests/
├── RelaxToolsNext.Tests/                    # 既存 L1
│   └── ...
├── RelaxToolsNext.IntegrationTests/         # 新規 L2
│   ├── RelaxToolsNext.IntegrationTests.csproj
│   ├── ExcelInteropFixture.cs               # IClassFixture / Excel 起動・終了
│   ├── ExcelTestCollection.cs               # [Collection("Excel")] 直列化
│   ├── Features/
│   │   ├── A1Save/A1SaveIntegrationTests.cs
│   │   ├── CharConvert/CharConvertIntegrationTests.cs
│   │   └── ...
│   └── fixtures/                            # テスト用 .xlsx
│       ├── 3sheets_with_protected.xlsx
│       ├── 50sheets_perf.xlsx
│       └── full_width_chars.xlsx
```

### 5.2 csproj 雛形

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net8.0-windows</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <IsPackable>false</IsPackable>
    <UseWindowsForms>false</UseWindowsForms>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Microsoft.NET.Test.Sdk" Version="17.12.0" />
    <PackageReference Include="xunit" Version="2.9.2" />
    <PackageReference Include="xunit.runner.visualstudio" Version="2.8.2" />
    <PackageReference Include="ExcelDna.Interop" Version="15.0.1" />
  </ItemGroup>

  <ItemGroup>
    <ProjectReference Include="..\..\src\RelaxToolsNext\RelaxToolsNext.csproj" />
  </ItemGroup>

  <ItemGroup>
    <None Update="fixtures\*.xlsx">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
    </None>
  </ItemGroup>
</Project>
```

> **PIA / NuGet 選定**: `ExcelDna.Interop` は Microsoft 公式 PIA `Microsoft.Office.Interop.Excel` を ExcelDna が再パッケージしたもの。types を internalize 済のため `EmbedInteropTypes=true` 設定は不要。ADR-009 §659 の namespace 指定（`Microsoft.Office.Interop.Excel`）と §727 (Negative) の `EmbedInteropTypes=true` 必要性は、本 NuGet 採用で **同等の効果** を実現（Office バージョン依存が package 側で吸収される）。代替として手動 COMReference + `EmbedInteropTypes=true` も可だが、Phase 1 では本書の推奨を採用する。

### 5.3 フィクスチャ実装サンプル

```csharp
using System;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.IntegrationTests;

public sealed class ExcelInteropFixture : IDisposable
{
    public Excel.Application App { get; }

    public ExcelInteropFixture()
    {
        App = new Excel.Application
        {
            Visible = false,
            DisplayAlerts = false,
            ScreenUpdating = false,
        };
    }

    public Excel.Workbook OpenFixture(string fileName)
    {
        var path = Path.Combine(AppContext.BaseDirectory, "fixtures", fileName);
        return App.Workbooks.Open(path, ReadOnly: false);
    }

    public void Dispose()
    {
        try { App.Quit(); } catch { }
        Marshal.FinalReleaseComObject(App);
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }
}

[CollectionDefinition("Excel")]
public sealed class ExcelTestCollection : ICollectionFixture<ExcelInteropFixture> { }
```

### 5.4 テストサンプル（A1 保存 L2）

```csharp
[Collection("Excel")]
public class A1SaveIntegrationTests
{
    private readonly ExcelInteropFixture _fx;
    public A1SaveIntegrationTests(ExcelInteropFixture fx) => _fx = fx;

    [Fact]
    public void Execute_SetsAllSheetsToA1AndZoom100()
    {
        var wb = _fx.OpenFixture("3sheets_with_protected.xlsx");
        try
        {
            // 事前条件: Sheet2 を保護、各シート E5 を選択、ズーム 75%
            ((Excel.Worksheet)wb.Worksheets["Sheet1"]).Range["E5"].Select();
            _fx.App.ActiveWindow.Zoom = 75;

            // ※ Phase 1 では A1SaveCommand を ExcelDnaUtil 非依存に変える
            //    DI コンストラクタ等で Application を渡せるようにリファクタ済前提
            new A1SaveCommand(_fx.App).Execute();

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.ProtectContents) continue;
                ws.Activate();
                Assert.Equal("$A$1", ((Excel.Range)_fx.App.Selection).Address);
                Assert.Equal(100, _fx.App.ActiveWindow.Zoom);
            }
            Assert.Equal("Sheet1", ((Excel.Worksheet)wb.ActiveSheet).Name);
        }
        finally
        {
            wb.Close(SaveChanges: false);
        }
    }

    [Fact]
    public void Execute_50Sheets_CompletesUnder1Second()
    {
        var wb = _fx.OpenFixture("50sheets_perf.xlsx");
        try
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            new A1SaveCommand(_fx.App).Execute();
            sw.Stop();
            Assert.True(sw.ElapsedMilliseconds < 1000,
                $"§7.1 違反: {sw.ElapsedMilliseconds}ms");
        }
        finally { wb.Close(SaveChanges: false); }
    }
}
```

> **重要**: 上記の `new A1SaveCommand(_fx.App)` は Phase 1 のリファクタ提案。現状 `A1SaveCommand` は `ExcelDnaUtil.Application` を内部で取得しているため、L2 から駆動できない。**Phase 1 スプリント 1 で `IExcelApplicationProvider` を導入し、Phase 0 動作とテスト可能性を両立する**（PR タイトル例: `refactor(features): Command の Application 注入で L2 テスト可能化`）。

### 5.5 文字種変換 L2 テスト（境界値）

```csharp
[Theory]
[InlineData("ABC", "ＡＢＣ")]
[InlineData("ｱｲｳ", "アイウ")]
[InlineData("", "")]
[InlineData("123 abc", "１２３　ａｂｃ")]
public void Execute_HalfToFull_TransformsRangeContents(string input, string expected)
{
    var wb = _fx.App.Workbooks.Add();
    try
    {
        var ws = (Excel.Worksheet)wb.Worksheets[1];
        ws.Range["A1"].Value = input;
        ws.Range["A1"].Select();

        new CharConvertCommand(_fx.App).ExecuteHalfToFull();

        Assert.Equal(expected, (string)ws.Range["A1"].Value);
    }
    finally { wb.Close(SaveChanges: false); }
}
```

---

## 6. Phase 2+: L3 UI E2E 実装ガイド

### 6.1 ツール候補と選定ガイド

| | WinAppDriver + Appium（**ADR-009 採択**） | FlaUI（再評価候補） |
|---|---|---|
| プロトコル | W3C WebDriver | UIA 直叩き（プロセス内） |
| 言語 | C# / Python / Java / JS | C# 専用 |
| Microsoft 公式 | ✅（更新停滞）| ❌（OSS、保守活発）|
| CI 起動 | サーバプロセス必要 | 不要 |
| 学習コスト | Selenium 経験あれば低 | UIA 概念の理解必要 |
| バージョン | Phase 2 着手時点の最新安定版を確認（NuGet を都度参照） | 同左 |
| 位置付け | **ADR-009 で Accepted**。Phase 2 着手時にまず本ツールで実装着手 | Phase 2 着手時に WinAppDriver の保守状況・実装容易性を比較し、切替が妥当なら **ADR-010 で ADR-009 を Supersede** |

> **重要 — ADR との関係**: 本書 v1.0 では FlaUI を「本プロジェクト推奨」と書き、ADR-009 の決定（WinAppDriver）を実質上書きしていた。CLAUDE.md「ADR メンテナンスポリシー」では下位文書による ADR 上書きは不可。本書 v1.1 で「ADR-009 を維持、Phase 2 着手時に再評価」へ修正した（`review/0508_1356_codex.md` Finding 5）。

> **再評価で確認する観点**（Phase 2 開始時のチェックリスト）:
> - WinAppDriver の最終リリース日・GitHub Issue 動向（2026-Q4 時点）
> - Excel 2019/365 のリボン UIA Tree 安定性
> - CI（self-hosted ランナー / Q-T01）でのサーバプロセス管理コスト
> - チームの C# 単一スタック合致度（FlaUI は C# 専用、Appium は多言語）

### 6.2 FlaUI による Pro Grep 機能の E2E サンプル（参考）

```csharp
using FlaUI.Core;
using FlaUI.UIA3;

[Fact]
public void GrepRibbonButton_OpensTaskPaneAndFindsResults()
{
    var excelPath = @"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE";
    using var app = Application.Launch(excelPath);
    using var automation = new UIA3Automation();

    var window = app.GetMainWindow(automation, TimeSpan.FromSeconds(30));

    // RelaxToolsNext タブをクリック
    var tab = window.FindFirstDescendant(cf => cf.ByName("RelaxToolsNext"));
    tab.AsTabItem().Select();

    // Grep ボタンをクリック
    var grepButton = window.FindFirstDescendant(cf => cf.ByName("Grep"));
    grepButton.AsButton().Invoke();

    // タスクペイン出現を待機
    var taskPane = window.FindFirstDescendant(
        cf => cf.ByName("RelaxToolsNext Grep"),
        TimeSpan.FromSeconds(5));
    Assert.NotNull(taskPane);
}
```

### 6.3 UI E2E のスコープ（Phase 2 確定時更新）

| カテゴリ | 対象 | 想定ケース |
|---|---|---|
| リボン配線 | 7 機能 → ハンドラ起動の sanity（PR ごとに 2〜3 件のみ）| 3 |
| Pro 中核 | Grep / 差分比較 / 校閲ハイライト 等 | 5 |
| ライセンス UI | アクティベーション ダイアログ表示 / 入力 / 認証成功 | 2 |
| **合計** | | **10 件以下を上限** |

> **増やしすぎ注意**: L3 1 ケース ≒ L2 10 ケース ≒ L1 100 ケースの保守コスト。

---

## 7. CI/CD 戦略

### 7.1 GitHub Actions ジョブ構成（Phase 1 想定）

```yaml
name: ci
on:
  push:
  pull_request:
    types: [opened, synchronize, reopened, labeled]   # `labeled` を入れないと `run-l2` 後付けで再実行されない
  schedule:
    - cron: '0 18 * * *'                              # JST 03:00（Phase 1 nightly）

jobs:
  l1-unit:                          # PR ごと / push ごと、必須
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-dotnet@v4
        with: { dotnet-version: '8.0.x' }
      - run: dotnet build RelaxTools.sln -c Release
      - run: dotnet test tests/RelaxToolsNext.Tests --no-build -c Release
        # 5 秒以内、1 ジョブで完結

  l2-integration:                   # nightly + label:run-l2 の PR + リリース PR、必須
    # `push` イベントでは `github.event.pull_request` が無いので、PR ガードを明示
    runs-on: [self-hosted, windows, excel365]   # Q-T01 仮置き: Phase 1 はセルフホストランナー
    if: >
      github.event_name == 'schedule' ||
      (github.event_name == 'pull_request' &&
        (contains(github.event.pull_request.labels.*.name, 'run-l2') ||
         github.base_ref == 'main'))
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-dotnet@v4
      # セルフホストランナーには Excel 365 が事前導入されている前提（Q-T01）。
      # GitHub-hosted に移行する場合は Office Deployment Tool で 365 を都度インストール
      - run: dotnet test tests/RelaxToolsNext.IntegrationTests -c Release

  l3-ui:                            # リリース PR or リリースタグのみ
    runs-on: [self-hosted, windows, excel365]
    if: >
      startsWith(github.ref, 'refs/tags/v') ||
      (github.event_name == 'pull_request' && github.base_ref == 'main')
    steps:
      - run: dotnet test tests/RelaxToolsNext.UiTests -c Release
```

> **`schedule:` トリガーの注意**: `schedule:` を `on:` に追加していなければ `if: github.event_name == 'schedule'` は永久に false。`review/0508_1356_codex.md` Finding 3 で指摘された Bug を修正済。`schedule.cron` の時刻は UTC 表記なので、JST nightly を狙う場合は `0 18 * * *` (UTC) = JST 03:00。

> **`pull_request.types: labeled` の必要性**: 既存 PR に後付けで `run-l2` ラベルを付けたタイミングで CI を再起動するために必須。これを忘れると「ラベル付けたのに動かない」がリリース直前に判明する。

> **`push` イベントのガード**: `github.event.pull_request` は `push` では `null`。`if:` に PR 専用条件を書く場合は必ず `github.event_name == 'pull_request' && ...` でラップする。

### 7.2 Excel ライセンス問題（最大の論点）

| 選択肢 | 月額コスト | メンテ性 | 採用判断 |
|---|---|---|---|
| GitHub-hosted `windows-latest` + Office Deployment Tool で 365 を都度インストール | $0（GitHub 無料枠）+ Office 365 開発ライセンス | ライセンス検証が CI で安定しないリスク高 | Phase 1 試験運用 |
| **セルフホストランナー（自宅 PC）+ 既存 365 ライセンス** | 電気代のみ | 開発者依存、停止リスク | Phase 1 推奨、Phase 3 で Azure VM 化検討 |
| Azure VM (B2s + Excel 365) | 約 ¥3,500/月（B2s） + Office 365 Business ¥1,500/月 | 高、CI 統合容易 | Phase 3 商用配布開始時 |
| L2 を CI で実行しない（手動のみ）| ¥0 | テスト価値半減 | **不採用** |

### 7.3 PR ゲート

| ブランチ | L1 | L2 | L3 | 手動チェックリスト |
|---|---|---|---|---|
| feature ブランチ → `develop` | **必須**（全 PR） | label `run-l2` 付与時のみ | ❌ | ❌ |
| `develop` → `main`（リリース PR） | 必須 | **必須**（自動、`base_ref == main` ガード） | **必須**（自動、同上） | **必須**（リリースノートに添付） |
| nightly schedule | — | **必須**（毎夜回す） | ❌ | ❌ |
| リリースタグ `v*` | 必須 | 必須 | **必須** | — |

> §1 / §2.L2/L3 / §7.1 Actions サンプルとこの表が三位一体で一致するよう運用する（`review/0508_1356_codex.md` Finding 1 修正後）。

---

## 8. 既知の落とし穴とアンチパターン

### 8.1 Excel COM の落とし穴

| 罠 | 症状 | 対策 |
|---|---|---|
| Excel プロセス残留 | `EXCEL.EXE` がタスクマネージャに残り、次回テスト失敗 | `IDisposable.Dispose` で `App.Quit() + Marshal.FinalReleaseComObject + GC.Collect`。テスト基底クラスで強制 |
| `for each ws in Worksheets` で COM Wrapper リーク | 数千シートで OOM | `using` で囲めない COM オブジェクトは明示的に `Marshal.ReleaseComObject` を ファイナリーで呼ぶ |
| `[Collection]` 未指定で並列実行 | テスト間で Excel 状態を破壊しあう | 全 L2 テストに `[Collection("Excel")]` 強制（CI lint 検討） |
| Excel ダイアログがバックグラウンドで開く | テストがタイムアウト | `App.DisplayAlerts = false` + `Workbook.Close(SaveChanges: false)` |
| Excel バージョン違いで Interop 列挙値の意味が変わる | 例: `XlSheetVisibility` の値域差 | テスト用 fixture を Excel 2016 で作成して保存（最古サポートで作る） |

### 8.2 Excel-DNA 固有の落とし穴

| 罠 | 対策 |
|---|---|
| `ExcelDnaUtil.Application` が L2 環境で機能しない（Excel-DNA ホスト外） | **Phase 1 リファクタで `IExcelApplicationProvider` 注入**。Command コンストラクタで受け取り、production では `ExcelDnaUtil.Application` を返す実装、テストでは PIA 経由の Application を渡す |
| packed `.xll` をテストから直接ロードできない | L2 では packed 前の DLL 参照のみテスト。packed `.xll` は L3 / 手動でカバー |
| net462 マルチターゲット（Phase 1 後半）でテストが二重実行される | テストプロジェクトは net8.0-windows 単一を維持、本体のみマルチターゲット |

### 8.3 アンチパターン

- ❌ `Excel.Application` のラッパインターフェースを自作してモック → 巨大化して破綻
- ❌ L1 で Range.Value の挙動を「想定で」テスト → 実 Excel と乖離する。L2 で実機検証
- ❌ L3 で「全機能 1 ケースずつ」 → 維持破綻、Phase 4 で半数が常時 red になる
- ❌ テスト用 .xlsx を毎回プログラムで生成 → 遅い・差分が出る。フィクスチャはチェックインする
- ❌ Excel 起動時間を待つ `Thread.Sleep(5000)` → flaky の温床。`SpinWait.SpinUntil` + 状態 Polling
- ❌ テスト失敗時にスクリーンショット未取得 → CI で原因不明に。L3 では `window.CaptureToFile` を `try/finally` で

---

## 9. カバレッジ目標とゲート

### 9.1 数値目標（要件定義 §7.6 準拠）

| Phase | L1 行カバレッジ | L1 分岐カバレッジ | L2 機能カバレッジ |
|---|---|---|---|
| Phase 0 | Core 部 70% | 60% | — |
| Phase 1 | Core 部 80% | 70% | MVP 7 + 無料コア 6 機能（要件 §6.2.2、累計 13）のうち 80% に L2 1 ケース以上 |
| Phase 2 | 80% | 75% | 全機能 90% |
| Phase 3+ | 85% | 80% | 95% + ライセンス系 100% |

### 9.2 計測方法

```powershell
# 既存の coverlet.collector で出力 → reportgenerator で集約
dotnet test tests/RelaxToolsNext.Tests `
  --collect:"XPlat Code Coverage" `
  --results-directory ./coverage

dotnet tool run reportgenerator `
  -reports:coverage/**/coverage.cobertura.xml `
  -targetdir:coverage/report `
  -reporttypes:Html
```

### 9.3 PR ブロックルール

- L1 緑 → 必須（全 PR）
- L1 カバレッジが Phase 目標を **3pt 以上下回るとブロック**（緩衝域あり）
- 新規 `Features/{Name}/{Name}Core.cs` 作成時、対応する `*CoreTests.cs` が無いと CI で警告（Phase 1 で linter 化検討）

---

## 10. 意思決定ログと未解決事項

### 10.1 本書で確定したこと

- 3 層モデル（L1/L2/L3）採用 → ADR-009
- Phase 0 は L1 + 手動チェックリストのみ
- Phase 1 で `IExcelApplicationProvider` を導入し L2 駆動可能化
- L3 ツールは ADR-009 の WinAppDriver を維持。Phase 2 着手時に FlaUI を再評価し、切替が妥当なら ADR-010 で Supersede（v1.1 改訂）
- L2 / L3 の実行頻度: L1 = 全 PR / L2 = label `run-l2` + nightly + リリース PR / L3 = リリース PR + リリースタグのみ（§1 / §2 / §7.3 すべてこの行に揃える）
- L2 NuGet: `ExcelDna.Interop` を採用（`Microsoft.Office.Interop.Excel` namespace を内包、`EmbedInteropTypes=true` 不要、ADR-009 §727 と等価効果）

### 10.2 未解決（`docs/questions.md` に **追記済み** — 詳細は同ファイル参照）

| ID | 内容 | 仮置き判断 | 撤回可能性 |
|---|---|---|---|
| Q-T01 | CI で Excel 365 をどう調達するか（GitHub-hosted Office Deployment Tool / セルフホスト / Azure VM） | Phase 1 はセルフホスト | 高（Phase 3 で Azure VM 化が現実的） |
| Q-T02 | `IExcelApplicationProvider` の導入を Phase 0 撤退判定後の Phase 1 スプリント 1 に置くか | スプリント 1 固定 | 中（Phase 1 着手時の設計レビューで微調整） |
| Q-T03 | L3 を nightly に入れるか、リリース前のみか | リリース前のみ | 低（Phase 2 で再評価） |
| Q-T04 | パフォーマンステスト（§7.1）を L2 に含めるか別ジョブにするか | L2 に含める（5.4 サンプル参照） | 中 |
| Q-T05 | Excel 互換性マトリクス（2016/2019/2021/365 × x86/x64）の実機検証は手動 vs Azure VM ファーム | Phase 1 はリリース前手動、Phase 4 で VM ファーム化検討 | 高 |

> 状態管理は **`docs/questions.md` を Single Source of Truth** とする。本書はサマリ表のみを保持し、判断変更時は questions.md を更新後に本書を追従する。

### 10.3 リスクと早期警告シグナル

| リスク | 検知方法 | 対応 |
|---|---|---|
| L2 が flaky 化（成功率 90% 切る）| CI の連続 1 週間集計 | プロセス残留対策の強化、最悪 nightly 化 |
| L3 が壊れて常時 red | 1 ケースが 3 PR 連続赤 | quarantine ラベルで除外 → Phase レビューで delete 判断 |
| カバレッジが Phase 目標から離れる | 月次集計 | Core 切り出し不足の sign。リファクタ task 起票 |
| Excel ライセンス調達が CI で詰む | Phase 1 早期に判明 | Q-T01 を Phase 1 スプリント 1 で結論出す |

---

## 付録 A: 関連文書

- `docs/feature/relaxtools-技術アーキテクチャ.md` ADR-009（本書の上位決定）
- `docs/feature/relaxtools-要件定義.md` §7.1（性能）、§7.5（互換性）、§7.6（保守性）
- `docs/feature/relaxtools-MVP進行ガイド.md` §6.2（撤退判定）
- `docs/07_mvp-roadmap.md` 各機能 DoD
- `CLAUDE.md` 機能スケルトン規約 / コーディング規約

## 付録 B: ADR-009 とのトレーサビリティ

| ADR-009 決定項目 | 本書の対応箇所 |
|---|---|
| L1 Phase 0 から導入 | §2 / §4（既存路線維持） |
| L2 Phase 1 から導入、Command Application 注入リファクタ | §5.4 / §10.2 Q-T02 |
| L2 namespace = `Microsoft.Office.Interop.Excel`、Office バージョン依存対策必要 | §2 / §5.2（NuGet は `ExcelDna.Interop`、`EmbedInteropTypes` を package で吸収＝§727 と等価） |
| L3 Phase 2 から、Pro 主要 5 機能のみ | §6.3 |
| L3 ツール = WinAppDriver + Appium.WebDriver | §6.1（**ADR-009 維持**、Phase 2 着手時に FlaUI 切替を再評価し、妥当なら ADR-010 で Supersede） |
| WinAppDriver Phase 0 不採用 | §3 表 |
| Excel COM モック不採用 | §8.3 アンチパターン |
| 手動チェックリスト併用 | §4 |
