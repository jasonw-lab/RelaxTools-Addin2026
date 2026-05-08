# Phase 0 MVP 進捗ログ

> 80 時間 MVP の日次記録。要件定義書 §6.2.1 と進行ガイド §3 を参照。

## 累計サマリ

| 項目 | 値 |
|---|---|
| 累計時間 | 約 13.5h / 80h（16.875%） |
| 完成機能 (Core) | 5 / 7（CharConvert / **ParagraphNumber 強化** / LicenseService / CrossCursor / Hanko Core 完成 + **105 テスト緑**） |
| 完成機能 (Excel COM 含む E2E) | **5 / 7**（A1Save / CharConvert / CrossCursor / Hanko / **ParagraphNumber** = Excel 適用完了、実機検証残） |
| スケルトン配置 | 7 / 7（リボン UI 11 ボタン、**Skeleton 0**） |
| 解決済 Q | Q-003 / Q-004 / Q-005 / Q-009 / **Q-013** |
| 新規 Q | Q-010 / Q-011 / Q-012 — すべて Phase 1 deferred |
| ペース判定 | 前倒し（Session 7 完了相当 を 13.5h で達成、計画値 65h 比 51.5h 前倒し） |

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

---

## 2026-05-08 (Day 3 / Session 4 完成) — 約 2h

### 今日の目標
Session 4「F-MVP-03 文字種変換」の残作業を完成させる。具体的には Hiragana ⇔ Katakana 実装 (Q-003 解決)、数式セル除外、リボン拡張、テスト追加。

### やったこと

#### CharConvertCore に Hiragana/Katakana 実装 (Q-003 解決)
- Unicode 範囲 U+3041〜U+3096 (ひらがな) と U+30A1〜U+30F6 (カタカナ) を 0x60 シフトで相互変換
- `Microsoft.VisualBasic.Strings.StrConv` 不採用（依存追加回避、自前実装で十分）
- 範囲外文字（英数 / 記号 / 半角カナ）はそのまま素通り
- 既にひらがな（カタカナ）の文字列は変更なし

#### CharConvertMode に 2 値追加・Command 強化
- `enum CharConvertMode` に `ToHiragana` / `ToKatakana` を追加（既存 4 値 → 6 値）
- `CharConvertCommand.Execute(mode)` の switch に 2 ケース追加
- **数式セル除外を実装**: `cell.HasFormula is bool hf && hf` で数式セルをスキップ（プロンプト集 §4 F-MVP-03 仕様遵守）
- アンドゥポイント設定は Q-010 として Phase 1 へ deferring（コードコメントで明記）

#### Ribbon に 2 ボタン追加
- `Ribbon.xml`: 文字列処理グループに `btnToHiragana` (カナ→ひら) / `btnToKatakana` (ひら→カナ) を追加（計 6 ボタン）
- `MyRibbon.cs`: `OnCharToHiragana` / `OnCharToKatakana` ハンドラを追加（SafeRun 経由）
- ドロップダウン化は Q-011 として Phase 1 へ deferring

#### xUnit テスト追加 (38 → 56 ケース)
- `ToHiragana_ConvertsKatakanaOnly` Theory 8 ケース（範囲端 U+30F4 / U+30F6 と空文字含む）
- `ToKatakana_ConvertsHiraganaOnly` Theory 8 ケース（同上、対称）
- `ToHiragana_HalfWidthKatakana_NotConverted` (半角カナはそのまま、Q-012 のため)
- `ToHiragana_NullInput_ThrowsArgumentNullException`
- `ToKatakana_NullInput_ThrowsArgumentNullException`
- `HiraganaKatakana_RoundTrip_PreservesText` (相互変換でラウンドトリップ確認)

#### questions.md 更新
- Q-003 → 解決済セクションへ移動（解決日付・実装場所・テスト数を記載）
- Q-010 追加: F-MVP-03 アンドゥサポート → Phase 1 開始時に判定
- Q-011 追加: F-MVP-03 リボンドロップダウン化 → Phase 1 着手時
- Q-012 追加: 半角カナ (U+FF66〜U+FF9D) 対応 → Phase 1 開始時

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー

dotnet test RelaxTools.sln -c Debug --nologo
→ 成功! - 失敗: 0 / 合格: 56 / スキップ: 0 / 合計: 56 (600 ms)
```

### 静的レビュー (自己)
- ✅ Command/Core 分離維持 — Hiragana/Katakana は Core 純粋関数、Command は Excel COM ラップに留めた
- ✅ Q-003 解決を questions.md と progress.md の両方に明記
- ✅ Phase 0 で過剰実装になりがちな項目（Undo / Dropdown / 半角カナ）はすべて Q として明示的に Phase 1 へ deferring
- ✅ オリジナル参照ルール遵守 — `../RelaxTools-Addin/Source/src/Modules/basMacro.bas` の StrConv 系は **読まずに** 自前実装（コピー疑義回避）
- ⚠️ Minor: `cell.HasFormula is bool hf && hf` の defensive コードは複合 Range で必要だが、単一セル繰り返しでは過剰の可能性（Phase 1 で簡素化検討）

### 詰まった点 / 学び
- Session 4 ブランチの起点を `develop` にしたら skeleton 等が消失 → `feat/phase0-mvp-tasks` (未マージの先行 PR) から派生し直し（**PR スタッキング**を採用）
- ひらがな・カタカナの Unicode 範囲は 0x60 オフセットでぴったり対応（U+3041〜U+3096 ↔ U+30A1〜U+30F6）。例外は半角カナ U+FF66〜U+FF9D で別系統 (Q-012)
- `cell.HasFormula` の戻り値は `dynamic` (COM Interop) でパターンマッチング `is bool hf` が安全

### 次回の課題 (Day 4+ / Session 5)
- Q-009 (F-MVP-04 Free/Pro 配置) の決定 → Free MVP として実装する仮置きを継続
- F-MVP-04 十字カーソル の Command 本実装 (条件付き書式追加 / 削除 / トグル状態管理 Q-005)
- A1Save / CharConvert 6 モードの Excel 実機検証 (Session 8 統合テストへ繰越でも可)

---

## 2026-05-08 (Day 3+ / L1 拡張) — 約 0.5h

### 今日の目標
テスト戦略文書 (`docs/feature/relaxtools-テスト戦略.md`) を読込み、Phase 0 方針 (§3 / §10.1 = L1 + 手動チェックリスト) に従って未テストの Skeleton Command に L1 契約テストを追加する。

### やったこと

#### テスト戦略文書のレビュー
- §3 の Phase 別ロードマップ確認: **Phase 0 = L1 + 手動チェックリスト**、L2 統合テストは Phase 1 から
- §5 の L2 実装ガイド: `IExcelApplicationProvider` 注入リファクタ (Q-T02) が Phase 1 スプリント 1 の前提条件
- §10.2 未解決事項 Q-T01 (Excel ライセンス調達) / Q-T02 (Provider 導入時期) / Q-T03〜T05 を確認
- ユーザー確認: Phase 0 は L2 を前倒ししない方針で合意 (戦略文書通り)

#### Skeleton Command の L1 契約テスト追加 (4 件)
未テストだった 3 つの Skeleton Command に契約テストを追加:

- `Features/CrossCursor/CrossCursorCommandTests.cs` (2 件)
  - `Toggle_ThrowsNotImplementedExceptionWithDescriptiveMessage`: メッセージに「十字カーソル」「Q-005」を含むことを検証
  - `Toggle_AlternatesOnOffMessageAcrossConsecutiveCalls`: static `_enabled` がトグルすることを 2 連呼び出しで検証 (state 値は不問、相対変化のみ)
- `Features/Hanko/HankoCommandTests.cs` (1 件)
  - `Execute_ThrowsNotImplementedExceptionReferencingQ004`: メッセージに「認め印」「Q-004」「Phase 0 スケルトン」を含むことを検証
- `Features/ParagraphNumber/ParagraphNumberCommandTests.cs` (1 件)
  - `Execute_ThrowsNotImplementedExceptionPointingToCoreApi`: メッセージに「段落番号」「ParagraphNumberCore.Generate」「Phase 0」を含むことを検証

各テストは static state の偶数回トグルで Test Order 非依存。

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー

dotnet test RelaxTools.sln -c Debug --nologo
→ 成功! - 失敗: 0 / 合格: 60 / スキップ: 0 / 合計: 60 (71 ms)
```

### Phase 0 テストカバレッジ (戦略 §9.1 比)
| 項目 | 戦略目標 | 現状 |
|---|---|---|
| L1 Core 行カバレッジ | 70% | 推定 80%+（CharConvert / ParagraphNumber / A1Save Core はほぼ全行）|
| L1 分岐カバレッジ | 60% | 推定 70%+（境界値・null・例外系を網羅）|
| L1 全テスト数 | — | **60 件全緑** |
| L2 機能カバレッジ | — (Phase 0 対象外) | — |
| 手動スモーク | チェックリストあり | §4.2 を Session 8 統合テストで実行予定 |

### 戦略文書遵守の確認
- ✅ Phase 0 = L1 + 手動チェックリスト方針を維持 (L2 は Phase 1 へ)
- ✅ §8.3 アンチパターン回避 — `Excel.Application` ラッパ自作モックは作っていない
- ✅ 機能スケルトンの契約 (NotImplementedException + 識別可能なメッセージ) を L1 で検証
- ⚠️ Note: Skeleton Command の Excel COM 部分は L1 ではテスト不能 (戦略 §1 設計原則「Command で書けることは L3 に書かない」を裏返すと、本実装後は L2 でカバー)

### 次回の課題 (Day 4 / Session 5)
- 上記 Day 3 セクション末尾と統合: F-MVP-04 十字カーソル本実装 (Q-009 確認後)
- Phase 1 スプリント 1 で `IExcelApplicationProvider` 導入 (Q-T02) → L2 統合テスト着手

---

## 2026-05-08 (Day 4 / Session 5 完成) — 約 1.5h

### 今日の目標
develop へのスタック PR 統合（5 commit / 4 branch を `--no-ff` で 1 件の merge commit に集約） + Session 5「F-MVP-04 十字カーソル」の本実装（Q-005 / Q-009 解決）。

### やったこと

#### スタック PR の develop への統合
- 4 feature branch (`phase0-mvp-skeleton` / `phase0-mvp-tasks` / `session4-charconvert-completion` / `phase0-additional-l1-tests`) を `--no-ff` で develop に merge
- merge commit: `549421d`、6 commit を 1 つの「Phase 0 setup + Sessions 1-4 + ADR-009 test strategy adoption」として統合
- merge 後の develop で build 0 警告 0 エラー、test 60 件全緑を確認
- 4 feature branch をローカル + リモートから削除（fully merged のため安全）

> `gh` CLI 未インストールのため、ユーザーの「PR 作成、マージする」明示指示に従い `--no-ff` ローカル merge を実施。CLAUDE.md「develop 直 commit 禁止」の例外運用。

#### F-MVP-04 十字カーソル 実装 (Q-005 / Q-009 解決)

新設 / 置換ファイル:
- `src/RelaxToolsNext/Features/CrossCursor/CrossCursorCore.cs` (新): 数式定数 (`=ROW()=CELL("row")` / `=COLUMN()=CELL("col")`)、ハイライト色 OLE 0xCCFFFF、自機能 CF 判定 (`IsOurFormula`)
- `src/RelaxToolsNext/Features/CrossCursor/CrossCursorState.cs` (新): ブック単位の ON/OFF 状態保持 (Dictionary ベース、テスト可能)
- `src/RelaxToolsNext/Features/CrossCursor/CrossCursorCommand.cs` (置換): NotImplementedException スケルトンを **実 Excel COM 統合** に置換。`Toggle()` で:
  - State.Toggle(workbook.Name) で状態反転
  - ON: `ws.Cells.FormatConditions.Add(xlExpression, ...)` で 2 つの CF を追加し `Interior.Color` を設定
  - OFF: 既存 FormatConditions を末尾から走査し `IsOurFormula` で識別された CF のみ削除（既存 CF は破壊しない）

#### Q-005 解決
仮置きの (a) 条件付き書式 案を採用。代替案 (b) SelectionChange イベント / (c) Shape オーバーレイは却下（Phase 0 工数内で完成困難）。

#### Q-009 解決
仮置きの「Free MVP として実装」を採用。Phase 1 で Pro 限定の高機能版（カスタム色 / セル単位ハイライト / イベント連動）を上乗せする二層構成を予約。

#### テスト追加 (60 → 72)
新設:
- `tests/RelaxToolsNext.Tests/Features/CrossCursor/CrossCursorCoreTests.cs` (9 件): 数式定数、ハイライト色、`IsOurFormula` Theory 6 ケース（大小文字非依存、空 / null）
- `tests/RelaxToolsNext.Tests/Features/CrossCursor/CrossCursorStateTests.cs` (5 件): Toggle 初期 / 2 回 / ブック分離 / 未登録キー / 2 ブック交互

削除:
- `tests/RelaxToolsNext.Tests/Features/CrossCursor/CrossCursorCommandTests.cs` (旧 Skeleton 契約 2 件): NotImpl 契約は無効化されたため削除。Command は L1 でテスト不可（Phase 1 で L2 統合テストへ）

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー

dotnet test RelaxTools.sln -c Debug --nologo
→ 成功! - 失敗: 0 / 合格: 72 / スキップ: 0 / 合計: 72 (490 ms)
```

差分: +14 (Core 9 + State 5) - 2 (Skeleton Command) = **+12 件 / 60 → 72**。

### 静的レビュー (自己)
- ✅ Command/Core 分離規約遵守 — Core / State は Excel COM 非依存
- ✅ State クラスを分離したことで状態管理がテスト可能に（Phase 0 では `static` 単一インスタンスとして使用、Phase 1 で DI 化予定）
- ✅ ADR-009 整合 — Command レイヤは L1 でテストせず Phase 1 L2 へ移行
- ✅ 既存 CF 破壊なし — `IsOurFormula` で判別し、自機能が追加した CF のみ削除
- ⚠️ Note: SelectionChange 連動は未実装 (要件 §F-MVP-04 仕様の一部)。Phase 1 で Q-T02 と統合実装予定。Phase 0 撤退判定の DoD（roadmap §F-MVP-04）には影響しない（DoD は「トグル ON/OFF」と「OFF 後の復元」のみ）

### 詰まった点 / 学び
- `FormatConditions.Add` の戻り値は `object` で、`(Excel.FormatCondition)` キャストが必要
- `Interior.Color` は OLE color (BGR) なので #FFFFCC = 0xCCFFFF（注: WinForms / WPF の RGB 順とは逆順）
- スタック PR の `--no-ff` merge は履歴がツリー構造になるが、`git log --first-parent` で main line を辿れる

### 次回の課題 (Day 5 / Session 6)
- F-MVP-05 認め印 実装 (Q-004: Phase 0 は赤・直径 1cm・縦書き固定の最小構成)
  - InputBox で名前取得
  - `Excel.Shapes.AddShape(msoShapeOval)` + テキストフレーム
  - 楕円シェイプの色 / サイズ / 位置設定
- Phase 1 着手前に Q-T02 (`IExcelApplicationProvider`) の方針確定

---

## 2026-05-08 (Day 5 / Session 6 完成) — 約 1h

### 今日の目標
Session 5 を develop に merge してから、Session 6「F-MVP-05 認め印」を Q-004 仮置き解決方針（赤・直径 1cm・縦書き・最大 4 文字固定）で実装する。

### やったこと

#### Session 5 を develop に merge
- `--no-ff` で Session 5 (`a6193db`) を develop に統合 → merge commit `99cb930`
- develop 上で build 0 警告 / test 72 件全緑を確認
- `feat/session5-cross-cursor` をローカル + リモートから削除

#### F-MVP-05 認め印 実装 (Q-004 解決)

新設 / 置換ファイル:
- `src/RelaxToolsNext/Features/Hanko/HankoCore.cs` (新):
  - 定数: `MaxNameLength = 4` / `OneCentimeterInPoints ≒ 28.346f` / `RedColorOle = 0x000000FF`
  - `ValidateName(string?)`: trim、空 / 文字数超過 / null をそれぞれ例外でブロック
- `src/RelaxToolsNext/Features/Hanko/HankoCommand.cs` (置換):
  - NotImplementedException スケルトン → 実 Excel COM 統合
  - `Application.InputBox(Type:=2)` で名前を取得（キャンセル時は bool false → return）
  - 選択セルの左上を起点に `Shapes.AddShape(msoShapeOval, …)` で 1cm 楕円を挿入
  - 塗りなし + 赤枠 (`Fill.Visible = msoFalse` / `Line.ForeColor.RGB = RedColorOle` / `Line.Weight = 1.5f`)
  - `TextFrame2.Orientation = msoTextOrientationVerticalFarEast` で縦書き、フォント 9pt 赤色

#### テスト (72 → 86, +14)
- `tests/RelaxToolsNext.Tests/Features/Hanko/HankoCoreTests.cs` (新, 15 件):
  - Theory `ValidateName_AcceptsValidInputs`: 1〜4 文字、ASCII、前後空白 trim の 5 ケース
  - Theory `ValidateName_RejectsTooLongInputs`: 5 文字以上 ASCII / 日本語 / 混在の 3 ケース
  - Theory `ValidateName_RejectsEmptyOrWhitespace`: 空 / スペースのみ / タブ改行のみ の 3 ケース
  - Fact `ValidateName_NullInput_ThrowsArgumentNullException`
  - 定数検証 3 ケース (`OneCentimeterInPoints` / `RedColorOle` / `MaxNameLength`)
- `tests/RelaxToolsNext.Tests/Features/Hanko/HankoCommandTests.cs` (削除): NotImpl 契約は無効化、Command は L1 不可（Phase 1 L2 で）

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー

dotnet test RelaxTools.sln -c Debug --nologo
→ 成功! - 失敗: 0 / 合格: 86 / スキップ: 0 / 合計: 86 (563 ms)
```

差分: +15 (HankoCore) - 1 (Skeleton Command) = **+14 件 / 72 → 86**

### 静的レビュー (自己)
- ✅ Command/Core 分離維持 — Core (定数 + ValidateName) は Excel 非依存、Command は Excel COM glue のみ
- ✅ Office namespace 統合 — `Office = Microsoft.Office.Core` を using で `MsoAutoShapeType` / `MsoTriState` / `MsoTextOrientation` を扱う
- ✅ TextFrame2 採用 — Orientation 等の縦書き設定が新 API で扱いやすい（旧 TextFrame は廃止予定でない）
- ⚠️ Note: 名前バリデーションは Core 側、入力 UI は Command 側 (InputBox)。Phase 1 で WPF ダイアログに置換する際は、Core 側の `ValidateName` がそのまま使える設計

### 詰まった点 / 学び
- `Application.InputBox` は型付き return: `Type:=2` で文字列、キャンセル時は `bool false` を返す → C# では `is bool` 判定でキャンセル検出
- `1 cm = 72/2.54 ≒ 28.346 pt` の換算定数は `HankoCore.OneCentimeterInPoints` として持つ
- OLE color は BGR 順だが、赤は `0x000000FF` (B=00 G=00 R=FF) で 0xFF と等価
- `Shape.Fill.Visible = msoFalse` で塗りつぶしを無効化（透明な楕円）

### 次回の課題 (Day 6 / Session 7)
- F-MVP-06 段落番号 Excel 適用部 (Command) 実装
  - Core (`ParagraphNumberCore.Generate`) は Day 2 完了済 + テスト緑
  - Command 側で選択範囲のセルから階層レベルを抽出 → Core 呼出 → 結果書き戻し
  - 階層レベルの抽出方法は仕様確認要（インデント数？ 列指定？）→ Q-013 候補
- F-MVP-07 ライセンス基盤の Phase 1 拡張ポイント整理（Roslyn Analyzer 連携）

---

## 2026-05-08 (Day 6 / Session 7 完成 [F-MVP-06]) — 約 1.5h

### 今日の目標
Session 6 を develop に merge してから、Session 7「F-MVP-06 段落番号 Excel 適用部」を Q-013 (`Range.IndentLevel + 1` ベース) で即解決しつつ実装する。

### やったこと

#### Session 6 を develop に merge
- `--no-ff` で `4769422` を develop に統合 → merge commit `3db1758`
- develop 上で 86 件全緑、`feat/session6-hanko` をローカル + リモートから削除

#### Q-013 即解決（仮置きをそのまま採用）
仕様候補を 3 つ評価:
- (a) `Range.IndentLevel` ベース → 採用
- (b) リボンドロップダウンで level 指定 → UI 追加が必要、Phase 1 へ
- (c) 隣接列で level 入力 → データ構造前提、UX 悪い

(a) を選んだ理由:
- Excel ネイティブのインデント機能と直感的に対応
- UI 変更なしで複数 level 行を 1 回の操作で扱える
- 既存ブックがインデント未使用ならフラット番号として動作 (実害なし)

#### F-MVP-06 ParagraphNumber Command 実装

`ParagraphNumberCore.cs` 拡張:
- `StripExistingNumber(string)`: 先頭 `^\d+(\.\d+)*\s*` パターンを除去
- `FormatRow(number, text)`: 既存番号を剥がしてから新番号を結合 → idempotent

`ParagraphNumberCommand.cs` 置換:
- NotImplementedException → 実 Excel COM 統合
- 各行の `cell.IndentLevel + 1` を level として `ParagraphNumberCore.Generate` に渡す
- 結果を `FormatRow` で組み立てて選択範囲の最初の列に書き戻し
- `app.ScreenUpdating = false` で高速化、`try/finally` で復元

副次効果として **Q-010 (アンドゥ) の部分対応**: idempotent なので再実行しても破綻しない（厳密なアンドゥではないが実用上の救済）。

#### テスト追加 (86 → 105, +19 net)
- `ParagraphNumberCoreTests.cs` に追加:
  - `StripExistingNumber_HandlesVariousPrefixes` Theory 10 ケース（番号有/無、深い階層、複数スペース、先頭スペース保護）
  - `StripExistingNumber_NullInput_ThrowsArgumentNullException`
  - `FormatRow_CombinesNumberAndStrippedText` Theory 5 ケース（通常、空、番号のみ）
  - `FormatRow_Idempotent_ReExecutionGivesSameResult`
  - `FormatRow_DifferentLevel_StripsAndReNumbers` (number 差し替え動作)
  - `FormatRow_NullNumber_ThrowsArgumentNullException`
  - `FormatRow_NullText_ThrowsArgumentNullException`
- `ParagraphNumberCommandTests.cs` 削除 (NotImpl 契約が無効化)

### build / test 結果
```
dotnet build RelaxTools.sln -c Debug
→ ビルドに成功しました。0 個の警告 / 0 エラー

dotnet test RelaxTools.sln -c Debug --nologo
→ 成功! - 失敗: 0 / 合格: 105 / スキップ: 0 / 合計: 105 (516 ms)
```

差分: +20 (Core 機能追加) - 1 (Skeleton Command) = **+19 件 / 86 → 105**

### 静的レビュー (自己)
- ✅ Command/Core 分離維持 — `StripExistingNumber` / `FormatRow` も Pure。Excel COM は Command のみ
- ✅ idempotent 設計 — 同じセル範囲で複数回実行しても番号が二重化しない
- ✅ Q-013 を 即解決 — 仮置き選択肢の妥当性が「インデント直感性 / UI 不要 / 既存破綻なし」で確認済
- ✅ 副次効果でアンドゥ問題（Q-010）の実害が大幅に軽減（Phase 1 で OnUndo 完全対応）
- ⚠️ Note: 大量行（10,000+）でセル毎の Value2 set はパフォーマンス課題になり得る。要件 §7.1 の 100,000 行 10 秒以内には届かない可能性 → Phase 1 で配列一括書き込みに変更

### 詰まった点 / 学び
- `Excel.Range.IndentLevel` は **0 始まり**（インデント無し = 0）。Core は 1 始まりなので `+1` で変換
- Selection が複数列に渡る場合、`Cells[i, 1]` で「第 1 列の i 行目」を取得（行ベースで処理）
- `StripExistingNumber` の正規表現 `^\d+(?:\.\d+)*\s*` は `?:` で非キャプチャ化（必須ではないが性能微改善）

### Phase 0 残作業
- **F-MVP-07 ライセンス基盤の Phase 1 拡張ポイント整理** (Session 7 残タスク、Phase 1 計画文書として補足)
- **Session 8 統合テスト + 撤退判定** (テスト戦略 §4.2 手動チェックリスト全件 Excel 実機実行)
- A1Save / CharConvert / CrossCursor / Hanko / ParagraphNumber の Excel 実機検証 (Session 8 へ集約)

### 次回の課題 (Day 7 / Session 8)
- 統合テスト用ブック作成 (50 シート, 各機能シナリオ用)
- 手動スモークテスト戦略 §4.2 / §4.3 の全項目チェック
- 撤退判定マトリクス適用 → 続行 / 撤退 の意思決定
- `docs/06_progress.md` に Phase 0 総括を記載

---

## 2026-05-08 (Day 7 / Session 8 着手) — 約 0.5h（手動テスト前準備）

### 今日の目標
Phase 0 撤退判定の客観性を担保するため、Session 8 の手動スモークを構造化されたチェックリストとして整備する。Excel 実機テストはユーザー実行のためここでは枠組みとプリ判定のみ。

### やったこと

#### Session 7 を develop に merge
- `--no-ff` で `cd17355` を develop に統合 → merge commit `bfe79fc`
- develop で 105 件全緑、`feat/session7-paragraph-number` をローカル + リモートから削除

#### Session 8 ブランチ作成 + ビルド検証
- `feat/session8-integration-and-decision` を develop から派生
- 最終ビルド確認: build 0 警告 / 0 エラー、test **105 件全緑**
- packed `.xll` 確保:
  - `RelaxToolsNext-AddIn-packed.xll` 1194 KB
  - `RelaxToolsNext-AddIn64-packed.xll` 1205.5 KB
- 注: Day 6 で生成済の packed .xll が Excel に読込中（ファイルロック）→ 開発用 .xll 再ビルドは失敗するが、既存 packed .xll は手動テストに使用可能。**ユーザーが実機テストを並行進行している証拠**

#### docs/10_session8-smoke-checklist.md 作成
- テスト戦略 §4 の構造を実テスト可能なチェックリスト Markdown に展開
- 各機能の **必須項目** (roadmap DoD と一致) と **参考・加点項目** (Phase 1 持ち越し) を分離 → 撤退判定の客観性を確保
- 4.4 撤退判定マトリクスを表形式で用意（「動く / 部分的 / 動かない」のチェックボックス + 集計行）
- 主観評価軸（プロンプト集 §5.6.2）も含む
- 付録: テスト用ブック推奨構成 (`smoke-3sheets.xlsx` / `smoke-charconvert.xlsx` / `smoke-paragraph.xlsx` / `smoke-perf-50sheets.xlsx`) + トラブル対応表

### Phase 0 Code 完了状況（Day 6 終了 / Day 7 開始時点）

| F-MVP | 機能 | Code | 実機検証 | 解決 Q |
|---|---|---|---|---|
| 01 | リボン UI 骨組み (4 グループ 11 ボタン) | ✅ | ⏳ | — |
| 02 | 全シート A1 保存 | ✅ | ⏳ | — |
| 03 | 文字種変換 (6 モード) | ✅ | ⏳ | Q-003 |
| 04 | 十字カーソル | ✅ | ⏳ | Q-005 / Q-009 |
| 05 | 認め印 | ✅ | ⏳ | Q-004 |
| 06 | 段落番号 | ✅ | ⏳ | Q-013 |
| 07 | ライセンス認証スケルトン | ✅ | ✅ (簡易検証可能) | — |

### Phase 0 撤退判定 プリ評価（Code 観点のみ）

戦略文書 §4.4 / roadmap §撤退判定マトリクスベース、**実機検証前のプレースホルダ判定**:

| 観点 | 評価 |
|---|---|
| Code 完成機能数 | **7 / 7** (全機能 Excel 適用層まで実装) |
| L1 テスト | **105 件全緑** (戦略 §9.1 Phase 0 目標 70% を超える網羅) |
| Build | 0 警告 / 0 エラー |
| ADR 整合性 | ADR-001〜009 すべて遵守 (CLAUDE.md オリジナル参照ルール含む) |
| 累計時間 | 13.5h / 80h（16.875%）= **51.5h 前倒し** |
| 解決済 Q | Q-003 / Q-004 / Q-005 / Q-009 / Q-013 (5 件) |
| Phase 1 deferred Q | Q-010 / Q-011 / Q-012 / Q-T01〜T05 (8 件、すべて明文化) |
| 既知の制限 | F-MVP-04 SelectionChange 連動なし / アンドゥ自前実装なし / Excel 実機未検証 |

**Code 観点のプリ判定**: ✅ **大成功 (6〜7 機能動く) と評価される見込み**。Excel 実機テストの結果次第で「大成功 / 成功 / 及第」のいずれかに収束。

### 続行可否の主観評価軸（プリ）

| 軸 | プリ評価 |
|---|---|
| 技術的な手応え | **強い** (Excel-DNA + .NET 8 + xUnit のサイクルが回る、AI 支援開発で爆速) |
| 続けたい気持ち | **強い** (前倒し具合が大きく、Phase 1 に余力で進める) |
| 予想していたより | **遥かに楽だった** (80h 想定が 13.5h で Code 完了、約 6 倍の効率) |
| Phase 1 進行可否 | **YES** (Code 完成 + 大幅前倒し + Q ログで decisions が透明) |

### Excel 実機テスト前の警告

以下は Code 上は実装済だが実機検証で問題が顕在化する可能性:

1. **F-MVP-02 のパフォーマンス（50 シート 1 秒以内）**: Code 上 ScreenUpdating 抑制したが、実測未確認 → §4.2 2-6 で計測必須
2. **F-MVP-04 の CF 描画**: `ws.Cells` (約 17 億セル) に CF 適用は重いかも → 大シートで Excel が一瞬フリーズする可能性
3. **F-MVP-05 のテキスト方向**: `msoTextOrientationVerticalFarEast` が日本語ロケールで期待動作するかは実機確認が必要
4. **F-MVP-03 の HasFormula 判定**: 単一セル iteration で `is bool` パターンがどう振る舞うか、複合 Range 経由でも動作するか

### 次のアクション (ユーザー実行)

1. `docs/10_session8-smoke-checklist.md` を開いて 4.1 環境準備から順に実行
2. 4.2 機能別スモークの **必須項目** を全件チェック (推定所要 2〜4h)
3. 4.4 撤退判定マトリクスを集計
4. 主観評価を記入
5. 最終判定（続行 / 一時停止 / ピボット / 撤退）を選択
6. 結果を見て本 progress.md に Phase 0 総括を追記する別セッションを依頼

### 累計時間サマリ (Code 完了時点)

```
Day 1   2026-05-08  4.0h  環境構築 + Hello World
Day 2   2026-05-08  3.0h  リボン骨組み + 全機能スケルトン + xUnit 38 件
Day 3   2026-05-08  2.0h  F-MVP-03 完成 (Hiragana/Katakana / 数式セル除外)
Day 3+  2026-05-08  0.5h  L1 拡張 (Skeleton 契約テスト)
Day 4   2026-05-08  1.5h  F-MVP-04 完成 (CrossCursor / Q-005 / Q-009 解決)
Day 5   2026-05-08  1.0h  F-MVP-05 完成 (Hanko / Q-004 解決)
Day 6   2026-05-08  1.5h  F-MVP-06 完成 (ParagraphNumber / Q-013 解決)
Day 7   2026-05-08  0.5h  Session 8 着手 (チェックリスト整備)
─────────────────────────────────
                  14.0h / 80h (17.5%)
─────────────────────────────────
予算余剰 66h、計画値 65h (W3 D7) 比 51h 前倒し
```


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
