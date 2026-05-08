# 質問ログ — Phase 0

実装中に判断が分かれた点を記録する。原則「作業を止めない」ため、仮置きの選択肢を採用して進める。次回ユーザー確認のタイミングで決定する。

## フォーマット

```
### Q-NNN: タイトル
- 状況:
- 仮置きの選択肢: 
- 撤回コスト: 低 / 中 / 高
- 期限: いつまでに決めるべきか
```

---

### Q-001: ExcelDna.AddIn のバージョン固定

- 状況: テンプレート生成時の `*-*` 指定により `ExcelDna.AddIn 1.10.0-preview4` が NuGet から引かれている。preview 版を pin するか、stable の 1.9.0 にダウングレードするか
- 仮置きの選択肢: **`1.10.0-preview4` のまま継続**（template の既定）。ビルド成功・動作確認まで進めて問題が出たら 1.9.0 に戻す
- 撤回コスト: 低（csproj 1 行差し替えで戻せる）
- 期限: Phase 0 終盤の総合動作確認時に再確認

### Q-002: net462 マルチターゲットの導入時期

- 状況: ADR-002 では最終形を `net8.0-windows + net462` と定めるが、Phase 0 では `net8.0-windows` のみで進めている
- 仮置きの選択肢: **Phase 0 は net8.0-windows 単一**（ADR-002 の段階的導入解釈）。Phase 1 後半で net462 を追加
- 撤回コスト: 中（csproj 修正 + マルチターゲット起因のビルドエラー対応）
- 期限: Phase 1 開始時

### Q-006: テストプロジェクトの TargetFramework

- 状況: 本体は `net8.0-windows`。テストプロジェクトは `net8.0`（Windows 依存なし）か `net8.0-windows` か
- 仮置きの選択肢: **`net8.0`**。Core クラスは Excel COM 非依存なので Windows 限定にする必要なし。ただし本体プロジェクトを参照するため、本体の Windows 依存型に触る場合のみ `net8.0-windows` に変更
- 撤回コスト: 低
- 期限: テストプロジェクト追加時（即決）

### Q-007: Phase 0 で `[ProFeature]` 属性は実装すべきか

- 状況: ADR-008 で「Pro 機能には `[ProFeature]` 属性を付け Roslyn Analyzer で検証」を将来計画として定義。Phase 0 でこの仕掛けを準備するか
- 仮置きの選択肢: **属性定義のみ用意し Analyzer は Phase 1 で**。F-MVP-07 のライセンス基盤の一部として `[ProFeature]` 属性クラスだけ追加。Phase 0 で実利用なし
- 撤回コスト: 低
- 期限: F-MVP-07 着手時

### Q-008: Properties/ フォルダの扱い

- 状況: 前回 push 後に `src/RelaxToolsNext/Properties/` という未追跡フォルダが出現（VS / SDK が自動生成）
- 仮置きの選択肢: **無視（gitignore 追加せず、必要なら次セッションで `launchSettings.json` ごと commit）**
- 撤回コスト: 低
- 期限: Phase 1 開始時

### Q-010: F-MVP-03 文字種変換のアンドゥサポート

- 状況: プロンプト集 §4 F-MVP-03 仕様の「アンドゥ可能（操作前にアンドゥポイント設定）」を Phase 0 で実装するか。Excel-DNA 経由のマクロ変更は Excel 標準のアンドゥスタックに乗らないため、`Application.OnUndo` 登録 + 元値の保存・復元の自前実装が必要
- 仮置きの選択肢: **Phase 0 では実装しない**。`CharConvertCommand` 末尾コメントで未実装を明記。Phase 1 で `IUndoableCommand` インタフェース + 元値スナップショット機構として F-MVP-04 (十字カーソル復元) と統合的に実装する
- 撤回コスト: 低（後付けで `OnUndo` 登録を追加するだけ）
- 期限: Phase 1 開始時

### Q-011: F-MVP-03 リボン UI のドロップダウン化

- 状況: プロンプト集 §4 F-MVP-03 仕様は「リボンドロップダウンから変換種別を選択」。本実装は 6 ボタン分割（半角/全角/大小/カナ/ひら）で「文字列処理」グループに 6 ボタン並列。グループが膨らむ
- 仮置きの選択肢: **Phase 0 は 6 ボタン並列**。Phase 1 で Ribbon `<dropDown>` + `<item>` に再構成し、関連の他機能（トリム/改行除去 等、機能比較表 F2-21）と同居させる
- 撤回コスト: 低（XML と onAction 名変更のみ）
- 期限: Phase 1 着手時

### Q-012: F-MVP-03 半角カナ (U+FF66 〜 U+FF9D) 対応

- 状況: ToHiragana / ToKatakana は全角カタカナ (U+30A1 〜 U+30F6) のみ対象。半角カナ (`ｱ` 等) はそのまま素通り。実装は `Strings.StrConv` 同等のテーブル変換が必要
- 仮置きの選択肢: **Phase 0 では半角カナを対象外**。テストで「半角カナは変換されない」ことを明記。Phase 1 で `ToWideKatakana` (半角→全角) を別関数として追加
- 撤回コスト: 低（関数追加のみ）
- 期限: Phase 1 開始時

### Q-T01: CI で Excel 365 をどう調達するか（L2 統合テスト用）

- 状況: ADR-009 で Phase 1 から L2 統合テストを CI で回す方針。GitHub-hosted `windows-latest` には Excel が同梱されないため、(a) Office Deployment Tool で 365 を都度インストール、(b) セルフホストランナー（自宅 PC）+ 既存 365、(c) Azure VM (B2s) + Office 365 Business のいずれか
- 仮置きの選択肢: **(b) Phase 1 はセルフホストランナー**。Phase 3 商用配布開始時点で Azure VM 化を再評価
- 撤回コスト: 高（CI 設定とランナー登録の入れ替えが発生、ただし Phase 3 移行時にどのみち再設計予定）
- 期限: Phase 1 スプリント 1（L2 基盤構築時）

### Q-T02: `IExcelApplicationProvider` 注入リファクタの実施タイミング

- 状況: 現状 `A1SaveCommand.Execute()` は内部で `ExcelDnaUtil.Application` を取得しており、L2 テストから駆動できない。ADR-009 / テスト戦略 §5.4 では Phase 1 スプリント 1 で `IExcelApplicationProvider` 注入に変更する想定
- 仮置きの選択肢: **Phase 1 スプリント 1 の最初のタスクに固定**。Phase 0 ではリファクタしない（撤退判定の動作優先）
- 撤回コスト: 中（既存 5 Command の引数変更 + DI コンテナ要否の判断）
- 期限: Phase 1 着手時

### Q-T03: L3 UI E2E テストを nightly に入れるか

- 状況: ADR-009 で L3 は Phase 2 から / Pro 主要 5 機能のみ。実行頻度を nightly にするか「リリース前のみ」にするか未確定
- 仮置きの選択肢: **リリース前のみ**（壊れやすさによる開発体験悪化を避ける）。Phase 2 の安定状況で nightly 化を再評価
- 撤回コスト: 低（GitHub Actions の `on:` トリガー変更のみ）
- 期限: Phase 2 着手時

### Q-T04: パフォーマンステスト (§7.1) を L2 に含めるか別ジョブにするか

- 状況: 50 シート 1 秒以内などの非機能要件を、通常の L2 テストと同一プロジェクトに `Stopwatch` で混ぜるか、`BenchmarkDotNet` で別ジョブ化するか
- 仮置きの選択肢: **L2 に `Stopwatch` で混ぜる**（テスト戦略 §5.4 のサンプル方針）。CI runner の性能ばらつきが顕著になったら Phase 2 で BenchmarkDotNet 別ジョブ化
- 撤回コスト: 中（移行時にケース書き換え発生）
- 期限: Phase 1 L2 基盤構築時

### Q-T05: Excel 互換性マトリクス検証の自動化（2016 / 2019 / 2021 / 365 × x86 / x64）

- 状況: §7.5 で Excel 2016〜365 + x86/x64 サポート要件。手動検証 vs Azure VM ファームのいずれかで担保が必要
- 仮置きの選択肢: **Phase 1 はリリース前手動検証のみ**（バージョンごとに開発者が VM で確認）。Phase 4 AppSource 出展時点で Azure VM ファーム化を再検討
- 撤回コスト: 高（VM ファーム構築は工数大）
- 期限: Phase 4 開始時 or 互換性バグの市場報告が出た時点

### Q-T06: L2 統合テスト Interop の NuGet 選定（`ExcelDna.Interop` vs `Microsoft.Office.Interop.Excel` + `EmbedInteropTypes=true`）

- 状況: ADR-009 §659 は L2 namespace を `Microsoft.Office.Interop.Excel` と決定、§727 (Negative) で `EmbedInteropTypes=true` 必要と記載。テスト戦略 §5.2 csproj 雛形は `ExcelDna.Interop`（types を internalize 済）を採用しており、両者は **mitigation 効果は等価** だが入手手段が異なる
- 仮置きの選択肢: **`ExcelDna.Interop` 採用**（ExcelDna が Microsoft 公式 PIA を再パッケージ済、`EmbedInteropTypes` 設定が package 側で吸収される、ADR-009 §727 と等価）。手動 COMReference + `EmbedInteropTypes=true` ではなく package 1 行で済む簡便さを優先
- 撤回コスト: 低（csproj 1 行差し替え）。実装後の置換は中（参照範囲が広がっていれば）
- 期限: Phase 1 L2 プロジェクト雛形作成時（最初の L2 テスト着地直前）
- 関連: `review/0508_1356_codex.md` Finding 2、`docs/feature/relaxtools-テスト戦略.md` §2 / §5.2 / §10.1

### Q-T07: L3 UI E2E ツール `WinAppDriver` vs `FlaUI` の Phase 2 再評価

- 状況: ADR-009 §660 は L3 ツールを `WinAppDriver + Appium.WebDriver` で Accepted。WinAppDriver は v1.2.1（2018）以降公式更新が事実上停止、FlaUI（OSS、保守活発）が代替候補。テスト戦略 §6.1 v1.0 では FlaUI を「本プロジェクト推奨」と書き ADR-009 を実質上書きしていたため、v1.1 で「Phase 2 着手時の再評価候補」に修正
- 仮置きの選択肢: **ADR-009 維持（WinAppDriver）**。Phase 2 着手時に WinAppDriver の保守状況・Excel 2019/365 リボン UIA 安定性・self-hosted ランナーでのサーバプロセス管理コスト・C# 単一スタック合致度を再評価し、切替が妥当なら ADR-010 で ADR-009 を Supersede
- 撤回コスト: 中（Phase 2 開始後にツール切替は L3 全テスト書き直し ≈ 数日工数）
- 期限: Phase 2 着手時（2026-Q4 想定）
- 関連: `review/0508_1356_codex.md` Finding 5、`docs/feature/relaxtools-テスト戦略.md` §6.1 / §10.1 / 付録 B、ADR-009

---

## 解決済み

### Q-003: Hiragana ⇔ Katakana 変換の実装方法 (2026-05-08 Day 3 / Session 4 で解決)

- 解決方針: **自前実装**（Unicode 範囲シフト、U+3041〜U+3096 ⇔ U+30A1〜U+30F6 を 0x60 シフト）。`Microsoft.VisualBasic.Strings.StrConv` は依存追加が不要なため不採用
- 実装場所: `src/RelaxToolsNext/Features/CharConvert/CharConvertCore.cs` の `ToHiragana` / `ToKatakana`
- テスト: `tests/RelaxToolsNext.Tests/Features/CharConvert/CharConvertCoreTests.cs` に Theory 16 + Fact 5 を追加
- 残: 半角カナ対応は Q-012 として分離

### Q-005: 十字カーソル（F-MVP-04）の実装手段 (2026-05-08 Day 4 / Session 5 で解決)

- 解決方針: **(a) 条件付き書式**を採用 (仮置き通り)。`=ROW()=CELL("row")` と `=COLUMN()=CELL("col")` の 2 式をシート全体 (`ws.Cells`) に適用、ハイライト色 #FFFFCC (OLE: 0xCCFFFF)
- 実装場所:
  - `src/RelaxToolsNext/Features/CrossCursor/CrossCursorCore.cs` (数式定数 + 自機能 CF 判定)
  - `src/RelaxToolsNext/Features/CrossCursor/CrossCursorState.cs` (ブック単位状態保持)
  - `src/RelaxToolsNext/Features/CrossCursor/CrossCursorCommand.cs` (Excel COM 統合)
- テスト: CrossCursorCoreTests 9 件 + CrossCursorStateTests 5 件 = 計 14 件緑
- 制限事項:
  - SelectionChange 連動は未実装（CELL() の再計算は F9 / 編集時のみ）→ Phase 1 で Q-T02 と統合
  - ブック名キーは重複・リネームに弱い → Phase 1 で `Workbook.FullName` 化

### Q-009: 十字カーソル (F-MVP-04 / H-01) の Free / Pro 配置 (2026-05-08 Day 4 / Session 5 で解決)

- 解決方針: **本プロジェクトの要件定義通り Free MVP として実装** (仮置き通り)。基本トグル ON/OFF は Free に置き、Phase 1 以降で「Pro 限定の高機能版（カスタム色 / セル単位ハイライト / Excel イベント連携）」を上乗せする二層構成を取る
- 影響: `CrossCursorCommand.Toggle()` は Free 機能として無条件で動作。Phase 1 で `[ProFeature]` 属性を付与する派生機能を追加予定

### Q-004: 認め印（F-MVP-05）の図形サイズ・色のカスタマイズ範囲 (2026-05-08 Day 5 / Session 6 で解決)

- 解決方針: **赤・直径 1cm・縦書き・最大 4 文字固定の最小実装** (仮置き通り)
- 実装場所:
  - `src/RelaxToolsNext/Features/Hanko/HankoCore.cs` (定数 + `ValidateName`)
  - `src/RelaxToolsNext/Features/Hanko/HankoCommand.cs` (Application.InputBox + Shapes.AddShape)
- テスト: HankoCoreTests 14 件緑 (Theory: 正常 5 / 文字数超過 3 / 空 3 / 定数 3 + Fact: null 1)
- 制限事項 (Phase 1 へ deferred):
  - 色 / サイズ / フォントは固定 → Phase 1 で `OptionsDialog` + ユーザー設定 JSON 経由のカスタマイズ
  - データ印（楕円 + 日付）は別 Command で Phase 1 追加予定
  - 名前のユーザー設定保存は Phase 1（毎回 InputBox 入力が必要）

### Q-013: F-MVP-06 段落番号の階層 level 抽出方法 (2026-05-08 Day 6 / Session 7 で即解決)

- 状況: ParagraphNumberCore.Generate は各行の階層レベル (1〜N) を引数に取るが、Excel 適用時に「どのセル属性から level を読むか」が未定だった。候補は (a) `Range.IndentLevel` ベース、(b) リボンドロップダウンで level 指定、(c) 隣接列に level を入力させる
- 解決方針: **(a) `Range.IndentLevel + 1` を level として使う** — Excel ネイティブのインデント機能と直感的に対応、UI 追加が不要、複数 level 行を 1 回の操作で扱える
- 実装場所: `src/RelaxToolsNext/Features/ParagraphNumber/ParagraphNumberCommand.cs`
- 副産物 (Q-010 部分対応): 既存セル先頭の番号パターン (`^\d+(\.\d+)*\s*`) を `ParagraphNumberCore.StripExistingNumber` で除去してから再付与する idempotent ロジックを Core に追加。アンドゥ非対応でも再実行で破綻しない
- テスト: ParagraphNumberCoreTests に Theory 15 + Fact 5 を追加 (累計 9 → 29 件緑)
- 制限事項 (Phase 1 へ deferred):
  - リボンドロップダウンで「最大 level」を制限する UI は Q-011 と統合検討
  - インデント機能を使わない既存ブックでは全行 level 1 (フラット番号) になる — ユーザーがインデントを設定する前提
