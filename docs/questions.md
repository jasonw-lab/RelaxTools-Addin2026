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

### Q-004: 認め印（F-MVP-05）の図形サイズ・色のカスタマイズ範囲

- 状況: オリジナル RelaxTools は色・サイズ・テキスト方向を細かくカスタマイズ可能。Phase 0 でどこまで対応するか
- 仮置きの選択肢: **赤・直径 1cm・縦書き固定の最小実装**。カスタマイズは Phase 1 で `OptionsDialog` を追加して対応
- 撤回コスト: 低
- 期限: F-MVP-05 着手時

### Q-005: 十字カーソル（F-MVP-04）の実装手段

- 状況: 候補は (a) 条件付き書式、(b) `Worksheet_SelectionChange` イベントで動的に範囲塗り替え、(c) Shape オーバーレイ。それぞれパフォーマンスとユーザー視認性が異なる
- 仮置きの選択肢: **(a) 条件付き書式**（最も実装が単純、パフォーマンス影響最小）。トグルで条件付き書式の追加/削除
- 撤回コスト: 中（実装をやり直す可能性）
- 期限: F-MVP-04 着手時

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

### Q-009: 十字カーソル (F-MVP-04 / H-01) の Free / Pro 配置

- 状況: 本プロジェクトの要件定義 §6.2.1 では F-MVP-04 を **Phase 0 MVP（Free 版）**として扱うが、オリジナル解析文書 `../RelaxTools-Addin/docs/original-analysis/03-original-migration-priority.md` の Phase 2 表 #9 では **Pro 候補**としている（理由: 描画性能改善余地が大きい / 大画面 Excel での重宝度）
- 仮置きの選択肢: **本プロジェクトの要件定義通り Free MVP として実装**。Phase 1 以降で「Pro 限定の高機能版（カスタム色 / セル単位ハイライト / Excel イベント連携）」を上乗せする二層構成を検討
- 撤回コスト: 中（実装後に Pro 化する場合は機能フラグ追加が必要）
- 期限: F-MVP-04 着手前（Session 5 開始時）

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

---

## 解決済み

### Q-003: Hiragana ⇔ Katakana 変換の実装方法 (2026-05-08 Day 3 / Session 4 で解決)

- 解決方針: **自前実装**（Unicode 範囲シフト、U+3041〜U+3096 ⇔ U+30A1〜U+30F6 を 0x60 シフト）。`Microsoft.VisualBasic.Strings.StrConv` は依存追加が不要なため不採用
- 実装場所: `src/RelaxToolsNext/Features/CharConvert/CharConvertCore.cs` の `ToHiragana` / `ToKatakana`
- テスト: `tests/RelaxToolsNext.Tests/Features/CharConvert/CharConvertCoreTests.cs` に Theory 16 + Fact 5 を追加
- 残: 半角カナ対応は Q-012 として分離
