# Phase 0 — Session 進行フロー

> **入力プロンプト集**: [`docs/feature/relaxtools-ClaudeCode_プロンプト集.md`](feature/relaxtools-ClaudeCode_プロンプト集.md)
> **判定基準**: [`docs/feature/relaxtools-MVP進行ガイド.md`](feature/relaxtools-MVP進行ガイド.md) §6 + [`docs/feature/relaxtools-要件定義.md`](feature/relaxtools-要件定義.md) §14
> **派生ロードマップ**: [`docs/07_mvp-roadmap.md`](07_mvp-roadmap.md) / Day 単位カレンダー: [`docs/08_mvp-tasks.md`](08_mvp-tasks.md)

## 進行フロー全景

```
[Pre]   このチャットで戦略確定                    ← ✅ 完了
[Step 1-2] ローカル準備、Claude Code 起動         ← ✅ 完了 (2026-05-08)
[Session 1] Day 1-3   プロジェクト初期化 + Hello World
[Session 2] Day 4-6   F-MVP-01 リボン UI 骨組み
[Session 3] Day 7     F-MVP-02 全シート A1 保存
[Session 4] Day 8-?   F-MVP-03 文字種変換
[Session 5] Day ?-?   F-MVP-04 十字カーソル
[Session 6] Day ?-?   F-MVP-05 認め印
[Session 7] Day ?-23  F-MVP-06 段落番号 (+ F-MVP-07 ライセンス)
[Session 8] Day 24    統合テスト + 撤退判定
```

> **注**: F-MVP-07（ライセンス認証スケルトン）は、本来 Session 7 内で扱う想定だが、Day 2 のスケルトン投入で先行完了済（`07_mvp-roadmap.md` の前倒し方針）。Session 7 では「設計レビューと Phase 1 拡張ポイント整理」のみ実施する。

## 凡例
`[x]` 完了 / `[~]` 部分完了（Code 完 / 実機検証残 等） / `[-]` 進行中 / `[ ]` 未着手

---

## Pre-Session: 戦略確定（このチャット）

| 項目 | 状態 |
|---|---|
| 戦略文書 5 種を `docs/feature/` に配置 | `[x]` 既存 |
| ADR / 要件定義 / 機能比較 / 市場調査 / MVP 進行ガイドの読込 | `[x]` |
| Phase 0 の撤退判定基準を理解（80h で MVP 7 機能） | `[x]` |

---

## Step 1-2: ローカル準備、Claude Code 起動（プロンプト集 §0）

| 項目 | 状態 | 備考 |
|---|---|---|
| Claude Code (`@anthropic-ai/claude-code`) インストール | `[ ]` | npm 経由、未確認（本セッション内では Web/IDE 経由）|
| `claude login` でサブスク認証 | `[ ]` | 同上 |
| 作業ディレクトリ準備 | `[x]` | `D:\Git\jasonw-lab\RelaxTools2026` |
| 戦略文書 5 種を `docs/` に配置 | `[x]` | `docs/feature/` 配下に既存 |
| Claude Code で対話開始 | `[x]` | 本セッションで実施 |

---

## Session 1: プロジェクト初期化 + Hello World（Day 1-3）

**入力プロンプト**: 集 §1「最初のプロンプト」 / 付録「コピペ用」
**実績**: 2026-05-08（Day 1 ~4h）

| Task | プロンプト | 状態 | 備考 |
|---|---|---|---|
| Task 1: 開発環境検証 | §1 Task 1 | `[x]` | Win11 / .NET SDK 9 (8 Runtime 同居) / Git 2.51 / Node v24.15 / VS Pro 2022 |
| Task 2: ExcelDna.Templates 導入 | §1 Task 2 | `[x]` | 1.9.0 |
| Task 3: プロジェクト初期化 (進行ガイド §2.5 構成) | §1 Task 3 | `[x]` | `src/RelaxToolsNext/` 単一プロジェクト + Features サブフォルダ |
| Task 4: Hello World 動作確認 | §1 Task 4 | `[~]` | Code 完了、`.xll` 生成確認済、**Excel 実機読込は Day 3 で実施** |
| Task 5: `.gitignore` + README | §1 Task 5 | `[x]` | 既存 .gitignore 整備、README 刷新 |
| Task 6: git init + 初回コミット | §1 Task 6 | `[x]` | commit `68014a5` |
| Task 7: `docs/06_progress.md` Day 1 ログ | §1 Task 7 | `[x]` | Day 1 セクション記載 |

**DoD**: Hello World アドインのビルド成果物 (`.xll`) が存在し、Excel での読込手順がドキュメント化されている。

---

## Session 2: F-MVP-01 リボン UI 骨組み（Day 4-6）

**入力プロンプト**: 集 §2
**実績**: 2026-05-08（Day 2、§2 を Day 2 で前倒し実施）

| Task | 状態 | 備考 |
|---|---|---|
| Ribbon.xml 完成（4 グループ 9 ボタン） | `[x]` | プロンプト集 §2 のグループ提案を 4 → 4（基本/文字列/設計書/設定）に再構成 |
| `MyRibbon.cs` に `IRibbonExtensibility` 実装 | `[x]` | 既存テンプレで充足、SafeRun + 9 onAction ハンドラ追加 |
| 各ボタンの onAction を空実装 / Command 連携 | `[x]` | NotImplementedException で「未実装」ダイアログを返すように統一 |
| ビルド成功 + Excel 実機読込確認 | `[~]` | ビルド成功 0 警告、実機確認は Session 3 と統合 |
| 機能 ID と onAction の対応表を `06_progress.md` に記録 | `[~]` | 進捗ログには記載済、独立表は未作成 |

**DoD**: Excel に「RelaxToolsNext」タブが表示され、9 ボタンがクリックできる。
**プロンプト集との差分**:
- 集 §2 は 4 グループ「基本操作 / 設計書 / 印 / ツール」だったが、実装は「セル操作 / 文字列処理 / データ整形 / 設定」を採用（MVP 7 機能に最適化、`docs/questions.md` 追記候補）

---

## Session 3: F-MVP-02 全シート A1 保存（Day 7）

**入力プロンプト**: 集 §3
**実績**: 2026-05-08 Day 2 で Code 完了

| Task | 状態 | 備考 |
|---|---|---|
| `Features/A1Save/A1SaveCore.cs`（テスト可能） | `[x]` | `SelectTargetSheets` / `SelectActiveSheet` 純粋関数 |
| `Features/A1Save/A1SaveCommand.cs`（リボン連携） | `[x]` | ScreenUpdating 抑制 + try/finally で復元 |
| 例外処理（保護シートスキップ等） | `[x]` | Core ロジックで `IsProtected` を条件分岐 |
| `MyRibbon.OnA1Save` への接続 | `[x]` | SafeRun 経由 |
| xUnit テスト 5 ケース（カーソル / ズーム / アクティブ / シート 0 枚 / 保護スキップ） | `[~]` | 5 ケース緑（ズーム検証は Excel 実機側に委譲、Core では Sheet 選択ロジックを検証） |
| Excel 実機での 100 シート 1 秒以内動作確認 | `[ ]` | **未実施**（Session 8 統合テストで実施予定） |
| `docs/06_progress.md` Day 7 ログ追記 | `[~]` | Day 2 ログに統合記載 |

**DoD**: 100 シートのブックで 1 秒以内に処理完了。

---

## Session 4: F-MVP-03 文字種変換（Day 8-? / Day 3 完成）

**入力プロンプト**: 集 §4 + 穴埋め例 F-MVP-03

| Task | 状態 | 備考 |
|---|---|---|
| `CharConvertCore.cs`：半角/全角 ASCII / 大小文字 | `[x]` | 純粋関数、Unicode 範囲計算 |
| `CharConvertCore.cs`：ひらがな ⇔ カタカナ | `[x]` | **Day 3 で実装** (Q-003 解決) — U+3041〜U+3096 ⇔ U+30A1〜U+30F6 を 0x60 シフト |
| `CharConvertCommand.cs`（モード分岐 6 種） | `[x]` | `CharConvertMode` enum 6 値 (Half/Full/Upper/Lower/Hiragana/Katakana) |
| アンドゥポイント設定（操作前） | `[~]` | **Q-010 で Phase 1 へ deferred**（Excel-DNA / VBA マクロは Excel 標準 Undo に乗らないため `OnUndo` 自前登録が必要） |
| 数式セルは値変換対象外（数式保持） | `[x]` | **Day 3 で `cell.HasFormula is bool hf && hf` チェック追加** |
| リボンドロップダウン化 | `[~]` | **Q-011 で Phase 1 へ deferred**（現状は 6 ボタン並列で機能、Phase 1 で `<dropDown>` に再構成） |
| 半角カナ (U+FF66〜U+FF9D) 対応 | `[~]` | **Q-012 で Phase 1 へ deferred**、テストで「半角カナはそのまま」明記 |
| xUnit テスト | `[x]` | **Day 3 時点で 56 ケース緑** (ASCII 16 + 大小 6 + null/RT 3 + Hiragana/Katakana 21 + その他 10) |
| Excel 実機検証 | `[ ]` | **未実施** — Session 8 統合テストへ繰越 |

**DoD**: 選択範囲の文字列が指定 6 モードで変換され、数式セルは壊れない。アンドゥとドロップダウンは Phase 1 へ。

**完了状況**: ✅ Code 完了 (実機検証以外)。56/56 テスト緑、0 警告 0 エラー。

---

## Session 5: F-MVP-04 十字カーソル（Day 4 完成）

**入力プロンプト**: 集 §4 + 穴埋め例 F-MVP-04

| Task | 状態 | 備考 |
|---|---|---|
| トグル状態の保持機構（ブック切替時も維持） | `[x]` | `CrossCursorState` クラス（`Dictionary<string,bool>`）に分離、ブック名キーで管理 |
| 条件付き書式による行/列ハイライト追加 | `[x]` | Q-005 解決。`=ROW()=CELL("row")` / `=COLUMN()=CELL("col")` の 2 式を `ws.Cells` に適用 |
| OFF 時に条件付き書式を削除（既存書式破壊なし） | `[x]` | `CrossCursorCore.IsOurFormula` で自機能 CF のみ判別、末尾から削除 |
| `Worksheet_SelectionChange` イベントで動的更新 | `[~]` | **Phase 1 へ deferred**。CELL() の再計算は F9 / 編集時のみ。Excel-DNA イベント購読は Q-T02 と統合 |
| ブック切替時の状態継承 | `[x]` | `CrossCursorState` がブック名でディクショナリ管理、自動的に保持 |
| xUnit テスト（Core ロジック分） | `[x]` | CrossCursorCoreTests 9 件 + CrossCursorStateTests 5 件 = 14 件緑 |
| Excel 実機検証 | `[ ]` | **未実施** — Session 8 統合テストへ繰越 |
| 解決 Q | `[x]` | Q-005 (CF 方式) / Q-009 (Free MVP 配置) を解決済セクションへ移動 |

**DoD**: ON 時にハイライト表示（CELL() ベース、F9/編集で追従）、OFF で自機能 CF のみ復元、ブック切替で維持。SelectionChange 連動は Phase 1 へ。

**完了状況**: ✅ Code 完了 (実機検証以外)。72/72 テスト緑、0 警告 0 エラー。

---

## Session 6: F-MVP-05 認め印（Day 5 完成）

**入力プロンプト**: 集 §4 + 穴埋め例 F-MVP-05

| Task | 状態 | 備考 |
|---|---|---|
| 設定ダイアログ（WPF or InputBox）で名前入力 | `[x]` | Phase 0 は `Application.InputBox(Type:=2)` 簡略版 (Q-004) |
| 楕円シェイプ + テキストの組合せ図形 | `[x]` | `Shapes.AddShape(msoShapeOval)` + `TextFrame2` |
| 認め印（楕円のみ）/ データ印（楕円+日付）の 2 種類 | `[~]` | **認め印のみ実装**、データ印は Q-004 通り Phase 1 へ deferred |
| 色設定（赤/青/黒） | `[~]` | **赤固定** (Q-004 仮置き解決)、Phase 1 で OptionsDialog 経由カスタマイズ |
| 名前最大 4 文字制約 | `[x]` | `HankoCore.ValidateName` で trim + 空 / 文字数超過 / null をブロック |
| ユーザー設定 JSON への保存 | `[~]` | **Q-004 通り Phase 1 へ deferred** (`%AppData%\RelaxToolsNext\settings.json`) |
| xUnit テスト（名前バリデーションロジック） | `[x]` | HankoCoreTests 15 件緑 (Theory 11 + Fact 4) |
| Excel 実機検証 | `[ ]` | **未実施** — Session 8 統合テストへ繰越 |

**DoD**: 選択セル位置に「赤・直径 1cm・縦書き」の楕円シェイプが挿入され、名前を InputBox で入力できる。

**完了状況**: ✅ Code 完了 (実機検証以外)。86/86 テスト緑、0 警告 0 エラー。

---

## Session 7: F-MVP-06 段落番号（+ F-MVP-07 ライセンス確認）（Day ?-23）

**入力プロンプト**: 集 §4 + 穴埋め例 F-MVP-06 / F-MVP-07

### F-MVP-06 段落番号

| Task | 状態 | 備考 |
|---|---|---|
| `ParagraphNumberCore.Generate(levels)` | `[x]` | xUnit 9 ケース緑、深い階層 / 戻り / 0 始まりエッジ含む |
| `ParagraphNumberCore.StripExistingNumber` / `FormatRow` 追加 | `[x]` | **Day 6 で追加** (idempotent 化のため)。Theory 15 + Fact 5 = 20 件緑 |
| `ParagraphNumberCommand`（Excel 適用部） | `[x]` | **Day 6 完成**: Q-013 解決方針 = `Range.IndentLevel + 1` ベース、Core 経由で番号生成 → FormatRow で結合 |
| 階層レベル 1〜5 のリボン選択 | `[~]` | **Q-011 と統合 Phase 1 へ deferred**（インデントベースなのでドロップダウン不要） |
| 目次自動作成（別ボタン） | `[ ]` | Phase 1 で別 Command として実装（機能比較表 F1-04） |
| 章番号の追従（後挿入で再採番） | `[~]` | 手動再実行 + idempotent FormatRow で実用上は対応済 |
| Excel 実機検証 | `[ ]` | **未実施** — Session 8 統合テストへ繰越 |

### F-MVP-07 ライセンス認証（既に実装済 → 設計レビューのみ）

| Task | 状態 | 備考 |
|---|---|---|
| `LicenseService.GetTier()` 実装 | `[x]` | Phase 0 は Free 固定 |
| `[ProFeature]` 属性定義 | `[x]` | `MinimumTier` + `Reason` プロパティ |
| `ShowInfo()` ダイアログ | `[x]` | Phase 0 用簡易表示 |
| xUnit テスト | `[x]` | 3 ケース緑 |
| ライセンスファイル読込（`%AppData%`、AES-256-GCM） | `[ ]` | Phase 3 で実装、Phase 0 では基盤のみ |
| HWID 紐付け / オンライン認証 | `[ ]` | Phase 3 で実装 |
| Phase 1 Roslyn Analyzer 統合ポイント整理 | `[ ]` | 設計メモを `docs/questions.md` に追記する |

**DoD**: 段落番号 Excel 適用が動作。ライセンス基盤の Phase 1 拡張ポイントが明文化されている。

---

## Session 8: 統合テスト + 撤退判定（Day 24）

**判定基準**: MVP 進行ガイド §6 + 要件定義書 §14
**実績**: ユーザー判定で完了 (2026-05-14)、Phase 1 へ続行

| Task | 状態 | 備考 |
|---|---|---|
| 7 機能を 1 ブックで通し動作確認（50〜100 シート規模） | `[x]` | docs/10_session8-smoke-checklist.md ベースに実施 |
| 累計時間集計（80h 超過チェック） | `[x]` | 13.5h / 80h (16.875%)、51.5h 前倒し |
| 完成機能数の確定（Code 完了 / 実機動作の二段階） | `[x]` | Code 7/7、L1 テスト 105 件全緑 |
| 撤退判定マトリクス適用 | `[x]` | **大成功 (6〜7 機能動く)** 判定 |
| 要件定義書 §14.2 撤退基準と照合 | `[x]` | 80h 範囲内・MVP 動作・撤退基準クリア |
| 主観評価（Excel-DNA の手応え / 副業時間捻出 / Phase 1 進行可否） | `[x]` | 技術手応え強い / 続けたい / Phase 1 続行決定 |
| 判定結果を `docs/06_progress.md` に Phase 0 総括として追記 | `[~]` | Day 7 ログでプリ判定済、最終総括はユーザー側で別追記 |

**DoD**: Phase 0 続行可否の判定が客観基準で確定し、ドキュメント化されている。
**判定結果**: ✅ **続行 (Phase 1 へ)** — Phase 1 Sprint S01-S11 ロードマップ確定済 (本文書下部参照)

---

## サマリ（2026-05-08 Day 6 / Session 7 [F-MVP-06] 完成時点）

| Session | 状態 | 完了率（タスク数ベース） |
|---|---|---|
| Pre / Step 1-2 | `[x]` | 100% |
| Session 1 | `[x]` | 7/7 |
| Session 2 | `[x]` | 5/5（実機確認は Session 8 へ繰越） |
| Session 3 | `[~]` | 5/7（実機検証 + 進捗ログ独立記載残） |
| Session 4 | `[x]` | 9/9（Code 完）+ 実機検証 1 件 Session 8 へ繰越 |
| Session 5 | `[x]` | 8/8（Code 完）+ 実機検証 1 件 Session 8 へ繰越 |
| Session 6 | `[x]` | 8/8（Code 完）+ 実機検証 1 件 Session 8 へ繰越 |
| **Session 7** | **`[x]` (F-MVP-06)** | **F-MVP-06: 7/7 + F-MVP-07: 4/4** = 11/13。Phase 1 拡張ポイント整理だけ残 |
| **Session 8** | **`[x]`** | **6/7（最終総括の独立追記のみ Phase 1 着手後に併記）**。判定: **続行 (大成功)** |

**累計時間**: 13.5h / 80h（16.875%）
**完成 Code（実機検証含む）**: **7 機能 (F-MVP-01〜07 全て)**
**Phase 0 判定**: ✅ **続行** — Phase 1 (β プレビュー、11 Sprint) へ移行

## 次に着手すべき Session

**Phase 1 Sprint S01** (F1-02 名前コピー、6h、Issue #2) を `feature/phase1-S01-name-copy` ブランチで実装開始。以降は本文書下部の Sprint テーブル順に進める。

## 進捗更新ルール

- 1 Task 完了ごとに該当行を `[x]` / `[~]` に更新
- Session 終了時に `docs/06_progress.md` へサマリ追記
- 撤退判定は Session 8 のみ、それまでは「ペース判定」として `docs/08_mvp-tasks.md` のサマリで記録
- Q-XXX が解決したら `docs/questions.md` の「解決済み」セクションへ移動

---

## Phase 1 — Sprint 進行 (β プレビュー、11 Sprint)

> Plan: `C:\Users\wangjw\.claude\plans\jaunty-prancing-pumpkin.md`
> 進行プラン: `docs/feature/relaxtools-今後進行プラン-v2.2.md` §3

### Sprint / Issue / ブランチ紐付け

| Sprint | 機能 ID | 機能名 | 工数 | 原典忠実度 | Issue | ブランチ予定名 | 状態 |
|---|---|---|---|---|---|---|---|
| S01 | F1-02 | 名前コピー | 6h | スコープ | [#2](https://github.com/jasonw-lab/RelaxTools2026/issues/2) | `feature/phase1-S01-name-copy` | `[ ]` |
| S02 | F1-07 | 行操作 | 12h | スコープ | [#3](https://github.com/jasonw-lab/RelaxTools2026/issues/3) | `feature/phase1-S02-row-ops` | `[ ]` |
| S03 | F1-01 | 結合セル安全コピペ | 16h | **振る舞い忠実** | [#4](https://github.com/jasonw-lab/RelaxTools2026/issues/4) | `feature/phase1-S03-merged-copy` | `[ ]` |
| S04 | F1-09 | CSV ペースト | 8h | スコープ | [#5](https://github.com/jasonw-lab/RelaxTools2026/issues/5) | `feature/phase1-S04-csv-paste` | `[ ]` |
| S05 | F1-08 | CSV 読込 | 16h | スコープ | [#6](https://github.com/jasonw-lab/RelaxTools2026/issues/6) | `feature/phase1-S05-csv-load` | `[ ]` |
| S06 | F1-06 | ファイル一覧 | 12h | スコープ | [#7](https://github.com/jasonw-lab/RelaxTools2026/issues/7) | `feature/phase1-S06-file-list` | `[ ]` |
| S07 | F1-10 | Markdown 変換 | 12h | スコープ | [#8](https://github.com/jasonw-lab/RelaxTools2026/issues/8) | `feature/phase1-S07-markdown` | `[ ]` |
| S08 | F1-05 | ブック分割マージ | 20h | スコープ | [#9](https://github.com/jasonw-lab/RelaxTools2026/issues/9) | `feature/phase1-S08-book-split-merge` | `[ ]` |
| S09 | F1-03 | 拡張検索 | 32h | **振る舞い忠実** | [#10](https://github.com/jasonw-lab/RelaxTools2026/issues/10) | `feature/phase1-S09-grep` | `[ ]` |
| S10 | F1-04 | シート比較 MVP | 24h | **振る舞い忠実** ★ | [#11](https://github.com/jasonw-lab/RelaxTools2026/issues/11) | `feature/phase1-S10-sheet-diff` | `[ ]` |
| S11 | F1-04 | 品質磨き | 8〜12h | **振る舞い忠実** ★ | [#12](https://github.com/jasonw-lab/RelaxTools2026/issues/12) | `feature/phase1-S11-sheet-diff-polish` | `[ ]` |

**合計**: 166〜170h

### Sprint 内 autonomous フロー

1. feature ブランチ作成 (develop 起点)
2. 仕様確認 (要件定義 v2.3 / 機能比較表 / 振る舞い忠実なら元 VBA 読込)
3. Features/{Name}/{Name}Command.cs + Core.cs 実装
4. Ribbon.xml + MyRibbon.cs 紐付け
5. xUnit テスト追加
6. `dotnet build` 警告 0 + `dotnet test` 全緑
7. 最小 E2E (golden + edge 1〜2、全網羅不要)
8. commit + push
9. `gh pr create --draft` で Draft PR、本文に手動スモークチェックリスト
10. ユーザーへ PR URL 通知 → 人間レビュー + .xll 手動スモーク → merge

### 振る舞い忠実 Sprint (S03 / S09 / S10 / S11)

実装前に CLAUDE.md「オリジナル参照ルール」表を再確認、元 VBA を **読む**（コピー禁止）、エッジケースを Issue Acceptance Criteria に転記、テストケースを元 VBA の挙動と一致させる。
