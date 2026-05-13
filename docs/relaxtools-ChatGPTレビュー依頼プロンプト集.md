# ChatGPT コードレビュー依頼プロンプト集

| 項目 | 内容 |
|---|---|
| 文書名 | ChatGPT 向けコードレビュー依頼プロンプト集 |
| 文書バージョン | 1.1 |
| 作成日 | 2026-05-07 |
| 改訂日 | 2026-05-08 |
| 用途 | Phase 0〜4 の各段階で ChatGPT (Codex/GPT-5/o3 等) にコードレビューを依頼 |

### 改訂履歴

| Ver | 日付 | 変更内容 |
|---|---|---|
| 1.0 | 2026-05-07 | 初版 |
| 1.1 | 2026-05-08 | 本プロジェクト（RelaxTools2026 / Phase 0 Session 4 完了時点）の実態に突き合わせて更新。テストスタック実態反映 (xUnit のみ、Moq/FluentAssertions 未導入)、ディレクトリ構成実態反映、F-MVP-02/03 仕様値・進捗を最新化、CLAUDE.md と `docs/` 一次資料への参照を §0 に追加、コミットメッセージ実例を Conventional Commit スコープ付きに、頻度表を Session 単位に調整。 |

---

## 目次

0. [本プロジェクトと一次資料](#0-本プロジェクトと一次資料)
1. [運用フロー](#1-運用フロー)
2. [ファイル命名規則](#2-ファイル命名規則)
3. [プロンプトテンプレート集](#3-プロンプトテンプレート集)
   - 3.1 [基本プロンプト（汎用）](#31-基本プロンプト汎用)
   - 3.2 [機能実装レビュー](#32-機能実装レビュー)
   - 3.3 [セキュリティレビュー](#33-セキュリティレビュー)
   - 3.4 [パフォーマンスレビュー](#34-パフォーマンスレビュー)
   - 3.5 [アーキテクチャレビュー](#35-アーキテクチャレビュー)
   - 3.6 [テストコードレビュー](#36-テストコードレビュー)
   - 3.7 [ADR 妥当性レビュー](#37-adr-妥当性レビュー)
4. [出力形式の指定](#4-出力形式の指定)
5. [Claude vs ChatGPT 役割分担](#5-claude-vs-chatgpt-役割分担)

---

## 0. 本プロジェクトと一次資料

ChatGPT にレビュー依頼するときは、以下のうち関連する一次資料を抜粋して併送する。

### 0.1 リポジトリ概要

| 項目 | 値 |
|---|---|
| リポジトリ | `RelaxTools2026` |
| 既定ブランチ | `develop` |
| 言語 / ターゲット | C# / `net8.0-windows`（最終形は `net8.0-windows` + `net462` マルチターゲット、Phase 1 後半） |
| アドイン形式 | Excel-DNA `.xll`（ADR-001） |
| テスト | xUnit 2.9.2 + coverlet.collector のみ（**Moq / FluentAssertions は未導入**、Phase 1 で要否判定） |
| 現フェーズ | Phase 0 撤退判定 MVP（80h で 7 機能） |
| 進捗（2026-05-08 Session 4 終了時点） | 累計 9h / 80h、Core 完成 3 / 7、56 テスト緑 |

### 0.2 一次資料リンク（リポジトリ内）

| 種別 | パス | 用途 |
|---|---|---|
| 運用ルール | `CLAUDE.md` | 技術スタック確定 ADR、禁止事項（develop 直 commit / `git reset --hard` 禁止 / オリジナル流用禁止 等）、Command + Core 分離規約、コーディング規約、撤退判定基準 |
| ADR | `docs/feature/relaxtools-技術アーキテクチャ.md` | ADR-001〜009 |
| 機能要件 | `docs/feature/relaxtools-要件定義.md` | F-MVP-01〜07 ＋ Phase 1〜4 機能要件 |
| 機能仕様 | `docs/feature/RelaxTools_VSTO_機能比較表.md` | 個別機能 ID 別仕様 |
| 実装プロセス | `docs/feature/relaxtools-MVP進行ガイド.md` | Phase 0 80h 進行 + 撤退判定 §6 |
| テスト戦略 | `docs/feature/relaxtools-テスト戦略.md` | L1/L2/L3 区分、Phase 0 は L1 + 手動 L2 |
| 市場・競合 | `docs/feature/relaxtools-市場調査レポート.md` | 競合プロダクト・差別化軸 |
| 入力プロンプト集 | `docs/feature/relaxtools-ClaudeCode_プロンプト集.md` | Claude Code 側で実装に使うプロンプト（本書はその対のレビュー側） |
| ロードマップ | `docs/07_mvp-roadmap.md` | 7 機能の実装順 + 工数 + DoD |
| Day 単位 | `docs/08_mvp-tasks.md` | W1〜W4 の Day カレンダー |
| Session 単位 | `docs/09_session-tasks.md` | Session 1〜8 の進行フロー |
| 進捗ログ | `docs/06_progress.md` | 日次サマリ（累計時間 / 完成機能 / 詰まった点） |
| 質問ログ | `docs/questions.md` | 仮置き判断 Q-001〜Q-T05、解決済 Q-003 |

### 0.3 オリジナル RelaxTools 参照ルール（重要）

CLAUDE.md §「オリジナル RelaxTools の参照ルール」より。**ChatGPT に背景説明する際にも明記すること**:

- ✅ 機能の振る舞い・UX を参考、機能 ID（A-07, F-01 等）を引用、元 VBA Module 名・Sub 名の言及
- 🟡 元 VBA の構造・アルゴリズムを参考にする（クリーンルーム手法で完全独自実装）
- ❌ 元 VBA コードの直接移植 / UI ラベル・エラーメッセージ流用 / アイコン画像流用 / VBA コメント流用

ChatGPT が「VBA とそっくりに書け」「オリジナルの文字列をそのまま使え」等の提案を返したら、それは要件定義 §9.3 違反（著作権リスク）として却下する。

### 0.4 ChatGPT に必ず渡すコンテキスト（テンプレ）

レビュー依頼の冒頭で以下 6 点を 1 行ずつ伝えると質が上がる:

1. **プロジェクト**: 個人副業、Excel-DNA + C# / .NET 8、商用 Excel アドイン、24 ヶ月 4 フェーズ
2. **現フェーズ**: Phase 0（80h MVP / 撤退判定段階、2026-05-08 時点 9h 消化）
3. **対象**: F-MVP-XX / 該当ファイル / 該当コミットハッシュ
4. **テストスタック**: xUnit のみ（Moq / FluentAssertions 未導入、提案する場合は導入コストも併記）
5. **ADR 確定事項**: VSTO 不採用 / Office.js は Phase 4 / Free・Pro 単一バイナリ機能フラグ方式 / WPF タスクペイン Phase 1 以降
6. **オリジナル流用禁止**: VBA コード・UI 文言・アイコンの直接流用は NG（§0.3）

---

## 1. 運用フロー

### 1.1 全体ワークフロー

```
[1] Claude Code で実装
       ↓
[2] git commit
       ↓
[3] このファイルからプロンプトをコピー
       ↓
[4] ChatGPT (Web or API) に貼り付け、コードを添付
       ↓
[5] レビュー結果を受領
       ↓
[6] .review/MMDD_HHMM-codex.md として保存
       ↓
[7] 重要指摘を Claude Code に共有して修正
       ↓
[8] git commit「fix: review feedback from MMDD_HHMM」
```

### 1.2 レビュー頻度の目安

本プロジェクトの Phase 0 は Session 単位（Session 1〜8、`docs/09_session-tasks.md`）で進行。Week 単位の元案より粒度を細かくし、F-MVP 機能 1 つを 1 Session で扱う。

| Phase | 頻度 | 対象 | 現状（2026-05-08 時点） |
|---|---|---|---|
| Phase 0 | Session 終了時 1 回（≦8 回 / 80h） | MVP 7 機能と Hello World | 0 件 / 4 Session 完了（Session 4 まで進行、レビュー未実施） |
| Phase 1 | 機能実装ごと（6〜8 回） | F1-XX 機能群 | — |
| Phase 2 | 週 1 回 | 累積コードベース | — |
| Phase 3 | リリース前 + 月 2 回 | 有料機能の品質保証 | — |
| Phase 4 | リリース前 + 月 1 回 | エンタープライズ品質 | — |

> Phase 0 ではコスト節約優先で「Session ごと必須」ではなく「区切りごと」運用。F-MVP-04（Session 5）/ F-MVP-06（Session 7）/ 統合テスト（Session 8）の 3 タイミングで最低 1 回ずつ ChatGPT レビューを入れる想定。

### 1.3 二重レビューの効果

Claude（実装担当）と ChatGPT（レビュー担当）の二重チェックで:
- ✅ 単一 AI のバイアス（生成パターン）を発見
- ✅ 設計判断の妥当性を別視点から検証
- ✅ セキュリティ・パフォーマンスの見落としを補完
- ✅ ADR の前提が変わっていないかを四半期で確認

---

## 2. ファイル命名規則

### 2.1 基本パターン

```
.review/<MMDD>_<HHMM>-<reviewer>.md
```

| 要素 | 例 | 説明 |
|---|---|---|
| MMDD | 0508 | 月日 4 桁 |
| HHMM | 1300 | 時分 4 桁（24h 表記） |
| reviewer | codex | レビュアー識別子 |

### 2.2 reviewer 識別子の例

| 識別子 | 意味 |
|---|---|
| codex | ChatGPT (Codex 系、GPT-5、o3 等) |
| claude | Claude.ai での自己レビュー |
| gemini | Google Gemini |
| copilot | GitHub Copilot Chat |
| human | 人間（友人・メンター等） |

### 2.3 拡張パターン（特定テーマ）

```
.review/<MMDD>_<HHMM>-<reviewer>-<topic>.md
```

| 例 | 用途 |
|---|---|
| `.review/0508_1300-codex-security.md` | セキュリティ専門レビュー |
| `.review/0510_2000-codex-perf.md` | パフォーマンスレビュー |
| `.review/0515_0900-codex-adr.md` | ADR 妥当性レビュー |
| `.review/0601_1200-codex-release.md` | リリース前最終レビュー |

### 2.4 ディレクトリ構成

```
RelaxTools2026/
├── CLAUDE.md                         # プロジェクト規約（レビュー時の前提資料）
├── README.md
├── RelaxTools.sln
├── .claude/agents/                   # プロジェクト固有のサブエージェント定義
├── .review/                          # レビュー履歴（gitignore せず追跡 / 2026-05-08 時点未作成）
│   ├── README.md                     # レビュー一覧（手動更新 or 自動生成）
│   ├── 0508_1300-codex.md            # 最初のレビュー
│   ├── 0510_2000-codex-perf.md       # パフォーマンスレビュー
│   ├── 0515_0900-codex-adr.md        # ADR レビュー
│   └── ...
├── src/
│   └── RelaxToolsNext/               # 単一プロジェクト（Phase 1 で 7 プロジェクト構成へ）
│       ├── Features/{A1Save, CharConvert, CrossCursor, Hanko, ParagraphNumber}/
│       ├── License/
│       ├── UI/
│       ├── RibbonResources/
│       └── RelaxToolsNext.csproj
├── tests/
│   └── RelaxToolsNext.Tests/         # xUnit のみ（Moq/FluentAssertions 未導入）
└── docs/
    ├── 06_progress.md
    ├── 07_mvp-roadmap.md
    ├── 08_mvp-tasks.md
    ├── 09_session-tasks.md
    ├── questions.md
    ├── relaxtools-ChatGPTレビュー依頼プロンプト集.md (本書)
    └── feature/                      # 戦略 6 文書（ADR / 要件 / 機能比較 / 進行ガイド / テスト戦略 / 市場調査）
```

**`.review/` の作成タイミング**: 初回 ChatGPT レビュー実施時に同フォルダを作成し、`README.md` をテンプレ通りに置く（gitignore へは追加しない）。

### 2.5 .review/README.md のテンプレート

```markdown
# レビュー履歴

| 日時 | ファイル | レビュアー | 対象 | 重要度 | 対応状況 |
|---|---|---|---|---|---|
| 2026-05-08 13:00 | 0508_1300-codex.md | ChatGPT | F-MVP-02 全シートA1保存 | 中 | 対応済 |
| 2026-05-10 20:00 | 0510_2000-codex-perf.md | ChatGPT | A1Save パフォーマンス | 高 | 対応中 |

## 重要度の定義

- **高**: ブロッカー、即時対応必要
- **中**: 重要、次の開発サイクルで対応
- **低**: 改善提案、余裕があれば対応
```

---

## 3. プロンプトテンプレート集

### 3.1 基本プロンプト（汎用）

最も汎用的な、どんなコード/文書にも使える基本テンプレート。

```text
あなたはシニアソフトウェアエンジニアとして、私のコードをレビューしてください。

## プロジェクト背景

私は副業として、日本の Excel アドイン「RelaxTools-Addin」（VBA、無料、更新停滞中）の
後継となる商用ツールを Excel-DNA + C# / .NET 8 で開発しています。
個人開発、80 時間 MVP から 24 ヶ月の Phase 4 まで段階的に進める計画です。

## レビュー対象

【ファイル名 / 機能名 / 範囲をここに記述】

【コードまたは内容をここに貼付】

## レビュー観点

1. 設計の妥当性（責務分離、命名、抽象化レベル）
2. C# / .NET 8 のベストプラクティス
3. Excel-DNA / COM 操作の落とし穴
4. エラーハンドリング・例外処理
5. パフォーマンス（特に大量シート・大量行処理）
6. セキュリティ（License 認証、入力検証）
7. テスト容易性
8. 可読性・保守性
9. 副業個人開発として過剰な複雑度になっていないか

## 制約・前提

- 開発者は C# 中級、Excel-DNA は初心者
- VSTO ではなく Excel-DNA 採用済（ADR-001 で確定）、`net8.0-windows` 単一ターゲット（ADR-002、`net462` 追加は Phase 1 後半 / Q-002）
- テストは **xUnit のみ**（Phase 0、Moq / FluentAssertions は未導入）。モック・流暢アサーション提案は導入コスト併記必須
- Command（Excel COM 層、テスト対象外）と Core（純粋ロジック、xUnit 対象）の 2 ファイル分離規約（CLAUDE.md「機能スケルトン規約」）
- Phase 0 段階では「動く」を優先、完璧主義は避ける（80h 撤退判定、4 機能未満で撤退）
- オリジナル RelaxTools VBA のコード・UI 文言・アイコン直接流用は禁止（要件定義 §9.3 / 著作権リスク、§0.3 参照）
- `develop` / `main` 直 commit 禁止、`git reset --hard` / `git clean -fd` / `--no-verify` 禁止（CLAUDE.md「禁止事項」）

## 出力形式

以下の Markdown 構造で出力してください。
ファイル名は `.review/MMDD_HHMM-codex.md` で保存します（例: 0508_1300-codex.md）。

```markdown
# Code Review: 【対象】

| 項目 | 内容 |
|---|---|
| レビュー日時 | YYYY-MM-DD HH:MM |
| レビュアー | ChatGPT (モデル名) |
| 対象 | 【ファイル/機能名】 |
| 総合評価 | ★★★★☆ (5段階) |

## サマリー

【3〜5 行で全体評価】

## 重要な指摘（即対応推奨）

### 🔴 [HIGH] 指摘タイトル

**問題**: 
**影響**: 
**修正案**: 
```csharp
// before
// after
```

## 中程度の指摘（次サイクルで対応）

### 🟡 [MEDIUM] 指摘タイトル

【同上の構造】

## 軽微な指摘（任意対応）

### 🟢 [LOW] 指摘タイトル

【同上の構造】

## 良かった点

- 
- 

## 学習ポイント

【このコードから学べる C# / Excel-DNA のベストプラクティス】

## 次回レビューで重点確認したい点

- 
- 
```

最初に対象コードを読み、不明点があれば質問してから本格レビューに入ってください。
```

### 3.2 機能実装レビュー

特定機能の実装が要件定義通りかをチェックする時用。

```text
あなたはシニアソフトウェアエンジニアです。Excel-DNA + C# / .NET 8 で実装した機能を
レビューしてください。

## 機能仕様

【`docs/feature/relaxtools-要件定義.md` または `docs/07_mvp-roadmap.md` から該当 DoD を抜粋して貼付】
例 (F-MVP-02):
- アクティブブックの全シートをループ
- 各シートでセル A1 を選択
- ズーム 100%、表示モード「標準」に統一
- 最初のシートをアクティブにする
- ブックを上書き保存
- 保護シートはスキップ
- **50 シートで 1 秒以内**（要件定義 §7.1 / `07_mvp-roadmap.md` F-MVP-02 DoD）

例 (F-MVP-03、Session 4 完了時点):
- `CharConvertCore` に 6 メソッド: `ToHalfWidthAscii` / `ToFullWidthAscii` / `ToUpper` / `ToLower` / `ToHiragana` / `ToKatakana`
- ひらがな↔カタカナは Unicode 範囲 U+3041〜U+3096 ↔ U+30A1〜U+30F6 を 0x60 シフト（自前実装、`Microsoft.VisualBasic.Strings.StrConv` 不採用、Q-003 解決）
- `CharConvertCommand.Execute(mode)` で選択範囲ループ、**数式セル (`cell.HasFormula`) はスキップ**
- xUnit テスト 56 件（CharConvert 関連 30 件超）
- 残課題（Phase 1 へ deferring）: Q-010 アンドゥ未実装 / Q-011 リボンドロップダウン化 / Q-012 半角カナ U+FF66〜U+FF9D 対象外

## 実装コード

【ファイル名と全コードを貼付。Command + Core の 2 ファイル分離規約に注意（Core のみ xUnit 対象）】

## レビュー観点（特に重視）

1. **仕様準拠**: DoD 項目をすべて満たしているか
2. **Command / Core 分離**: Excel COM 依存が Core に漏れていないか（CLAUDE.md「機能スケルトン規約」）
3. **エラーハンドリング**: 想定外シート・破損ブック・保護シート等の処理
4. **パフォーマンス**: ScreenUpdating / EnableEvents / Calculation 抑制、大量シート最適化
5. **副作用**: 元の Excel 状態（ScreenUpdating, EnableEvents, Calculation, ActiveSheet 等）が try/finally で保証復元されるか
6. **VBA 流儀の名残**: 1-based ループ・`On Error Resume Next` 相当・`Variant` 多用など、C# らしくない書き方がないか
7. **オリジナル流用**: VBA コード・UI 文言・アイコンが直接持ち込まれていないか（§0.3 / 要件定義 §9.3）
8. **テスト容易性**: 現状 xUnit のみ。Phase 0 の範囲で十分か、Phase 1 で Moq 導入に値するか

## 出力

`.review/MMDD_HHMM-codex.md` に保存可能な Markdown 形式で。
仕様準拠チェックリストを必ず含めてください:

```markdown
## 仕様準拠チェックリスト

| # | 要件 | 実装 | 備考 |
|---|---|---|---|
| 1 | アクティブブックの全シートをループ | ✅ / ⚠️ / ❌ | |
| 2 | 各シートで A1 選択 | | |
| ... | | | |
```
```

### 3.3 セキュリティレビュー

License 認証や個人情報を扱う部分の安全性確認。

```text
あなたはアプリケーションセキュリティの専門家です。
個人開発の商用 Excel アドインのセキュリティをレビューしてください。

## プロジェクト背景

- Excel-DNA + C# / .NET 8 で実装
- ライセンス認証（HWID + ハッシュ署名）
- クラウド API 通信（Azure App Service、Phase 3〜）
- 法人顧客向けの商用製品

## 脅威モデル

想定される攻撃者:
1. 悪意あるエンドユーザー（ライセンス回避を試みる）
2. 競合他社（リバースエンジニアリングで機能盗用）
3. ネットワーク中間者（API 通信盗聴・改ざん）
4. 内部者（ソースコード漏洩想定）

## レビュー対象コード

【コードを貼付】

## チェック項目

### 認証・ライセンス
- [ ] ライセンス検証バイパスの可能性
- [ ] HWID 偽装への耐性
- [ ] 期限切れチェックの厳密性
- [ ] 設定ファイル改ざん検知

### 通信
- [ ] HTTPS 必須化
- [ ] 証明書検証スキップが無いか
- [ ] API キー・トークンの埋込み
- [ ] エラーメッセージから情報漏洩していないか

### 入力検証
- [ ] ファイルパス検証（パストラバーサル）
- [ ] ユーザー入力の正規化
- [ ] 数式インジェクション（CSV）

### 機密情報
- [ ] パスワード・キーのハードコード
- [ ] ログ出力に機密情報が混入していないか
- [ ] メモリダンプ時の漏洩リスク

### コード保護
- [ ] 難読化前提の設計か
- [ ] 重要ロジックのクライアント側依存
- [ ] サーバー側で再検証する設計か

## 出力

`.review/MMDD_HHMM-codex-security.md` 形式で。
脅威ごとに対策の充足度を ★★★★★ で評価してください。

特に「割られても業務で使えない構造」になっているかを重点的に評価してください。
```

### 3.4 パフォーマンスレビュー

大量データ処理・Excel COM の最適化チェック。

```text
あなたは .NET / Excel COM のパフォーマンスチューニング専門家です。

## ターゲット性能

| シナリオ | 目標 |
|---|---|
| 100 シート × 1,000 行のブック処理 | 1 秒以内 |
| 1 万ファイルの Grep | 30 秒以内 |
| 10 万行のデータクレンジング | 5 秒以内 |
| アドイン起動時間 | 1 秒以内 |
| メモリ使用量 | 100MB 以内（通常時） |

## 環境前提

- Windows 11、Excel 365、メモリ 16GB の標準的なオフィス PC
- 法人 PC では Excel が他のアドインと同居するため、起動オーバーヘッドに敏感

## レビュー対象コード

【コードを貼付】

## チェック項目

### Excel COM 操作
- [ ] Range のセル単位ループが無いか（配列一括取得が原則）
- [ ] ScreenUpdating, EnableEvents, Calculation の抑制
- [ ] COM オブジェクトの解放漏れ（Marshal.ReleaseComObject）
- [ ] 不要な Reflection 経由アクセス

### .NET 最適化
- [ ] LINQ の遅延評価/即時評価の適切な選択
- [ ] string vs StringBuilder
- [ ] Span<T>, Memory<T> 活用余地
- [ ] async/await の正しい使用（同期 COM への awaiting 注意）
- [ ] アロケーション削減（特にホットパス）

### ファイル I/O
- [ ] ストリーミング読込 vs 全読込
- [ ] 並列処理可能性（Parallel.ForEach 等）
- [ ] OpenXML / ClosedXML の使い分け

### Excel-DNA 固有
- [ ] AutoOpen 内の重い処理
- [ ] xlReturn 系オーバーヘッド

## 出力

`.review/MMDD_HHMM-codex-perf.md` 形式で。
各指摘に「概算改善効果」を付けてください（例: 「3 秒 → 0.5 秒見込み」）。

ベンチマーク用のテストコード例があれば追加してください。
```

### 3.5 アーキテクチャレビュー

ADR の妥当性、プロジェクト構成の健全性チェック。

```text
あなたはソフトウェアアーキテクトです。個人開発の商用 Excel アドインの
全体アーキテクチャをレビューしてください。

## 背景

副業個人開発、Phase 0〜4 で 24 ヶ月計画。
Free 版（Phase 1〜2）と Pro 版（Phase 3〜）を同一コードベースで提供。

## ADR（既存決定）

【docs/03_adr.md の内容を貼付、または重要 ADR の概要】

## 現状のプロジェクト構成

```
【tree コマンドの出力 or 構成図】
```

## 主要コード（抜粋）

【AddIn.cs、主要 Service クラス、Ribbon.xml 等を貼付】

## レビュー観点

1. **責務分離**: 機能・UI・ライセンス・クラウドの境界が明確か
2. **依存関係**: 循環参照、不適切な依存方向
3. **拡張性**: Phase 1 → 4 で破綻しないか
4. **テスト容易性**: モック注入が困難な箇所
5. **ADR 整合性**: 実装が ADR 通りになっているか
6. **オーバーエンジニアリング**: Phase 0 段階で過剰な抽象化が無いか
7. **ADR 不足**: 暗黙の前提で決定すべきだった事項

## 出力

`.review/MMDD_HHMM-codex-arch.md` 形式で。
構成図（Mermaid 等）の改善案も提示してください。

ADR 追加が必要と感じた事項は「ADR-XXX 提案」として記述してください。
```

### 3.6 テストコードレビュー

テストの網羅性・品質チェック。

```text
あなたは TDD/BDD と xUnit の専門家です。私のテストコードをレビューしてください。

## テスト対象機能

【機能仕様を貼付】

## プロダクションコード

【テスト対象コードを貼付】

## テストコード

【テストコードを貼付】

## レビュー観点

1. **網羅性**: 正常系・異常系・境界値・エラーパスがカバーされているか
2. **AAA パターン**: Arrange / Act / Assert の構造
3. **命名**: テスト名が「what / when / expect」を表現しているか
4. **アサーション**: FluentAssertions の活用、メッセージの明確性
5. **テストデータ**: ハードコード vs Builder パターン
6. **モック**: Moq の使用が適切か（過剰モック・スタブ漏れ）
7. **独立性**: テスト間の依存が無いか
8. **速度**: 不必要に遅いテストが無いか
9. **保守性**: 仕様変更時に修正範囲が局所化されるか

## 出力

`.review/MMDD_HHMM-codex-test.md` 形式で。

以下のチェックリストを必ず含めてください:

```markdown
## テストカバレッジ評価

| 観点 | 状況 | 不足 |
|---|---|---|
| 正常系 | ✅ / ⚠️ / ❌ | |
| 異常系 | | |
| 境界値 | | |
| エラーハンドリング | | |
| パフォーマンス境界 | | |
```

不足しているテストケースは具体的に提示してください。
```

### 3.7 ADR 妥当性レビュー

ADR の継続的な妥当性確認（四半期ごと推奨）。

```text
あなたはソフトウェアアーキテクトとして、過去に決定した ADR の
現時点での妥当性をレビューしてください。

## レビュー対象 ADR

【ADR の本文を貼付、または ADR-001〜014 等を指定】

## 現在の状況

- 経過期間: 【ADR 決定から N ヶ月】
- 現在の Phase: 【Phase X】
- 主要な変化:
  - 【Microsoft の戦略変更があれば】
  - 【新しい技術の登場】
  - 【プロジェクト方針の変化】

## レビュー観点

1. **前提の有効性**: ADR 当時の前提が今も成立しているか
2. **代替案の再評価**: 当時不採用とした選択肢が今なら有力でないか
3. **判断基準の整合**: 当時の判断軸が今も妥当か
4. **新規リスク**: ADR 後に顕在化したリスク
5. **Superseded 候補**: 廃止すべき ADR
6. **追加 ADR 提案**: 今ある暗黙の前提のうち、ADR 化すべきもの

## 出力

`.review/MMDD_HHMM-codex-adr.md` 形式で。

各 ADR について以下のように評価:

```markdown
## ADR-XXX: 【タイトル】

| 項目 | 評価 |
|---|---|
| 現在の妥当性 | ✅ 維持 / ⚠️ 要見直し / ❌ Superseded 推奨 |
| 当時の前提の有効性 | |
| 代替案の優位性 | |

### 推奨アクション

- 

### 新規提案: ADR-XXX 【タイトル】

【新しい ADR の概要】
```

特に Microsoft の Office 拡張戦略（VSTO / Office.js / Copilot / Agent 365）の
2026-Q1〜Q2 動向を踏まえて評価してください。
```

---

## 4. 出力形式の指定

### 4.1 標準的な出力構造

ChatGPT に常にこの形式で返してもらうための雛形:

```markdown
# Code Review: 【レビュー対象】

| 項目 | 内容 |
|---|---|
| レビュー日時 | 2026-05-08 13:00 |
| レビュアー | ChatGPT GPT-5 / o3 / Codex |
| 対象 | 【ファイル名 / 機能 ID / コミットハッシュ】 |
| プロジェクトフェーズ | Phase 0〜4 |
| 総合評価 | ★★★★☆ (5段階) |
| 即対応必要数 | N 件 |

---

## サマリー

【3〜5 行の全体評価】

---

## 🔴 重要な指摘（即対応推奨）

### #H1: 【タイトル】

**問題**: 
**影響度**: 高 / 中 / 低
**根拠**: 
**修正案**:

```csharp
// Before
// 既存のコード

// After  
// 修正後のコード
```

**関連**: ADR-XXX, F-MVP-XX

---

## 🟡 中程度の指摘（次サイクルで対応）

### #M1: 【タイトル】

【上記と同形式】

---

## 🟢 軽微な指摘・改善提案

### #L1: 【タイトル】

【上記と同形式】

---

## ✅ 良かった点

- 
- 
- 

---

## 📚 学習ポイント

【このコードから学べる C# / Excel-DNA / .NET の知見】

---

## 🔄 次回レビューで重点確認

- 
- 

---

## 関連 ADR・要件

- ADR-XXX
- F-MVP-XX

---

*Reviewed by ChatGPT (model) | YYYY-MM-DD HH:MM*
```

### 4.2 指摘 ID の付け方

```
形式: <優先度><連番>
例:
- #H1, #H2, #H3 ... 高優先度（HIGH）
- #M1, #M2, #M3 ... 中優先度（MEDIUM）
- #L1, #L2, #L3 ... 低優先度（LOW）
```

これにより、後の追跡で「#H1 修正済み」のように管理可能。

### 4.3 git commit メッセージとの連携

本リポジトリは Conventional Commits + 機能 ID スコープ（実例: `feat(F-MVP-03): complete Session 4 — Hiragana/Katakana + formula skip` / `docs(phase0): add Day-level MVP task list`）。レビュー対応コミットも同形式に揃える:

```bash
# 単発対応
git commit -m "fix(F-MVP-02): address review #H1 from 0508_1300-codex.md"

# 複数まとめ対応
git commit -m "fix(F-MVP-03): address review #H1, #H2, #M1 from 0508_1300-codex.md"

# 部分対応（次回に持ち越し）
git commit -m "fix(F-MVP-04): partial fix for #H1 (0508_1300-codex.md); #H2 deferred to Phase 1"

# レビュー文書追加コミット（指摘なし、レビュー記録のみ）
git commit -m "docs(review): add 0508_1300-codex.md (Session 4 review, 0 HIGH / 2 MEDIUM)"
```

**禁止**: `develop` / `main` 直 commit、`--no-verify` / `--no-gpg-sign`、`git reset --hard`、`git clean -fd`（CLAUDE.md「禁止事項」）。レビュー対応も必ず feature ブランチで。

### 4.4 Issue 化テンプレート（GitHub Issues）

重要指摘は GitHub Issue 化:

```markdown
タイトル: [Review #H1] 【指摘タイトル】

レビュー出典: .review/0508_1300-codex.md
優先度: 🔴 HIGH
関連 ADR: ADR-XXX
関連機能: F-MVP-XX

## 指摘内容

【コピー&ペースト】

## 対応計画

- [ ] 修正案の検証
- [ ] 修正実装
- [ ] テスト追加
- [ ] レビュー再依頼
```

---

## 5. Claude vs ChatGPT 役割分担

### 5.1 推奨役割分担

本プロジェクトは Phase 0 では **Claude Code 単独運用**（Claude.ai は未使用）。ChatGPT は「外部レビュアー」として対の役割を担う想定。

| 役割 | 担当 | 理由 |
|---|---|---|
| 戦略判断・ADR 改定 | Claude Code（必要に応じ ChatGPT に相談） | 本プロジェクトでは戦略文書も Claude Code で更新中 |
| 実装（コード生成） | Claude Code | プロジェクト全体の文脈理解、ファイル操作、CLAUDE.md 自動参照 |
| コードレビュー | **ChatGPT**（本書のテンプレを使用） | 別 AI による視点、生成パターンの偏り発見 |
| ADR 妥当性確認 | **ChatGPT 四半期**（§3.7） | 別視点での再評価、独立性確保 |
| 緊急デバッグ | Claude Code | スピード重視、対話的修正 |
| パフォーマンスチューニング | ChatGPT 提案 → Claude Code 実装 | ベンチマーク発想、別アルゴリズム提案 |
| ドキュメント | Claude Code | `docs/` 配下の構造化文書を継続更新 |

> **Phase 1 以降の見直し**: Claude.ai を「長文ブレスト・市場戦略の壁打ち」用に追加検討する。Phase 0 は副業個人開発の予算優先で単一ツールに絞る。

### 5.2 ChatGPT の使い分け（モデル別）

| モデル | 用途 |
|---|---|
| GPT-5 / o3 | 複雑な設計判断、ADR レビュー、長文コード解析 |
| GPT-5 mini | 軽量レビュー、定型チェック |
| Codex | コード特化レビュー（特に C# 慣用句チェック） |

### 5.3 二重レビューフロー

```
[1] Claude Code で実装
        ↓
[2] Claude Code に self-review 依頼（簡易チェック）
        ↓
[3] ChatGPT にコードレビュー依頼（このプロンプト集を使用）
        ↓
[4] レビュー結果を .review/ に保存
        ↓
[5] 重要指摘を Claude Code にフィードバック
        ↓
[6] Claude Code が修正実装
        ↓
[7] 必要なら ChatGPT に再レビュー
```

---

## 付録 A: コピペ用 最初のレビュー依頼プロンプト（短縮版）

```text
私は副業で Excel アドイン RelaxTools の後継版を Excel-DNA + C# / .NET 8 で開発中です。
個人開発、Phase 0 (80h MVP) 段階。

以下のコードをレビューしてください:

【コード貼付】

【機能仕様】

レビュー観点:
1. 設計妥当性
2. C# / .NET 8 ベストプラクティス
3. Excel-DNA / COM の落とし穴
4. エラーハンドリング
5. パフォーマンス（100シート x 1000行 < 1秒）
6. テスト容易性
7. 副業個人開発として過剰でないか

出力は以下の Markdown で（.review/MMDD_HHMM-codex.md として保存します）:

# Code Review: [対象]

| 項目 | 内容 |
|---|---|
| レビュー日時 | YYYY-MM-DD HH:MM |
| 総合評価 | ★★★★☆ |

## サマリー
（3-5 行）

## 🔴 重要な指摘 #H1, #H2, ...
**問題**: 
**修正案**: 
```csharp
// before / after
```

## 🟡 中程度 #M1, ...
## 🟢 軽微 #L1, ...
## ✅ 良かった点
## 📚 学習ポイント

特に「割られても業務で使えない構造」「VBA 流儀の名残」「過剰な抽象化」を重点確認してください。
```

---

## 付録 B: ファイル名生成スクリプト

PowerShell:

```powershell
# 現在の日時から .review ファイル名を生成
$timestamp = Get-Date -Format "MMdd_HHmm"
$filename = ".review/${timestamp}-codex.md"
New-Item -ItemType File -Path $filename
notepad $filename
```

Bash:

```bash
# 現在の日時から .review ファイル名を生成
TIMESTAMP=$(date +"%m%d_%H%M")
FILENAME=".review/${TIMESTAMP}-codex.md"
touch "$FILENAME"
code "$FILENAME"  # VS Code で開く
```

---

## 付録 C: レビューサイクルの統計（Phase 別目標）

| Phase | レビュー回数目標 | 対応した指摘数目標 | カバレッジ | 現状（2026-05-08 時点） |
|---|---|---|---|---|
| Phase 0 | 3〜8 回（Session 単位、最低 3 回） | 全 HIGH 対応 | コア機能 (F-MVP-01〜07) | 0 件（Session 4 まで進行） |
| Phase 1 | 12 回 | HIGH + MEDIUM 80% | 全機能 | — |
| Phase 2 | 24 回 | HIGH 100% / MEDIUM 70% / LOW 30% | 全機能 | — |
| Phase 3 | 50 回 | リリース前 HIGH/MEDIUM 100% | 有料機能優先 | — |
| Phase 4 | 100 回 | 同上 + AI/E2E 検証 | 全製品 | — |

> Phase 0 の最低ライン（3 回）の想定タイミング:
> 1. Session 5 完了（F-MVP-04 十字カーソル、Excel 状態復元の正しさを集中確認）
> 2. Session 7 完了（F-MVP-05/06、Shape 操作と段落番号アルゴリズム）
> 3. Session 8 撤退判定前（全 7 機能の統合 + 撤退判定マトリクスの妥当性レビュー）

---

**[文書終わり]**
