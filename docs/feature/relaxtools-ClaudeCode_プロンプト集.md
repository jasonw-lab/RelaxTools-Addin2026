# Claude Code 用プロンプト集（Phase 0 MVP）

| 項目 | 内容 |
|---|---|
| 文書名 | Claude Code セッション用プロンプト集 |
| 対象 | Phase 0 MVP（80 時間） |
| 前提 | Claude Code CLI インストール済み、ログイン済み |

---

## 0. Claude Code 起動前の準備

### 0.1 ローカル環境の準備

```bash
# 1. Claude Code をまだインストールしていない場合
npm install -g @anthropic-ai/claude-code

# 2. ログイン（Claude Pro/Max サブスクのアカウントで）
claude login

# 3. 作業ディレクトリ作成
mkdir relaxtools-next
cd relaxtools-next

# 4. docs フォルダ作成して戦略文書をコピー
mkdir docs
# → Claude.ai からダウンロードした 5 つの md ファイルを docs/ にコピー
#   - relaxtools-市場調査レポート.md → docs/01_market-research.md
#   - RelaxTools_VSTO_機能比較表.md → docs/02_feature-comparison.md
#   - ADR_技術アーキテクチャ.md → docs/03_adr.md
#   - relaxtools-要件定義.md → docs/04_requirements.md
#   - relaxtools-MVP進行ガイド.md → docs/05_mvp-guide.md

# 5. Claude Code を起動
claude
```

### 0.2 ファイル名の統一を推奨

ダウンロードしたファイル名は日本語混じりですが、Claude Code から扱いやすくするため
英数字に統一することを推奨します（リネーム例は上記コメント参照）。

---

## 1. 最初のプロンプト（Session 1: Day 1-3 相当、約 4 時間）

以下をそのままコピーして Claude Code にペーストしてください。

```text
# RelaxTools VSTO版 プロジェクト Phase 0 Day 1 セットアップ

## プロジェクト概要
私は Excel アドイン「RelaxTools-Addin」（VBA、無料、更新停滞中）の後継ツールを
Excel-DNA + C# / .NET 8 で個人開発しようとしています。
副業として 80 時間で MVP を作り、続行可否を判定する Phase 0 の段階です。

## 戦略文書（先に読んでください）
./docs/ 以下に 5 つの戦略文書があります。順に読んで全体像を把握してください:

1. docs/01_market-research.md - 市場調査レポート
2. docs/02_feature-comparison.md - 機能比較表  
3. docs/03_adr.md - 技術アーキテクチャ ADR（重要）
4. docs/04_requirements.md - 要件定義書（重要）
5. docs/05_mvp-guide.md - MVP 進行ガイド（重要）

特に以下のセクションを重点確認してください:
- ADR-001（Excel-DNA 採用、VSTO 不採用の根拠）
- ADR-008（プロジェクト構成）
- 要件定義書 §6.2.1（Phase 0 MVP の 7 機能）
- MVP 進行ガイド §2.5（ディレクトリ構成）と「初日のチェックリスト」

## 今回のセッションでやること（Day 1-3 相当、約 4 時間想定）

### Task 1: 開発環境の検証
私の OS と開発ツール状況を確認してください:
- OS（Windows / Mac / Linux）
- .NET 8 SDK のインストール有無とバージョン
- dotnet コマンドの動作
- Git の設定（user.name, user.email）
- Node.js（Excel-DNA Template 取得に必要）
- Visual Studio または VS Code の有無

不足があれば、何をインストールすべきか教えてください。

### Task 2: Excel-DNA テンプレートの導入
- dotnet new install ExcelDna.Templates
- バージョン確認

### Task 3: プロジェクト初期化
MVP 段階の簡易構成で作成（Phase 1 で 7 プロジェクト構成にリファクタリング予定）:

```
relaxtools-next/
├── src/
│   └── RelaxToolsNext/
│       ├── Features/
│       │   ├── A1Save/
│       │   ├── CharConvert/
│       │   ├── CrossCursor/
│       │   ├── Hanko/
│       │   └── ParagraphNumber/
│       ├── License/
│       ├── UI/
│       │   └── Ribbon.xml
│       └── AddIn.cs
├── tests/
│   └── RelaxToolsNext.Tests/
├── docs/  (既存)
├── README.md
└── .gitignore
```

dotnet new exceldna-addin でプロジェクトを生成し、
上記の構成にフォルダを追加してください。

### Task 4: Hello World アドインの動作確認
- dotnet build を実行
- 生成された .xll の場所を教えてください
- Excel での読み込み手順をテキストで説明してください
  （実際のテストは私が Excel で行います）

### Task 5: .gitignore と README.md
- Visual Studio + .NET + Excel-DNA 用の .gitignore
- README.md（プロジェクト概要、ビルド手順、ライセンス: All Rights Reserved）
  ※ docs/ にある要件定義書から要点を抽出して書いてください

### Task 6: Git 初期化と初回コミット
- git init（まだの場合）
- git add . && git commit -m "chore: initial project setup with Excel-DNA template"
- まだ GitHub のリモート設定はしません（私が後で行います）

### Task 7: 進捗ログの初期化
docs/06_progress.md を作成し、以下のテンプレートで Day 1 のログを書いてください:

```
# MVP 進捗ログ

## 2026-XX-XX (Day 1) - Xh

### 今日の目標
プロジェクト初期化、Hello World アドイン動作確認

### やったこと
- 

### 詰まった点・解決策
- 

### 次回の課題（Day 2 で着手）
- リボン UI の本格実装（F-MVP-01）
- ボタン配置の設計

### 累計時間
Xh / 80h
```

## 制約・方針

- 私は Claude.ai でこれまで戦略を練ってきた個人開発者です
- C# は読めますが、Excel-DNA は初心者です
- 一気に進めず、各タスク完了ごとに「ここまで OK ですか?」と確認してください
- エラーが出たら原因と対処を必ず教えてください
- 不明点があれば私に質問してから進めてください
- ADR-001 で「VSTO は採用しない、Excel-DNA を採用」と決定済みです
- 機能フラグ方式（Free/Pro 切替）は ADR-008 ですが、MVP 段階ではまだ実装しません
- 完璧を目指さず、動くものを優先してください

## 期待する成果物

- 動作する Hello World アドイン
- 整理されたディレクトリ構成
- Git リポジトリ初期化済み（初回コミット済み）
- README.md
- .gitignore
- docs/06_progress.md（Day 1 ログ）

それでは、Task 1 の「開発環境の検証」から始めてください。
最初のコマンドを実行する前に、戦略文書を一通り読んで概要を私に 5 行程度で
要約してください。それで認識のズレがないか確認します。
```

---

## 2. Session 2: リボン UI 骨組み（Day 4-6、F-MVP-01）

Day 1 の Hello World が動いた後、次のセッションで使うプロンプト:

```text
# F-MVP-01: リボン UI 骨組みの実装

前回 Day 1 で Hello World アドインが動作することを確認しました。
今回は F-MVP-01（リボン UI 骨組み）を実装します。

## 仕様

docs/04_requirements.md §6.2.2 の Phase 1 機能リストを参考に、
将来の機能を見据えた以下のリボン構成を作ってください:

```
リボンタブ: RelaxTools

グループ 1: 基本操作
  - 全シートA1保存（btnA1Save）
  - 文字変換（btnCharConvert、ドロップダウンで全角/半角/大小切替）
  - 十字カーソル（btnCrossCursor、トグル）

グループ 2: 設計書
  - 段落番号挿入（btnParagraphNumber）
  - 目次作成（btnTocGenerate）
  - かんたん表（btnEasyTable）

グループ 3: 印
  - 認め印作成（btnHankoCreate）
  - データ印作成（btnDataStampCreate）

グループ 4: ツール
  - 設定（btnSettings）
  - バージョン情報（btnAbout）
```

## 実装範囲

1. src/RelaxToolsNext/UI/Ribbon.xml の完成
2. AddIn.cs に IRibbonExtensibility を実装
3. 各ボタンの onAction ハンドラを空実装（MessageBox.Show でクリック確認できる程度）
4. ビルド成功 + Excel でリボン表示確認

## 制約

- アイコンは imageMso でビルトインを使用（後で差し替え）
- 機能 ID と onAction 名の対応を docs/06_progress.md に表で記録

## 完了後

docs/06_progress.md に Day 4-6 のログを追記してください。
ビルドできた .xll の動作確認手順を教えてください。
```

---

## 3. Session 3: F-MVP-02 全シートA1保存（Day 7）

```text
# F-MVP-02: 全シート A1 選択して上書き保存

## 仕様（docs/04_requirements.md F1-01 参照）

- アクティブブックの全シートをループ
- 各シートでセル A1 を選択
- ズーム 100%、表示モード「標準」に統一
- 最初のシートをアクティブにする
- ブックを上書き保存

## 実装場所

- src/RelaxToolsNext/Features/A1Save/A1SaveCommand.cs（リボン連携）
- src/RelaxToolsNext/Features/A1Save/A1SaveCore.cs（コアロジック、テスト可能）

## 制約

- ScreenUpdating を抑制して高速化
- 例外発生時は元の状態（ScreenUpdating 等）に戻す
- 保護シートはスキップ
- 100 シートのブックでも 1 秒以内に処理完了
- AddIn.cs の OnA1Save ハンドラから呼び出すように接続

## テスト

tests/RelaxToolsNext.Tests/Features/A1Save/A1SaveCoreTests.cs に以下のケース:
1. 全シートのカーソルが A1 になっている
2. ズームが 100% になっている
3. 最初のシートがアクティブになっている
4. シートが 0 枚の場合の例外処理
5. 保護シートがある場合のスキップ動作

Excel オブジェクトは Moq でモック化。

## 完了後

docs/06_progress.md に Day 7 ログ追記。
動作確認のため、テスト用の Excel ブック（複数シート）を私が手動で作る方法を教えてください。
```

---

## 4. Session 4 以降のプロンプトテンプレート（再利用）

F-MVP-03 以降の機能実装は、以下のテンプレートに穴埋めして使用:

```text
# F-MVP-XX: 【機能名】の実装

## 仕様（docs/04_requirements.md FX-XX 参照）

【箇条書きで詳細仕様】

## 実装場所

- src/RelaxToolsNext/Features/【FeatureName】/【FeatureName】Command.cs（リボン連携）
- src/RelaxToolsNext/Features/【FeatureName】/【FeatureName】Core.cs（コアロジック）

## 制約

- 【パフォーマンス要件】
- 【エラーハンドリング】
- 【UI 要件】

## テスト

tests/RelaxToolsNext.Tests/Features/【FeatureName】/【FeatureName】CoreTests.cs に
以下のケース:
1. 【正常系1】
2. 【正常系2】
3. 【異常系1】
4. 【境界値】

## 完了後

docs/06_progress.md に Day XX ログ追記。
動作確認方法を教えてください。
```

### 各機能の詳細穴埋め例

#### F-MVP-03: 半角/全角・大小文字変換

```
仕様:
- 選択範囲のセル文字列を変換
- 変換種別: 半角→全角、全角→半角、大文字→小文字、小文字→大文字、ひらがな→カタカナ、カタカナ→ひらがな
- リボンドロップダウンから選択
- 数式は対象外（値のみ）
- アンドゥ可能（操作前にアンドゥポイント設定）
```

#### F-MVP-04: 十字カーソル

```
仕様:
- リボンボタンでトグル ON/OFF
- ON 時: 選択セルの行・列全体に背景色（薄黄色）
- OFF 時: 元の書式に復元
- セル選択変更イベント（SelectionChange）でハイライト更新
- ブック切替時もカーソル ON/OFF が保持される
- 条件付き書式で実装（書式破壊を防ぐため）
```

#### F-MVP-05: 認め印・職印

```
仕様:
- 選択セル位置に印影を図形で作成
- カスタマイズ項目: 名前（最大 4 文字）、日付有無、色（赤/青/黒）
- 楕円 + テキスト の組合せ図形
- 認め印（楕円のみ）/ データ印（楕円 + 日付）の 2 種類
- 設定ダイアログ（WPF）で名前を保存（ユーザー設定 JSON）
```

#### F-MVP-06: 段落番号・目次

```
仕様:
- 選択セルに段落番号を自動付与（1, 1.1, 1.1.1 階層構造）
- リボンから階層レベル選択（1〜5）
- 「目次作成」ボタンで全シートを走査して目次シートを生成
  - 目次項目: 段落番号 + 見出し文字 + シート名 + ハイパーリンク
- 章番号の自動追従（後から段落を挿入したら採番し直し）
```

#### F-MVP-07: ライセンス認証スケルトン

```
仕様:
- License/LicenseService.cs を作成
- 起動時にライセンスファイル（%AppData%\RelaxToolsNext\license.dat）を読込
- ファイルが無ければ Free 状態
- ファイル形式: AES-256-GCM 暗号化された JSON（UserID, ExpiryDate, Tier）
- Tier: Free / Pro
- API: LicenseService.GetCurrentTier() → "Free" or "Pro"
- ※ Phase 0 では Free 固定で OK、暗号化と読込ロジックの基盤のみ
- ※ オンライン認証 / HWID 紐付けは Phase 3 で実装
```

---

## 5. デバッグセッション用プロンプト

実装中にトラブルが起きた時用:

```text
# トラブル: 【簡潔な症状】

## 症状

【何が起きたか具体的に】

## 再現手順

1. 
2. 
3. 

## エラーメッセージ（あれば）

```
（コピペ）
```

## 直前にやったこと

【最後の編集内容】

## 確認してほしいこと

- ファイル名 X.cs の Y メソッドのロジック
- リボン XML の onAction 名一致
- Excel-DNA の DnaLibrary 設定

調査して原因と対処を教えてください。
プロジェクト全体を見て副次的な問題があれば指摘してください。
```

---

## 6. 週次振り返りプロンプト

毎週日曜の最後に Claude Code または Claude.ai に投げる:

```text
# Week X 振り返り

docs/06_progress.md の今週分（Day X〜Day Y）を読んで、
以下を分析してください:

1. 計画 vs 実績（時間と完了機能数）
2. ペース判定（順調 / やや遅延 / 大幅遅延）
3. 詰まりが多かったポイントと原因
4. 来週の優先順位の提案
5. 撤退判定アラート（80h 超過リスクの早期警告）

要件定義書 §14.1（成功基準）と §14.2（撤退基準）に照らして、
客観的なフィードバックをください。
```

---

## 7. Claude Code を効果的に使うコツ

### 7.1 プロンプトの基本構造

良いプロンプトには 4 要素:

1. **Context（背景）**: 何のプロジェクトで、今どこにいるか
2. **Task（タスク）**: 何をしてほしいか具体的に
3. **Constraints（制約）**: ファイルパス、技術選定、品質基準
4. **Deliverable（成果物）**: 何が完成したらタスク完了か

### 7.2 一度に詰め込みすぎない

❌ 悪い例: 「リボン全部と機能 7 個実装して」
✅ 良い例: 「F-MVP-01 だけ実装、動作確認後に F-MVP-02 へ」

1 セッション 1.5h〜3h で完結できる粒度に分割。

### 7.3 Claude Code に質問させる

長いプロンプトの最後に必ず:

```
不明点があれば実装前に質問してください。
特に以下は確認してから進めてください:
- ファイル配置の前提
- 既存コードへの影響範囲
- 動作環境の前提
```

### 7.4 進捗ログを Claude Code に書かせる

毎セッション終了時に:

```
今回のセッションの内容を docs/06_progress.md に追記してください。
- 何を実装したか
- 詰まった点と解決策
- 次のセッションへの引継ぎメモ
- 累計時間（前回 Xh + 今回 Yh = Zh / 80h）
```

これにより、次セッションの最初に Claude Code が状況を把握しやすい。

### 7.5 ファイル参照は絶対パスより相対パス

Claude Code は作業ディレクトリ起点の相対パスを優先:
- ✅ `docs/04_requirements.md`
- ❌ `/home/user/relaxtools-next/docs/04_requirements.md`

---

## 8. トラブルシューティング

### 8.1 Claude Code が docs を読まない

`/init` コマンドでプロジェクトを初期化し、CLAUDE.md を生成:

```text
/init このプロジェクトは Excel-DNA + C# の Excel アドインです。
docs/ 配下に戦略文書があり、特に docs/04_requirements.md が重要。
CLAUDE.md を生成してください。
```

### 8.2 想定外のファイル変更が起きた

Claude Code は変更前に確認するモードがあります:

```
これから実装する変更内容を、コードを書く前に箇条書きで提示してください。
私が承認したら実装を進めてください。
```

### 8.3 セッションが長引いて context が混乱

新しいセッションを開始し、引継ぎプロンプトを使用:

```text
前回までのセッションで以下を完了しました:
- F-MVP-01: リボン UI（完了）
- F-MVP-02: 全シート A1 保存（完了）
- F-MVP-03: 文字変換（実装中、CharConvertCore.cs まで完成、テスト未着手）

docs/06_progress.md の最新エントリを読んで、状況を把握してください。
今回のセッションでは F-MVP-03 のテスト作成と完成を目指します。
```

---

## 付録: コピペ用 最初のプロンプト（再掲・整形済み）

実際にペーストする時用のクリーンバージョン:

```text
私は Excel アドイン RelaxTools-Addin（VBA、無料、更新停滞中）の後継ツールを Excel-DNA + C# / .NET 8 で個人開発しようとしています。副業として 80 時間で MVP を作り、続行可否を判定する Phase 0 の段階です。

./docs/ 以下に 5 つの戦略文書があります。先に読んで全体像を把握してください:
1. docs/01_market-research.md - 市場調査
2. docs/02_feature-comparison.md - 機能比較表  
3. docs/03_adr.md - 技術アーキテクチャ ADR
4. docs/04_requirements.md - 要件定義
5. docs/05_mvp-guide.md - MVP 進行ガイド

特に ADR-001（Excel-DNA 採用、VSTO 不採用）、ADR-008（プロジェクト構成）、要件定義書 §6.2.1（Phase 0 MVP の 7 機能）、進行ガイド §2.5（ディレクトリ構成）と「初日のチェックリスト」を重点確認してください。

今回のセッション（Day 1-3 相当、約 4 時間）でやること:

【Task 1】開発環境の検証 - OS、.NET 8 SDK、dotnet コマンド、Git、Node.js、VS の確認
【Task 2】Excel-DNA テンプレートの導入 - dotnet new install ExcelDna.Templates
【Task 3】プロジェクト初期化 - 進行ガイド §2.5 のディレクトリ構成で
【Task 4】Hello World アドインの動作確認 - dotnet build、.xll の場所と Excel での読込手順を説明
【Task 5】.gitignore と README.md の整備
【Task 6】git init + 初回コミット「chore: initial project setup with Excel-DNA template」
【Task 7】docs/06_progress.md を作成し Day 1 ログを記録

制約:
- 私は C# は読めるが Excel-DNA は初心者
- 各タスク完了ごとに「ここまで OK ですか?」と確認
- エラー時は原因と対処を必ず説明
- 不明点は質問してから進める
- 完璧より動くものを優先

期待する成果物: 動作する Hello World アドイン、整理されたディレクトリ、Git 初回コミット、README.md、.gitignore、docs/06_progress.md（Day 1 ログ）

最初に戦略文書を読んで、5 行程度でプロジェクトの認識を私に要約してください。それで認識のズレがないか確認してから Task 1 に進みます。
```

---

**[文書終わり]**

がんばってください！詰まったらこのチャット（Claude.ai）に戻ってきて相談してくださいね。
