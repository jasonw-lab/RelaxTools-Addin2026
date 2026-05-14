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
- **Command は `Excel.Application` を引数または DI で受ける**（Phase 1 で `IExcelApplicationProvider` 経由に移行、ADR-009 / L2 統合テスト駆動可能化のため）。Phase 0 では `ExcelDnaUtil.Application` 直参照可

## 実装後の最小 E2E テスト

機能実装が終わったら、**全パターン網羅は不要**。代表的な動作だけ通して動くことを確認する。

- 範囲: **golden path 1 本 + 主要エッジ 1〜2 本** で十分（例: 文字種変換なら「全角→半角」「空セル」のみ）
- 方法: xUnit による Core レベルの E2E でも、`.xll` を Excel に手動読込しての手動スモークでも可（機能の性質で選ぶ）
- アウトプット: **人間が読めるサマリ** を会話 or `docs/06_progress.md` に残す（合否 + 試したケース箇条書き、ログ全文の貼り付けはしない）
- 失敗が出たら直す。修正不能なら `docs/questions.md` に課題化して進む

> Phase 0 は「動くデモが作れるか」の判定が目的。テストは安全網であって網羅対象ではない。

## Phase 0 撤退判定基準（要件定義 §14.2）

- 80h で MVP 7 機能のうち **4 機能以上が動かない場合 → 撤退**
- 4 機能（リボン / A1 保存 / 文字種変換 / 十字カーソル）動けば及第点 → Phase 1 へ
- 詳細: `docs/feature/relaxtools-MVP進行ガイド.md` §6

## 参照優先順位

### 本リポジトリ内
1. **本 CLAUDE.md**（運用ルール）
2. `docs/feature/relaxtools-技術アーキテクチャ.md`（ADR）
3. `docs/feature/relaxtools-要件定義.md`（機能要件）
4. `docs/feature/RelaxTools_VSTO_機能比較表.md`（機能仕様）
5. `docs/feature/relaxtools-MVP進行ガイド.md`（実装プロセス）
6. `docs/07_mvp-roadmap.md` / `docs/08_mvp-tasks.md` / `docs/09_session-tasks.md`（タスク管理 3 階層）
7. `docs/questions.md`（実装中の判断保留事項）

### 外部リポジトリ（読み取り専用、本リポジトリには含めない）
8. **`../RelaxTools-Addin/`** — オリジナル RelaxTools VBA ソース (v4.28.0 / 2022-07)
   - `Source/src/{Class, Form, Microsoft Excel Objects, Modules}/` — VBA 実装本体（約 24,800 行）
   - `Source/customUI/customUI.xml` — オリジナルのリボン定義（7 タブ × 30+ グループ × 250+ ボタン）
9. **`../RelaxTools-Addin/docs/original-analysis/`** — 上記 VBA を解析した移植検討資料（**最重要**、本プロジェクトの機能仕様の一次ソース）
   - `01-original-feature-list.md` — カテゴリ A〜Q の機能棚卸し（元 VBA Module / Sub への対応付き）
   - `02-original-ui-menu-ribbon-map.md` — オリジナルリボン UI の構造マップ
   - `03-original-migration-priority.md` — Phase 1 (Free / 30 機能) と Phase 2 (Pro / 20 機能) の移植優先度

## オリジナル RelaxTools の参照ルール（重要）

要件定義書 §9.3 の通り、オリジナル RelaxTools の **コード / UI 文言の流用は著作権リスク**。以下を厳守:

| 行為 | 可否 | 補足 |
|---|---|---|
| 機能の **振る舞い・UX を参考** にする | ✅ OK | 「全シート A1 保存」が何をするかの理解、エッジケースの拾い出し |
| `01-original-feature-list.md` から機能 ID（A-07, F-01 等）を引用 | ✅ OK | 解析文書は本プロジェクトの一次ソース |
| 元 VBA Module 名・Sub 名の **言及**（コメント / progress ログ） | ✅ OK | "F-MVP-02 ≈ オリジナルの `basMacro.setAllA1save`" のような対応関係明記 |
| 元 VBA コードの **構造・アルゴリズムを参考** にする | 🟡 注意 | 完全独自実装に書き直す。クリーンルーム手法を意識 |
| 元 VBA コードを **そのまま C# に移植** | ❌ NG | 行単位の写しは流用扱い |
| **UI ラベル・ヘルプ文言・エラーメッセージ** をそのまま使う | ❌ NG | 「全シートA1選択して上書き保存」等は参考にしつつ独自表現に |
| **アイコン画像** を流用 | ❌ NG | `Source/customUI/images/` のリソースは使わない |
| 元 VBA の **コメント文** をそのまま使う | ❌ NG | 文章としての著作物 |

### MVP 7 機能とオリジナル解析の対応マップ

機能仕様で迷ったら以下を参照（読むのは OK、コピーはしない）:

| 本プロジェクト | オリジナル解析 ID | 元 VBA Module / Sub | 注記 |
|---|---|---|---|
| F-MVP-02 全シート A1 保存 | A-07 | `basMacro.setAllA1`, `setAllA1save`, `setA1SheetName`, `setA1SheetAll` | BeforeSave イベント連携の有無は解析参照 |
| F-MVP-03 文字種変換 | F-01 | `Strings.StrConv` ベース実装 | 全半・大小・ひら/カナの境界仕様は解析参照 |
| F-MVP-04 十字カーソル | H-01 | （SelectionChange イベント） | **解析では Pro 候補だが本要件では Free MVP** — Q-009 候補 |
| F-MVP-05 認め印 | K-08 | （電子職印 4 種、データ印 / 認め印 / ビジネス印 / 桜印 ギャラリー） | Phase 0 では認め印のみ |
| F-MVP-06 段落番号 | L-01, L-02 | （段落番号 追加 / 削除 / 更新 / インデント） | 章番号自動追従は仕様の一次ソース |
| F-MVP-07 ライセンス認証 | （該当なし） | — | 独自機能 |

**F-MVP-01（リボン UI 骨組み）はオリジナル `customUI.xml` の構造を参考にしない**: 250 ボタンを再現する意図はないため、本プロジェクト独自の 4 グループ最小構成を採用。

### Bash / PowerShell からの参照例

```bash
# オリジナル VBA を読む（参考のみ、コピー禁止）
ls ../RelaxTools-Addin/Source/src/Modules/
cat ../RelaxTools-Addin/Source/src/Modules/basMacro.bas | head -200

# オリジナル UI 構造を確認
cat ../RelaxTools-Addin/Source/customUI/customUI.xml

# 解析文書を引く
grep -n "F-01" ../RelaxTools-Addin/docs/original-analysis/01-original-feature-list.md
```
