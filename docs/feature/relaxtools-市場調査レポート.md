# RelaxTools-Addin 後継ツール VSTO 化と副業収益化の市場調査レポート

| 項目 | 内容 |
|---|---|
| 文書名 | RelaxTools-Addin 後継ツール市場調査レポート |
| 文書バージョン | 1.0 |
| 作成日 | 2026-05-07 |
| 作成者 | 個人開発者（副業） |
| 文書ステータス | Final |

---

## TL;DR（要約）

- **結論：「RelaxTools の機能をそのまま VSTO に置き換えて有料販売する」戦略は推奨しない（ROI が見合わない）。** RelaxTools は VBA で 250 機能以上を完全無料配布しており、SuperXLe・Kutools・ASAP Utilities・AbleBits 等の代替も豊富、かつ Microsoft が VSTO を「レガシー」と公式に位置付けて Office.js / Web Add-in に誘導している。VSTO 専業の個人開発で買い切り SaaS を成功させた事例はほぼ見当たらない。

- **「条件付き参入」なら勝ち筋は二つに絞れる。**
  1. SIer・製造業の設計書作成業務に特化した B2B サブスク（ブック静的チェック・シート差分・Grep・TimeLeap 風の世代管理を磨き込み、企業単位で年額数千〜数万円/ユーザー）
  2. **Excel-DNA（C#／OSS）でローカルアドイン本体を作り、ライセンス認証はクラウド SaaS で行うハイブリッド型**

  VSTO 単体ではなく Excel-DNA + Office.js タスクペインの二段構えが現時点での最適解。

- **現実的な売上レンジは月数万円〜十数万円が中央値。** 個人開発アプリ全般で月 5 万円が「成功ライン」とされるなか、Excel 便利ツールは類似海外製品が $49〜99 の買い切りで定着しており、日本の個人開発者が VSTO/Excel-DNA で副業として取り組む場合、初年度で月 1〜5 万円、3 年継続で月 10〜30 万円が現実的なシナリオ。買い切り 4,000〜9,800 円、または年額 6,000〜12,000 円 / 法人席 2 万円が価格レンジの目安。

---

## Key Findings

### 1. RelaxTools-Addin は事実上「メンテナンスモード」だが、まだ完全死亡はしていない

#### 開発者・ライセンス
- 開発者は Y. Watanabe 氏（GitHub アカウント名 RelaxTools、別名「あらゆ」氏とも）
- 窓の杜大賞 2014 大賞受賞
- ライセンス: フリーソフトウェア（寄付歓迎）。個人・法人問わず自由利用・配布可、著作権は作者保有

#### 更新状況
- **最新版は v4.28.0（2022/07/29 リリース）**
- 2026 年 5 月時点で約 3 年 9 か月、メジャーアップデートが止まっている
- ただし GitHub Issues は受付中で、Microsoft 365 Excel + Windows 11 23H2 上のインストール問題（Issue #96）等にコミュニティが対応している状態

#### 配布チャネルと評価
- 公式サイト: software.opensquare.net/relaxtools/
- GitHub: github.com/RelaxTools/RelaxTools-Addin
- 窓の杜のソフト紹介ページではユーザー評価 4.5/5
- GitHub スター数: 約 362〜363、フォーク 39
- VBA で記述（.xlam ファイル、約 3.15 MB）

#### 機能数
- 公式サイト記載は「250 以上の機能」
- ブログでは「371 の機能」と紹介する記事もある（バージョンによって増減）

#### ユーザー規模（推定）
- 累計ダウンロード数の公式公表値はなし
- 窓の杜・Vector・GitHub・Softonic に分散しているため正確な数値は算出困難
- 2014 年大賞受賞・Oggi 誌掲載・YouTube 戸田覚氏／金子晃之氏らの紹介を経て、推定で**累計 50 万〜100 万 DL 規模、現役ユーザー数十万規模**と見積もる
  - ※あくまで状況証拠ベースの推定

#### 構造的問題
- VBA で書かれているため、開発者本人にとってのメンテナンス負荷が高い
- 近年の更新停滞はそのコストが顕在化した結果と見るのが自然

### 2. RelaxTools で「特に評価が高い機能」上位 25

ブログ・Qiita・Zenn・公式マニュアル横断で集計した、SIer・設計書作成・エンジニア層に偏った評価で頻出する機能：

| 順位 | 機能 | 主な利用シーン |
|---|---|---|
| 1 | **全シート A1 にして上書き保存** | 「Excel お作法」順守、納品前整形 |
| 2 | **Excel ファイルの Grep（マルチプロセス版）** | 設計書フォルダ横断検索 |
| 3 | **セル・シェイプの正規表現検索/置換** | テキストボックス内文字を含む検索 |
| 4 | **シート同士の比較（セル単位）** | 設計書差分レビュー |
| 5 | **TimeLeap（ブック簡易世代管理、最大 99 世代）** | 上書き事故からの復旧 |
| 6 | **ブックの静的チェック（SIer 向け）** | シート名・非表示列・結合セル・他ブック参照のチェック |
| 7 | **十字カーソル** | 大きい表でのカーソル位置可視化 |
| 8 | **段落番号 (1.1.1) 自動付与＋目次自動作成** | Word ライクな設計書作成 |
| 9 | **認め印／職印／データ印** | 脱ハンコ・電子押印 |
| 10 | **半角/全角・ひらがな/カタカナ・大文字/小文字変換** | 表記ゆれ修正 |
| 11 | **文字属性チェック（混在検出）** | データクレンジング |
| 12 | **ユニーク（重複）チェック** | キー重複検出 |
| 13 | **キャメル ⇔ スネーク変換、getter/setter 生成** | プログラマ向け |
| 14 | **Excel スクショモード（クリップボード監視→自動貼付）** | エビデンス取得 |
| 15 | **シートごとにブック分割／複数ブックを 1 つにマージ** | 配布用ファイル分割 |
| 16 | **アクティブなブックの名前変更（開いたまま）** | リネーム時短 |
| 17 | **かんたん表（罫線+配色 1 クリック）／表→HTML 変換** | レイアウト整形 |
| 18 | **矢印をまっすぐ・サイズ合わせ・配置調整** | シェイプの清書 |
| 19 | **ファイル一覧／フォルダツリー作成** | 一覧資料作成 |
| 20 | **UNC パス変換、ブックパスのクリップボード貼付** | 共有ドライブ運用 |
| 21 | **R1C1 形式切替** | VLOOKUP 列番号確認 |
| 22 | **SQL 整形** | DB 系設計 |
| 23 | **チェックデジット／日付チェック** | 入力検証 |
| 24 | **付箋（シェイプメモ）** | レビュー指摘記入 |
| 25 | **TortoiseSVN/Git 連携、Excel スローガン背景**（「セル結合禁止」等） | 構成管理＋啓発 |

### 3. 競合製品マトリクス

| 製品名 | 価格（2025-26） | 機能数 | 主要地域 | 強み | 弱み |
|---|---|---|---|---|---|
| **RelaxTools Addin**（VBA） | 無料（寄付） | 250+（371 と表記される版も） | 日本 | 日本ローカルニーズ完全網羅（職印・段落番号・SIer チェック）、無料 | VBA、更新停滞、Excel 起動が遅くなる |
| **SuperXLe Basic**（VBA） | 無料 | 100+（v8.19） | 日本 | 1 タブにまとまり迷子になりにくい、シート比較が秀逸、Windows 11 対応継続 | 機能数で RelaxTools に劣る |
| **Kutools for Excel**（VSTO/COM） | 約 $49 買い切り（2 年無料更新付、PC2 台）。法人席 $99 | 300+（AI 機能 28 含む） | 中・米・欧 | 安定、500,000 ユーザー、AppSource にも出展 | 日本独自機能（職印・段落番号）薄い |
| **ASAP Utilities** | 個人/Home＆Charity 無料、Pro は買い切り（公式記載：26 年継続、~100 万ユーザー） | 300+ | 蘭・米 | 老舗（1999〜）、安定、10 言語対応 | UI が古め、日本語ローカライズ薄い |
| **Ablebits Ultimate Suite** | $49 Personal / $99 Business / $399（5 席）買い切り＋2 年無償更新 | 70+ ツール / 300+ 機能 | 米・欧 | データクレンジング・テーブルマージが極めて強い、満足度高い | 日本製の「お作法」系機能なし |
| **XLTools** | サブスクリプション中心 | 数十 | 欧 | SQL/データ自動化が強い | 知名度低 |
| **Power Query / Power Tools (Microsoft)** | Excel 同梱無料 | – | グローバル | 無料、ETL 強い | UI 補助系は別 |
| **Excel 方眼紙系・SE 向けツール** | フリー個人ツール多数 | 数 | 日本 | 手軽 | 単機能、保守なし |
| **Verasym System Designer / 専業設計ツール** | 法人有償（席数課金） | – | 日本 | Excel から脱却した設計書環境 | 学習コスト高、Excel 文化の現場では導入されにくい |

#### 示唆
日本市場では RelaxTools / SuperXLe が「無料・多機能」で実質的にコモディティ化している。海外有料ツールは「データ処理」中心で、日本の SIer/製造業の設計書文化（職印・章番号・Grep・差分）にはあまりフィットしない。**この「日本 SIer 文化に最適化された有料ツール」というポジションが空白地帯**である。

### 4. VSTO vs Office.js（Office Add-in）— 2026 年 5 月時点の現状

#### Microsoft 公式スタンス
- Microsoft Learn（2025-05-19 更新）：「VSTO はクラウド・クロスプラットフォーム以前のプラットフォームであり、今後は JavaScript API（Office Add-in）の利用を推奨」

#### VSTO サポート寿命
- VSTO ランタイムは .NET Framework 4.8 を最後のメジャーバージョンとして「Office のサポートライフサイクルに従って」継続
- .NET (Core) 化は 2021 年に Microsoft が「行わない」と公式表明済み
- **つまり VSTO は当面動くが新規投資は止まる「凍結保守」状態**

#### Outlook 2026 年 4 月転換点
- 新 Outlook for Windows がエンタープライズ既定クライアント化
- VSTO/COM アドインは新 Outlook では非サポート（旧 Outlook デスクトップ版でのみ動作継続）
- Excel への直接的な締切ではないが、Microsoft が VSTO を絞っていく方針の象徴

#### Office Add-in (Office.js)
- Windows / Mac / Web / iPad で動作、AppSource 経由で世界配布可、SaaS 課金統合済み
- ただし **Excel オブジェクトモデルへの深い操作（行/列の超高速処理、特殊な UI、外部プロセス連携、ローカルファイル直接 Grep）には限界**があり、RelaxTools 級の機能を完全置換するのは困難

#### Excel-DNA（OSS）
- C#/F#/VB.NET で .xll ネイティブアドインを 1 ファイル配布可
- 寛容な OSS ライセンスで商用可
- .NET Framework 4.6.2〜4.8.1 と .NET 6+ 対応
- **個人開発で「VSTO 相当の深い API」を C# で書きたい場合の事実上の最適解**で、Microsoft の VSTO 凍結方針の影響を相対的に受けにくい

#### 個人開発判断軸

| 要件 | 推奨技術 |
|---|---|
| クロスプラットフォーム必須／Web Excel ユーザー狙い | **Office.js（Web Add-in）一択** |
| Windows デスクトップ Excel に深く統合、日本語デスクトップ業務がメイン | **Excel-DNA を本命にし、VSTO は避ける** |
| 法人広域配布で AppSource を活用したい | **Web Add-in（AppSource は Web Add-in/SaaS のみが収益化対象）** |

※AppSource では Office アドインに「無料ダウンロードのみ」が認められ、課金は SaaS オファー側で行う構造（2019 年以降）。

### 5. 個人開発者向けの収益化モデルとコピー対策

#### ライセンス認証
- Excel-DNA で配布する .xll の中身は逆コンパイルされやすい（CaioProiete のツールで unpack 可）
- **Babel.NET / .NET Reactor / Eziriz / ConfuserEx 等で難読化したうえで ExcelDnaPack.exe で再パッキング**するのが定石（Excel-DNA Google Group の議論で実例あり）
- オンライン認証：起動時にライセンスサーバ（Cloudflare Workers / AWS Lambda + DynamoDB / Supabase 等で月数百円）に問合せ、HWID＋ユーザーID＋有効期限をハッシュ署名で返す
- オフライン許容期間（30 日等）を持たせるのが一般的

#### 販売チャネル
- **AppSource (Microsoft Marketplace)**: Web Add-in＋SaaS のみ。Microsoft 手数料・審査あり。法人 IT 部門にとって安心感大、Microsoft 365 管理センター経由で一括配布できる強みは破格
- **自社サイト直販**: Stripe／PayPal／Paddle（VAT 代行）等。日本人ユーザー向けは BOOTH／Gumroad／pixiv FANBOX も補助的に有効。法人向けには「請求書払い・複数席ライセンス」対応が必須

#### 価格相場と想定収益

##### 海外ベンチマーク
- Kutools $49（PC2 台、2 年更新）
- AbleBits $49 個人 / $99 法人
- ASAP Utilities Pro 買い切り（現行価格は要確認・公式は値段非公開）

##### 日本市場で個人開発者が出す場合の現実的レンジ
- **個人向け買い切り**: 3,980〜9,800 円（2 年無料更新付）
- **法人向けサブスク**: 1 席あたり年 6,000〜18,000 円
- **エンタープライズ複数席**: 100 席で年 80 万〜200 万円

##### 想定収益レンジ
日本の個人開発全般で「月 5 万円が成功ライン、月 10 万円超は上位」（マネーフォワード／Zenn 各種寄稿）が定着。Excel ツール領域で個人が達成しうる収益は控えめ：

| シナリオ | 月次収益 |
|---|---|
| 悲観 | 5,000〜30,000 円（趣味プロジェクト水準） |
| 中央値 | 30,000〜150,000 円（販売開始 1〜2 年後） |
| 上位 | 30 万〜80 万円（法人契約数十社獲得後） |

**法人向け販売の方が単価が 3〜10 倍高く、サポートコストはかかるが「コピー懸念」も低い。個人副業 → 法人 B2B 転換を最初から設計すべき。**

### 6. 市場ニーズと参入価値の総合判断

#### 追い風
1. RelaxTools の更新停滞でフォーク／代替を求める層が顕在化（GitHub Issue 増加、ブログでの「動かない」言及増）
2. Microsoft 365 への切替で旧 VBA アドインが動かない問題が発生中
3. 日本の SIer・官公庁向け開発・製造業設計部門は依然として Excel 設計書・Excel 方眼紙が支配的（Think IT、Neos World、キットアライブの寄稿いずれも、Excel 文化は「批判されつつ温存」と一致）

#### 逆風
1. そもそも代替先の SuperXLe（船木氏／2018 年から無料配布、累計 2 万 DL 以上、Windows 11 まで継続更新中）が無料で生き残っている
2. Microsoft 365 / Excel Online の普及でデスクトップ専用 VSTO は中長期に縮小
3. Microsoft 自身が Copilot を Excel に統合中（Anthropic の Claude for Excel も AppSource 提供開始）で、AI 機能が「便利アドイン」のバリュー領域を侵食
4. 日本の法人 IT 部門はセキュリティ規程上、未審査の .xll/.xlam を許可しないことが多く、AppSource 経由 or 社内 Trusted Publisher 整備が必須

#### 総合判断
「200 機能フリーミアム → 全部有料」は不可能。

- **機能を絞り込んだ B2B 向け SaaS（クラウド連携で価値を出す）**
- **特定業界（SIer の設計書 QA・差分管理・成果物チェック）に深掘り**

なら参入価値あり。RelaxTools が止めた領域そのものを取りに行くのではなく、「**RelaxTools が苦手だった領域（クラウド世代管理／Web 共有／Mac 対応／監査ログ）**」を補完する形で立ち上げるのが筋。

---

## Details（詳細分析）

### RelaxTools の「コアバリュー」分解（有料化適性別）

#### 有料化に適さない（無料の RelaxTools/SuperXLe で十分）
- 全シート A1 保存、十字カーソル、半角全角変換、付箋、認め印、矢印まっすぐ、R1C1 切替、かんたん表、HTML 変換、SQL 整形、ファイル一覧、UNC 変換 ほか「単発の便利機能」

#### 有料化に適する（業務クリティカル・差別化可能）

##### ブックの静的チェック（SIer 向け QA）
- 「シート名規約・非表示行列・他ブック参照・式エラー・式存在・お作法（A1 カーソル/100% ズーム/標準ビュー）」を一括チェック
- CI に組み込めるコマンドライン版＋HTML レポートを作るだけで法人売却可能

##### Excel ファイルの Grep（マルチプロセス）
- 暗号化ブック対応、検索結果のジャンプ、検索条件のテンプレ保存、社内共有ドライブを横断
- クラウド版で「監査ログ＋アクセス権制御」を載せれば法人需要が固い

##### シート同士の比較／2 ブック比較
- 差分レポートを Excel/HTML/PDF で出力、CI 連携、ブランチ間比較
- 設計書レビュー業務の必需品化が狙える

##### TimeLeap 型世代管理（クラウド版）
- OneDrive/SharePoint と統合し、自動コミット＋差分プレビュー＋ロールバック
- 月額 SaaS の中核に成長させやすい

##### 段落番号＋目次自動生成（章番号自動追従）
- Markdown と Excel 設計書の双方向変換まで作れば、Excel 廃止移行プロジェクトの「ブリッジツール」として法人向けに高く売れる

### 推奨技術スタック

#### 1. Excel-DNA（C#）
- ローカル本体
- .NET 8（または .NET Framework 4.8 互換ビルド両出し）
- xlam に依存しない .xll 単体配布、ExcelDnaPack で 1 ファイル化

#### 2. Office.js タスクペイン（React + TypeScript + Fluent UI）
- 将来 Excel Online / Mac 進出のための共存
- 共有ロジックは ASP.NET Core API に切り出し、両方から呼ぶ
- Microsoft Learn の「VSTO と Office Add-in の共有コードライブラリ」チュートリアルが移行パターンを公式化

#### 3. ライセンス／課金 SaaS
- Stripe（個人）＋ Paddle（B2B 国際）
- または Microsoft Marketplace の Transactable SaaS Offer

#### 4. コード保護
- Eziriz .NET Reactor もしくは Babel.NET（「Anti-Reflection Protection」だけは Excel-DNA と非互換なので OFF にする実例あり）
- → ExcelDnaPack で .xll 化

#### 5. 配布署名
- EV コードサイニング証明書（年 5〜10 万円）
- 法人 IT が SmartScreen 警告でブロックしないために必須級

### 副業として現実的な参入ロードマップ

#### 0〜3 か月（PoC）
- Excel-DNA で「ブック静的チェック＋差分比較＋Grep」の 3 機能のみを実装
- 社内勉強会／X（旧 Twitter）／Qiita / Zenn でレビュー募集

#### 3〜6 か月（β 公開）
- BOOTH / Gumroad で 980〜2,980 円のβ版販売
- フィードバック反映
- RelaxTools 卒業層・SuperXLe ユーザー層が初期顧客

#### 6〜12 か月（v1 リリース）
- オンラインライセンス認証実装
- 買い切り 4,980 円・法人席年 9,800 円
- SES 系企業の現場リーダーに直接営業（LinkedIn / X DM）

#### 12〜24 か月（B2B シフト）
- 50 席以上の社内ライセンス
- SharePoint/Teams 連携
- CI/CD 統合（GitHub Actions で Excel 設計書チェックを実行できる CLI）
- AppSource 出展は Web Add-in 部分のみ

#### 24 か月以降
- Excel Online 対応（Office.js 版で機能の 30〜50% を移植）
- Mac 対応で海外展開検討

---

## Recommendations（推奨）

### 段階別アクションと判定ベンチマーク

#### Stage 1：参入可否判定（着手前 1 か月）

**やること**:
- Excel-DNA で Hello World アドイン → 「ブック静的チェック」プロトタイプを 80 時間以内で作る
- SuperXLe / RelaxTools / Kutools の 3 製品を実際に業務で 2 週間並行使用

**撤退判定**:
- 80 時間で動くデモが作れない
- 既存 OSS（RelaxTools の VBA）を C# で書き換える方が高速だと感じない
- → 副業としては割に合わない、撤退して別領域へ

#### Stage 2：β（3〜6 か月）

**機能**: ブック静的チェック・シート差分・Grep の「3 機能だけ」
- **機能を増やす誘惑に勝つことが最重要**

**価格**: β 980 円〜2,980 円買い切り

**撤退/ピボット判定**:
- β 開始 3 か月で売上 5 万円未満 or 有料ユーザー 30 人未満
- → ターゲット顧客が違う可能性
- → SIer 直販でなくクラウドソーシング案件として VSTO/Excel-DNA 受託業務に切替検討

#### Stage 3：v1（6〜12 か月）

- ライセンス認証必須
- EV コードサイニング証明書取得
- 法人問合せフォーム＋請求書対応

**継続判定**:
- 12 か月時点で MRR（月次経常収益）が 5 万円超 → 続行
- 10 万円超 → B2B 営業に時間配分シフト
- 3 万円未満で頭打ち → コードを Excel-DNA OSS として公開し、別の収益源（受託・スポンサー）に切替

#### Stage 4：拡大（24 か月以降）

- 法人 50 社・年 600 万円が「副業卒業ライン」
- これを超えたら法人化検討

**海外参入**:
- 日本市場で MRR 30 万円達成後のみ
- AppSource（Web Add-in＋SaaS）で Kutools / AbleBits と直接競合する覚悟が必要

### コピー対策の優先順位

1. **クラウド SaaS で価値の半分を持つ**（差分レポートのアーカイブ、世代管理、組織内共有）
   → ローカルファイルだけ盗まれても運用できない構造に
2. **オンラインライセンス認証 + HWID 紐付け**（オフライン猶予 30 日）
3. **コード難読化（Eziriz .NET Reactor 推奨、年 $200〜400）+ ExcelDnaPack**
4. **EV コードサイニング**でユーザー側の不正改変ハードルを上げる

※難読化は割られる前提（時間稼ぎ）と認識する。**「割っても法人が業務で使えない」設計（クラウド機能の必須化、サポート/監査ログを差別化）こそが本質的なコピー対策**。

### 取るべきでない選択

#### VSTO（COM アドイン）専業で開発
- Microsoft が 2021 年に .NET Core 化を明確に拒否、新 Outlook 不対応宣言
- Excel での当面動作は保証されるが、将来の Excel Online/Mac/Mobile 対応が完全に閉ざされる
- Excel-DNA を選んだ方が同等の C# 体験で OSS の自由度を得られる

#### 「RelaxTools の機能を全部移植」アプローチ
- 250 機能を VSTO/Excel-DNA で再実装するのに個人開発で 2〜3 年必要
- その間に SuperXLe や AI（Copilot/Claude for Excel）が無料で同等領域を埋める可能性が極めて高い

#### 無料配布＋寄付モデル
- RelaxTools/SuperXLe が既に占有
- 後発が同じ土俵に出ても認知獲得が困難

---

## Caveats（留意事項）

- **RelaxTools の累計 DL 数・現役ユーザー数は公式公表値が無い**。本レポートの「数十万規模」は窓の杜・Vector・GitHub・Softonic に分散した状況証拠と「窓の杜大賞 2014 大賞」「YouTube 大手チャンネル多数で紹介」「Oggi 誌掲載」等の傍証から推定したもの。実数とは数倍ずれる可能性がある。

- **ASAP Utilities の現行価格**は公式サイトで「個別問合せ」扱いとなっており、明示的なドル価格は今回確認できなかった。Kutools $49・AbleBits $49〜99 が比較的明確な相場。

- **VSTO ランタイムのサポート**は「Office のサポートライフサイクルに従う」という記述のみで、明確な End-of-Life 日付は Microsoft から公表されていない（2026 年 5 月時点）。新 Outlook の VSTO 非対応（2026 年 4 月以降エンタープライズ既定）は確定事項だが、Excel デスクトップ版での VSTO サポートが何年続くかは不確実。

- **「個人開発の収益月 5 万円ライン」**は一般的なアプリ・SaaS 開発の統計であり、Excel アドイン領域に特化した日本国内データは見つからなかった（個人開発者の体験談は note・Zenn に多数あるが、Excel 系便利ツールの収益公開事例は極めて少ない）。本レポートの収益試算は近隣領域の類推であり、上振れ下振れともに大きい可能性に留意。

- **AbleBits・Kutools は 2025〜2026 年に AI 機能（Kutools AI Aide、AbleBits 各種）を急速拡充**しており、「人手では時間のかかる Excel 操作」を AI が自然言語で解決する流れが加速中。本レポートが想定する 2027 年以降の市場では、本稿の前提（操作系便利ツール市場が安定して残る）が崩れる可能性がある。Microsoft Copilot in Excel・Claude for Excel・Kutools AI の進化動向は四半期ごとに再確認することを推奨。

- 本調査は **2026 年 5 月時点の情報**に基づく。Microsoft の Office 拡張戦略（特に Agent 365 / Copilot 統合）は 2025 年後半から急変中（McKenna Consultants の 2025-Q4 レポート参照）であり、Office.js を含む Web Add-in 自体も「Copilot エージェント」へのさらなる移行圧力にさらされている可能性がある。

---

## 参考情報源

### RelaxTools 関連
- 公式サイト: https://software.opensquare.net/relaxtools/
- GitHub: https://github.com/RelaxTools/RelaxTools-Addin
- Vector: https://www.vector.co.jp/soft/winnt/business/se504376.html
- 窓の杜: https://forest.watch.impress.co.jp/library/software/relaxtools/

### 競合製品関連
- Kutools for Excel: https://www.extendoffice.com/product/kutools-for-excel.html
- ASAP Utilities: https://www.asap-utilities.com/
- AbleBits Ultimate Suite: https://www.ablebits.com/excel-suite/
- SuperXLe: https://www.superxle.com/

### Microsoft 公式（VSTO / Office.js）
- VSTO ランタイム ライフサイクル: https://learn.microsoft.com/ja-jp/visualstudio/vsto/visual-studio-tools-for-office-runtime?view=vs-2022
- Office Add-ins 開発: https://learn.microsoft.com/ja-jp/office/dev/add-ins/develop/develop-overview
- VSTO → Office Add-in 移行チュートリアル: https://learn.microsoft.com/ja-jp/office/dev/add-ins/tutorials/migrate-vsto-to-office-add-in-shared-code-library-tutorial
- Microsoft Marketplace 収益化: https://learn.microsoft.com/ja-jp/partner-center/marketplace-offers/monetize-addins-through-microsoft-commercial-marketplace

### Excel-DNA 関連
- 公式サイト: https://excel-dna.net/
- GitHub: https://github.com/Excel-DNA/ExcelDna
- NuGet: https://www.nuget.org/packages/ExcelDna.AddIn/
- Google Group（XLL 難読化議論）: https://groups.google.com/g/exceldna/c/VIxwf8Il38M

### 業界動向・分析
- The Register「Microsoft が VSTO の .NET Core 化を拒否」（2021-06）: https://www.theregister.com/2021/06/07/microsoft_vsto/
- McKenna Consultants「Microsoft 365 Extensibility in 2026」: https://www.mckennaconsultants.com/microsoft-365-extensibility-in-2026-from-office-add-ins-to-intelligent-agents/
- McKenna Consultants「VSTO Outlook アドイン移行（2026年4月期限）」: https://www.mckennaconsultants.com/why-you-must-migrate-your-vsto-add-ins-before-april-2026/

### 個人開発・副業関連
- マネーフォワード「個人アプリ開発は儲からない？」: https://biz.moneyforward.com/tax_return/basic/81242/

### Excel 業務関連
- Neo's World「Excel で設計書作るのそんなに悪いことか？」: https://neos21.net/blog/2019/10/07-01.html
- Claude for Excel: https://support.claude.com/en/articles/12650343-use-claude-for-excel

---

## 関連文書

| 文書名 | 役割 |
|---|---|
| 市場調査レポート（本書） | 戦略判断の根拠 |
| RelaxTools_VSTO_機能比較表.md | 機能設計の根拠 |
| ADR_技術アーキテクチャ.md | 技術選定の根拠 |
| relaxtools-要件定義.md | 全体統合・実装着手前の最終文書 |

---

**[文書終わり]**
