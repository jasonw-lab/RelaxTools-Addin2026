# Architecture Decision Records (ADR)
# RelaxTools VSTO版 後継ツール

**プロジェクト**: RelaxTools 後継ツール（コードネーム未定）
**作成日**: 2026-05-07
**最終更新**: 2026-05-07
**作成者**: 個人開発者（副業）

---

## ADR インデックス

| # | タイトル | ステータス | 決定日 |
|---|---|---|---|
| ADR-001 | メインフレームワークの選定（Excel-DNA採用、VSTO不採用） | Accepted | 2026-05-07 |
| ADR-002 | 言語・ランタイムの選定（C# / .NET 8） | Accepted | 2026-05-07 |
| ADR-003 | クロスプラットフォーム対応の段階導入（Office.js を Phase 4） | Accepted | 2026-05-07 |
| ADR-004 | バックエンドアーキテクチャ（ASP.NET Core API on Azure） | Accepted | 2026-05-07 |
| ADR-005 | コード保護・配布戦略（ExcelDnaPack + 難読化 + EV署名） | Accepted | 2026-05-07 |
| ADR-006 | ライセンス認証方式（オンライン認証 + HWID紐付け） | Accepted | 2026-05-07 |
| ADR-007 | UI フレームワーク（Fluent Ribbon XML + WPF タスクペイン） | Accepted | 2026-05-07 |
| ADR-008 | プロジェクト構成（Free/Pro 共通コードベース＋機能フラグ） | Accepted | 2026-05-07 |
| ADR-009 | 自動テスト戦略（3 層モデル：xUnit Core / COM Interop 統合 / WinAppDriver UI） | Accepted | 2026-05-08 |

---

# ADR-001: メインフレームワークの選定

## ステータス
**Accepted** — 2026-05-07

## コンテキスト

RelaxTools-Addin の後継ツールを商用化（副業収益化）するにあたり、Excel アドインの実装フレームワークを選定する必要がある。要件は以下の通り。

- Windows デスクトップ Excel での深い統合（リボン、タスクペイン、セル操作、シェイプ操作、ファイル I/O）
- 副業として 3〜5 年継続可能な技術選定（Microsoft の戦略変更リスク最小化）
- 法人 IT 部門への配布が容易であること
- コード保護（逆コンパイル耐性）が可能であること
- 個人開発者 1 名で保守可能な開発体験

候補:
1. **C# VSTO**（Visual Studio Tools for Office）
2. **Excel-DNA**（OSS、.xll ベース）
3. **Office.js / Office Add-in**（Web技術、JavaScript/TypeScript）
4. **COM Add-in（IDTExtensibility2 Native）**
5. **VBA 継続**

## 決定

**Excel-DNA を Phase 1〜4 を通じてメインフレームワークとして採用する。**
**VSTO は採用しない。**
Office.js は Phase 4 で補助的に併用する（ADR-003 参照）。

## 根拠

### Microsoft の VSTO 戦略（決定的要因）
- 2021年6月、Microsoft が VSTO の .NET Core/.NET 5+ への移植を「行わない」と公式表明（The Register 報道）。
- VSTO ランタイムは .NET Framework 4.8 で凍結され、新規投資は停止。
- Microsoft Learn は「VSTO はクラウド・クロスプラットフォーム以前のレガシープラットフォーム」と明記、Office.js への移行を推奨。
- 2026年4月から新 Outlook for Windows がエンタープライズ既定化、VSTO/COM アドインは新 Outlook で非サポート。Excel への直接的影響は当面なくとも、Microsoft の方向性は明確。

### Excel-DNA の優位性
- VSTO とほぼ同等の Excel 操作能力（リボン、タスクペイン、Range、Shape、Workbook、外部 API）。「UDF 特化」という古い認識は誤り。
- .NET 8/9 を含む最新ランタイム対応。`Span<T>`、`System.Text.Json`、Native AOT、最新の Microsoft.Graph SDK 等が使用可能。
- `.xll` 単一ファイル配布が可能（ExcelDnaPack）。
- VSTO ランタイムのインストール不要、ClickOnce 不要。
- OSS（zlib ライセンス相当）で商用利用自由、Microsoft 戦略変更の影響を受けにくい。

### 配布コストの差（法人営業の決定要因）

| 項目 | VSTO | Excel-DNA |
|---|---|---|
| 必要ランタイム | VSTO Runtime + .NET Framework 4.8 | .NET Framework or .NET（exe 同梱可） |
| インストーラ | ClickOnce or MSI | フォルダコピー or 簡易インストーラ |
| 信頼発行元設定 | 必須 | 信頼できる場所への配置で代替可 |
| 法人 IT 依頼ステップ数 | 5〜7 ステップ | 2〜3 ステップ |

法人営業時、この差で導入可否が分かれる場面が多い。

### コード保護
- VSTO: ビルド成果物は素の `.dll`。dotPeek/ILSpy/ILDasm で即座に逆コンパイル可能。
- Excel-DNA: `ExcelDnaPack` で IL を packed `.xll` に埋め込む。さらに Eziriz .NET Reactor 等の難読化と組合せることで、実用的な逆コンパイル耐性を得られる。
- 「他人にコピーされたくない」という本件要件において、Excel-DNA の方が技術的に優位。

## 不採用の根拠

### VSTO 不採用
- Microsoft 戦略整合性の欠如（前述）。
- 配布コスト高、コード保護弱、.NET ランタイム制約。
- 副業として 3〜5 年継続を想定する場合、技術的負債を初日から抱え込むことになる。

### Office.js のみでの単独採用 不採用
- Excel デスクトップへの深い統合（高速 Range 操作、シェイプ詳細制御、ローカルファイル I/O、Grep）が制限される。
- WebView/Sandbox 環境のため、RelaxTools 級のローカル業務機能を完全再現困難。
- ただし将来性は高いため、Phase 4 で補助的に採用する（ADR-003）。

### COM Add-in (Native) 不採用
- C++/IDTExtensibility2 で実装する場合、開発コストが高く個人開発に不向き。
- Excel-DNA で得られる利益（モダン C#）を捨てるメリットがない。

### VBA 継続 不採用
- メンテナンス困難性が本プロジェクトの動機そのもの。
- 商用化・コード保護・大量行高速処理いずれも不適。
- ただし、ユーザー教育コンテンツや「VBA から VSTO への移行」訴求の参考実装としては有用。

## 結果（Consequences）

### Positive
- .NET 8 の最新エコシステムを全面活用可能（NuGet 最新パッケージ、AI 連携、Microsoft.Graph SDK 等）。
- 単一 `.xll` 配布により、法人営業の導入障壁が下がる。
- ExcelDnaPack + 難読化で実用的なコピー対策が可能。
- VSTO Runtime 関連のサポート問題（インストール失敗、バージョン競合）から解放される。

### Negative
- VSTO 経験者は知見の再学習が必要（Excel-DNA はコードファーストで Designer なし）。
- VSTO Runtime に依存した既存 OSS 資産（VSTO ContribやTaskPane Designer 等）は使えない。
- Excel-DNA の日本語ドキュメント・書籍は VSTO に比べて少ない（Google Group / GitHub Issues が一次情報源）。
- Excel-DNA は Microsoft 公式サポート対象外（ただし安定運用実績は十分）。

### Neutral / Mitigation
- VSTO と Office.js の共通コードライブラリ化（Microsoft Learn 公式チュートリアル）が将来必要になった場合、共通ロジックは ASP.NET Core API として切り出し済みの想定なので影響軽微。

---

# ADR-002: 言語・ランタイムの選定

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
ADR-001 で Excel-DNA 採用を決定。実装言語と .NET ランタイムバージョンを選定する。

候補:
1. C# / .NET 8 (LTS)
2. C# / .NET 9
3. C# / .NET Framework 4.8
4. F# / .NET 8
5. VB.NET / .NET Framework 4.8

## 決定

**C# / .NET 8 (LTS) をメインターゲットとする。**
.NET Framework 4.6.2+ への互換ビルドを副次的に提供する（Excel 2013/2016 旧環境向け）。

## 根拠

### .NET 8 (LTS) を選ぶ理由
- LTS（Long Term Support）で 2026 年 11 月までサポート。Phase 1〜2 の安定基盤として採用。
- Phase 3/4 開始前（2027年以降）に .NET 10 LTS（2025年11月リリース済、2028年11月までサポート）への移行を計画。
- Excel-DNA 1.9.0 が .NET 6/8 を正式サポート（ランタイム同梱・自己完結配布には別途検証が必要。参考: https://excel-dna.net/docs/guides-basic/dotnet-runtime-support）。
- `Span<T>` / `Memory<T>` による大量行高速処理（Pro 版の競争優位）。
- `System.Text.Json`、`HttpClient` の最新版で AI 連携 API（Claude/GPT）実装が堅牢。
- Native AOT は Excel-DNA アドイン本体（`.xll`）には適用困難（Excel プロセス内で .NET ランタイムをホストする構造のため）。CLI ツールや補助プロセスには適用候補。

### .NET Framework 4.6.2+ 互換ビルド併用
- 法人環境で Excel 2013/2016 + 古い Windows 10 上でも動作させる必要がある。
- マルチターゲット（`<TargetFrameworks>net8.0-windows;net462</TargetFrameworks>`）で 1 ソースから両ビルド出力。
- **配布成果物**: .NET 8 版と .NET Framework 版、それぞれ 32bit/64bit Excel 向けに個別の `.xll` を生成（計4ファイル）。インストーラまたは自動検出スクリプトで適切なバージョンを配置。参考: https://excel-dna.net/docs/guides-basic/installing-your-add-in/

### .NET 9 を選ばない理由
- STS（Standard Term Support）でサポートが 2027年5月に終了（24か月サポートに延長済みだが LTS ではない）。
- Phase 4 までの標準基盤としては LTS の安定性を優先。
- 参考: https://devblogs.microsoft.com/dotnet/dotnet-sts-releases-supported-for-24-months/

### F# / VB.NET を選ばない理由
- F#: 個人開発者の人材市場・将来の保守受託性が低い。Excel-DNA でも対応可だが採用メリットなし。
- VB.NET: VBA からの移行はしやすいが、モダン C# のエコシステム恩恵を捨てる必要なし。

## 結果

### Positive
- 最新 .NET の生産性とパフォーマンスを享受。
- 法人環境の主要構成（Windows 10/11 + Microsoft 365 Excel / Excel 2016/2019/2021、32bit/64bit）をカバー。ただし「99%」等の数値は .NET 8 ランタイム配布可否、管理者権限なしインストール、信頼済み場所ポリシー等の検証後に確定。

### Negative
- マルチターゲットビルドの CI 設定がやや複雑（4ファイル生成、署名、配布の自動化）。
- 古い環境のサポート工数が継続的に発生。
- 32bit Excel のメモリ制約（約1.5GB上限）を考慮した機能制限が必要な場合あり。

---

# ADR-003: クロスプラットフォーム対応の段階導入

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
Excel Online（ブラウザ版）、Excel for Mac、Excel for iPad へのリーチをいつ・どう実現するか決める必要がある。

候補:
1. Phase 1 から Office.js のみで実装（Excel-DNA を採用しない）
2. Phase 1 から Excel-DNA + Office.js のデュアルコードベース
3. Phase 1〜3 は Excel-DNA のみ、Phase 4 で Office.js を補助追加
4. クロスプラットフォーム対応を諦める

## 決定

**Phase 1〜3 は Excel-DNA のみ。Phase 4 で Office.js タスクペイン版を補助的に追加する（オプション 3）。**

## 根拠

### Phase 4 まで Office.js を保留する理由
- Phase 1〜3 のターゲット顧客（日本 SIer・製造業の Windows デスクトップ Excel ユーザー）は 95%+ が Windows 環境。クロスプラットフォーム対応の事業価値が Phase 3 までは低い。
- Office.js は Excel API 制約（Range 操作速度、シェイプ詳細制御、ローカル Grep 不可）により、RelaxTools 級の機能を完全再現できない。Phase 1〜3 のコア機能を Office.js で実装すると顧客満足度が下がる。
- デュアルコードベースは個人開発者 1 名の保守容量を超える。

### Phase 4 で Office.js を追加する理由
- Microsoft AppSource（Microsoft commercial marketplace）への Office Add-in 出展は Web Add-in（Office.js）形式が必要。Excel-DNA 版は AppSource 経由での配布対象外のため、自社サイト直販を継続。
- 法人エンタープライズ案件で「全社展開時に Mac ユーザーも含めたい」という要件が高頻度で発生。
- Excel Copilot/Agent との将来連携は Office.js 経路が必須。

### Phase 4 移行戦略
- 共通ロジックは ASP.NET Core API（ADR-004）として切り出し済みの前提。
- Office.js タスクペインは React + TypeScript + Fluent UI で実装し、API 経由でバックエンド機能を呼ぶ。
- Excel-DNA 版の機能の 30〜50% を Office.js に移植（Pro 機能は API 共通化で容易）。
- AppSource 出展は Office.js 版のみ、Excel-DNA 版は自社サイト直販継続。

## 結果

### Positive
- 短期は Windows 法人市場に集中、開発リソースを分散させない。
- 長期は Office.js 版で Mac/Web/AppSource 市場へ拡張余地。
- API 共通化により移行コストを最小化。

### Negative
- Phase 4 着手時に Office.js の学習コスト発生（React/TypeScript/Manifest.xml/Yeoman generator 等）。
- AppSource 審査プロセスは厳格で初回承認まで数か月かかる場合あり。

---

# ADR-004: バックエンドアーキテクチャ

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
ライセンス認証、クラウド TimeLeap、監査ログ、AI 機能、組織ルール配布など、Phase 3〜4 でクラウド機能が必要になる。バックエンド構成を決める必要がある。

候補:
1. ASP.NET Core API on Azure App Service
2. ASP.NET Core API on AWS Lambda + API Gateway
3. Cloudflare Workers + Workers KV/D1
4. Supabase (PostgreSQL + Auth + Storage)
5. Firebase
6. 自社サーバー（VPS）

## 決定

**Phase 1〜2: バックエンドなし（ローカル完結）。**
**Phase 3: ASP.NET Core Minimal API + Azure App Service (B1) + Azure SQL Database (Basic)。**
**Phase 4: 上記を Container Apps へ拡張、Azure Blob Storage / Azure Functions を追加。**

## 根拠

### Azure を選ぶ理由
- Excel-DNA / Office.js / Microsoft Graph すべて Microsoft エコシステム。Azure 一択で運用負荷最小化。
- Phase 4 で Office.js 版を AppSource に出展する場合、Azure Marketplace 統合が容易。ただし Excel-DNA 版は AppSource 対象外のため、Azure 課金統合は Office.js 版にのみ適用。
- 個人開発者でも月数千円から開始可能（App Service B1 = 約 ¥1,800/月、Azure SQL Basic = 約 ¥600/月）。

### Phase 0〜2 でバックエンドを持たない理由
- Phase 2 まではローカル完結機能のみ。サーバー稼働コスト（月数千円）を売上ゼロのまま負担すべきでない。
- **Phase 0〜2 のライセンス方式**: Free 版は認証なし。有料版テスト配布は署名済み設定ファイル（JSON + Ed25519 署名）で簡易的に管理。暗号化ライセンスファイル方式は Phase 3 以降に本格実装。
- Phase 3 着手時に SaaS バックエンドを構築。

### ASP.NET Core Minimal API を選ぶ理由
- C# / .NET 8 の知識をフロント（Excel-DNA）と完全共通化。
- Entity Framework Core で Azure SQL を扱える。
- Microsoft.Identity.Web で Microsoft 365 認証連携が標準実装。

### 候補不採用の理由
- AWS Lambda: Azure と比較して Microsoft エコシステム連携が弱い。
- Cloudflare Workers: 安価で魅力的だが、SaaS Offer 出展時の Azure 課金統合と相性が悪い。
- Supabase: 良い選択肢だが、AppSource 連携を見据えると Azure に集約した方がシンプル。
- Firebase: Google 寄り、本件用途で Azure を選ばない理由が乏しい。
- VPS: 運用負荷が個人開発者には重い。

## 結果

### Positive
- Microsoft エコシステム完全統合。
- 個人開発レベルのコストで開始可能。
- AppSource SaaS Offer への将来移行が容易。

### Negative
- Azure ロックイン。Phase 4 で課金が拡大した場合の代替検討が必要になる可能性。
- 個人開発者には Azure の運用設計が初学者には難しい（Application Insights、Key Vault、Managed Identity 等）。

### コスト試算
| Phase | 月額 | 内訳 |
|---|---|---|
| Phase 1〜2 | ¥0 | バックエンドなし |
| Phase 3 初期 | ¥5,000〜8,000 | App Service B1 (¥1,800) + Azure SQL Basic (¥600) + Storage (¥500) + Key Vault (¥300) + Application Insights (¥500〜) + 送信帯域 (¥200〜) |
| Phase 4 初期 | ¥15,000〜40,000 | 上記 + Container Apps (¥3,000〜) + Container Registry (¥600) + Log Analytics (¥1,000〜) + AI API 従量課金 (¥3,000〜) + バックアップ (¥500) |
| Phase 4 成長期 | ¥30,000〜100,000 | 法人席数・API呼出し量に応じてスケール |

**撤退基準**: Phase 3 で MRR ¥50,000 未達が 6か月継続の場合、App Service 継続 vs Functions 従量課金への切替えを検討。Container Apps 移行は MRR ¥200,000 以上で検討。

---

# ADR-005: コード保護・配布戦略

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
本プロジェクトの要件として「他人に同じアプリのコピーをさせたくない」が明示されている。Excel-DNA の `.xll` は CaioProiete 等のツールで unpack 可能であり、保護対策が必須。

## 決定

以下の 4 層防御を採用する:

1. **ExcelDnaPack** で `.dna` + 依存 DLL を `.xll` に packed
2. **Eziriz .NET Reactor** で IL 難読化（Anti-Reflection は Excel-DNA 非互換のため OFF）
3. **EV コードサイニング証明書**（DigiCert / SSL.com、年 ¥50,000〜100,000）で `.xll` 署名
4. **オンラインライセンス認証**（ADR-006）で「割れても業務で使えない」構造化

## 根拠

### 4 層防御の思想
- 単独防御は時間稼ぎにすぎず、最終的には突破される前提。
- 重要なのは「割っても業務で使えない」設計（クラウド機能必須化、組織監査ログ、サポート差別化）。
- 4 層を組合せることで、突破コスト > 不正利用ベネフィット の関係を維持。

### ExcelDnaPack
- 公式ツール、無料、Excel-DNA 配布物に標準同梱。
- IL を packed リソースとして埋込み、直接 dotPeek で開けない。
- 単一 `.xll` 配布で法人 IT への展開が容易（ADR-001 配布コスト議論と整合）。

### Eziriz .NET Reactor
- 年間 $200〜400、個人開発者でも負担可能。
- IL 難読化、文字列暗号化、リソース暗号化、ネイティブコード変換に対応。
- Excel-DNA Google Group の議論で Anti-Reflection Protection のみ非互換と判明済（OFF にすれば共存可）。
- 代替候補: ConfuserEx（無料、OSS）、Babel.NET。

### EV コードサイニング
- Windows SmartScreen の警告回避（法人 IT のセキュリティ要件）。
- 年 ¥50,000〜100,000 のコスト発生だが、法人営業必須。
- 通常の OV 証明書では SmartScreen の信用蓄積に時間がかかるため、初年度から EV 推奨。

### オンライン認証との組合せ
- 詳細は ADR-006。
- 「ローカルファイルだけ盗まれても業務で使えない」構造により、コピー対策の本質を達成。

## 結果

### Positive
- 個人開発者として実装可能な範囲で最大級のコピー対策。
- 法人 IT のセキュリティ要件（署名済みアドイン）をクリア。

### Negative
- EV 証明書年額コスト発生（最低 ¥50,000/年）。
- 難読化ツール年額コスト発生（$200〜400/年）。
- 初年度総コスト ¥80,000〜150,000 を売上ゼロから負担する必要。

### Mitigation
- Phase 1〜2（無料版のみ）の期間は EV 証明書なしで運用可（OV 証明書 ¥10,000/年で代替）。
- Phase 3 開始時に EV 証明書取得、難読化ツール導入。

---

# ADR-006: ライセンス認証方式

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
有料版（Phase 3 以降）でライセンス管理が必要。コピー対策の本質をなす（ADR-005）。

候補:
1. オフライン認証（ライセンスファイル + 公開鍵署名）
2. オンライン認証（毎回サーバー問合せ）
3. ハイブリッド（オンライン認証 + オフライン猶予期間）
4. SaaS 完全クラウド（ローカル機能なし）

## 決定

**ハイブリッド方式（オプション 3）を採用する:**

- 起動時にライセンスサーバーに問合せ（HWID + UserID + ライセンスキー）
- サーバーは有効期限とハッシュ署名を返す
- オフライン猶予期間 30 日（移動・出張・ネットワーク制限環境への配慮）
- 30 日経過後はオフライン時に Pro 機能ロック、Free 機能のみ動作

## 根拠

### オフライン認証単独 不採用
- ライセンスファイルが容易に複製・配布される。
- 失効・取消が困難。

### オンライン認証単独 不採用
- 法人ネットワーク（プロキシ・閉域網）でアクセス不可になるケース多発。
- 出張・移動中の利用者の体験が悪化。

### ハイブリッド方式の優位性
- Kutools / AbleBits / JetBrains 等の業界標準パターン。
- 30 日猶予はユーザー体験を損なわず、不正利用は十分抑止可能。
- **注意**: ライセンス取消・席数変更は「次回オンライン認証成功時」または「猶予期限後」に反映。完全なリアルタイム反映ではない。
- 法人向け緊急停止が必要な場合は猶予期間短縮（例: 7日）オプション、管理者による端末解除 API、プロキシ設定サポート、監査ログの反映遅延に関する SLA 明記を検討。

### HWID 紐付け
- Windows 端末の `MachineGuid`（HKLM\SOFTWARE\Microsoft\Cryptography）を SHA256 ハッシュ化して使用。
- **制限事項**: 法人のマスターイメージ複製、VDI 環境、端末再キッティングで HWID が重複・変更する場合あり。以下の対策を実装:
  - 端末解除フロー（ユーザーセルフサービスまたは管理者 API）
  - VDI 例外ルール（永続 VDI は通常扱い、非永続 VDI は別識別子または席数ベース）
  - プライバシーポリシーで端末識別子の取扱い・同意を明記
- 1 ライセンス = 1 端末を基本とし、買い切り版は 2 端末まで許可（自宅 + 会社想定）。
- 法人サブスクは席数で柔軟に管理。

### 技術スタック
- フロント: Excel-DNA から `HttpClient` で REST API 呼出し。
- バックエンド: ASP.NET Core Minimal API + Azure SQL（ADR-004）。
- **暗号 API と .NET Framework 4.6.2 互換性**:
  - Ed25519 / AES-256-GCM は .NET Framework 4.6.2 標準 API では未サポート。
  - 実装方針: `libsodium`（libsodium-net）または `Bouncy Castle` を NuGet 導入。Windows CNG 呼出しも候補だが FIPS モード・後方互換に注意。
  - 鍵ローテーション: 年次で公開鍵更新、旧鍵は移行期間中併用。
- 署名: Ed25519 デジタル署名、公開鍵をアドイン側に埋込み。
- ライセンスファイル: AES-256-GCM 暗号化、ローカル `%AppData%\<AppName>\license.dat` に保存。

## 結果

### Positive
- 業界標準パターンで信頼性高い。
- 法人席管理の柔軟性確保。
- 取消・更新・席数変更がリアルタイム可能。

### Negative
- バックエンド稼働コスト発生（Phase 3 から）。
- ライセンスサーバー障害時の影響（30 日猶予で緩和済）。
- 実装複雑度が上がる（暗号、HWID、署名検証）。

---

# ADR-007: UI フレームワーク

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
Excel-DNA でリボン UI とカスタムタスクペインを実装する技術選定。

## 決定

- **リボン UI**: Excel-DNA 標準の Fluent Ribbon（CustomUI XML）
- **カスタムタスクペイン**: WPF（XAML + MVVM、CommunityToolkit.Mvvm）
- **Phase 4 の Office.js 版**: React + TypeScript + Fluent UI v9

## 根拠

### Fluent Ribbon XML
- Excel-DNA 標準サポート。
- Excel ネイティブと完全統合された見た目。
- XML 静的記述で保守性高い。

### WPF タスクペイン
- Windows Forms より UI 表現力高い、Hi-DPI 対応自動。
- MVVM パターンで保守性向上。
- Fluent UI 風カスタムテーマ適用可（ModernWpfUI 等）。
- **技術検証項目（Phase 1 初期スパイクで実施）**:
  - Excel-DNA + .NET 8 + WPF + COM interop の組合せ動作確認
  - `net462` と `net8.0-windows` の TFM 分岐による WPF 参照の違い
  - ElementHost / WinForms コンテナ経由での WPF ホスト vs CustomTaskPane 直接統合
  - Excel の DPI スケーリング（Per-Monitor DPI Aware）との整合性
  - 複数ウィンドウ（複数ブック開いた状態）でのタスクペイン動作
  - Excel クラッシュ時のプロセス分離・リカバリ

### Office.js 版で React + Fluent UI v9
- Microsoft 公式推奨スタック。
- Yeoman generator (`yo office`) で標準テンプレート生成。
- AppSource 審査でデザインガイドライン適合が容易。

## 結果

### Positive
- Phase 1〜4 を通じて UI 関連の主要技術を 2 つ（WPF, React）に絞れる。
- Microsoft Fluent デザイン言語で統一感確保。

### Negative
- WPF と React で UI ロジックの一部が重複実装になる（Phase 4 以降）。
- 個人開発者にとって両方の習熟コスト。

---

# ADR-008: プロジェクト構成

## ステータス
**Accepted** — 2026-05-07

## コンテキスト
Free 版と Pro 版を同一コードベースから配布する戦略を採る（メンテナンスコスト削減のため）。

## 決定

以下の 7 プロジェクト構成を採用:

```
RelaxTools.sln
├── src/
│   ├── RelaxTools.Core/             [.NET 8 + .NET 4.6.2 multi-target]
│   │   └── 共通ロジック、ユーティリティ、機能フラグ判定
│   ├── RelaxTools.Free/             [.NET 8 + .NET 4.6.2]
│   │   └── 無料版機能（Phase 1〜2 機能群）
│   ├── RelaxTools.Pro/              [.NET 8 + .NET 4.6.2]
│   │   └── 有料版機能（Phase 3〜4 機能群）
│   ├── RelaxTools.License/          [.NET 8 + .NET 4.6.2]
│   │   └── ライセンス認証・HWID・暗号化
│   ├── RelaxTools.Cloud/            [.NET 8 + .NET 4.6.2]
│   │   └── クラウド連携（Azure API クライアント、Phase 3〜）
│   ├── RelaxTools.Addin/            [.NET 8 + .NET 4.6.2]
│   │   └── Excel-DNA エントリポイント、リボン定義、起動処理
│   └── RelaxTools.UI/               [.NET 8 + .NET 4.6.2]
│       └── WPF タスクペイン、共通ダイアログ
├── tests/
│   ├── RelaxTools.Core.Tests/
│   ├── RelaxTools.Free.Tests/
│   └── RelaxTools.Pro.Tests/
├── backend/                          [Phase 3 以降]
│   ├── RelaxTools.Api/              [ASP.NET Core 8]
│   └── RelaxTools.Api.Tests/
├── officejs/                         [Phase 4 以降]
│   └── RelaxTools.Web/              [React + TypeScript + Vite]
└── tools/
    ├── pack.ps1                     [ExcelDnaPack 実行]
    ├── obfuscate.ps1                [.NET Reactor 実行]
    └── sign.ps1                     [EV 署名実行]
```

## 根拠

### 機能フラグ方式の採用
- 同一バイナリ配布で Free/Pro を切り替え（ライセンス認証結果で機能解放）。
- 起動時に `LicenseService.GetTier()` を呼び、Pro 機能はライセンス検証通過後のみ表示・実行。
- メリット: ビルド成果物が 1 種類、配布チャネル単純化。
- **依存関係の設計**:
  - `RelaxTools.Pro` は遅延ロード（`Assembly.LoadFrom` または MEF/プラグイン方式）で、Free 実行時にはロードしない。
  - `RelaxTools.Cloud` のネットワーク呼出しはライセンス未成立時に完全抑止（起動時の疎通チェックも Pro/Enterprise のみ）。
  - Pro 機能の UI（リボンボタン、タスクペイン項目）はライセンス未成立時に非表示または無効化。
- **コピー対策の現実的評価**:
  - ADR-005 の難読化は解析コストを上げるが、機能フラグ解除や API 呼出し改変のリスクは残る。
  - **対策**: Pro 価値の中核をサーバー側に配置（静的チェックルール配布、監査ログ、AI 機能、クラウド TimeLeap）。ローカルに渡す Pro ロジックは最小化。
  - ローカル完結の Pro 機能（高度な書式変換等）は難読化 + ライセンス検証の二重防御で許容。

### マルチターゲット
- ADR-002 の決定に従い `.NET 8` と `.NET Framework 4.6.2` の両方をサポート。
- `<TargetFrameworks>net8.0;net462</TargetFrameworks>` で 1 ソース両ビルド。

### バックエンドとフロントエンドの分離
- `backend/` と `officejs/` を別ソリューションとして独立管理。
- Phase 3 までは `src/` のみ管理。

## 結果

### Positive
- 単一コードベースで Free/Pro 両方をリリース可能。
- 個人開発者 1 名の保守容量に収まる。
- Phase 進行に応じてプロジェクトを段階追加。

### Negative
- 機能フラグの判定漏れ（Pro 機能が Free で動いてしまう）に注意が必要。
- マルチターゲットの CI ビルド時間がやや長い。

### Mitigation
- 単体テストで Pro 機能の Free 環境呼出時 NotSupportedException を検証。
- 機能フラグは `[ProFeature]` 属性で明示し、Roslyn Analyzer でコンパイル時チェック。

---

## 統合ビュー: アーキテクチャ全体図

```
┌─────────────────────────────────────────────────────────────────┐
│                  ユーザー（Excel デスクトップ）                  │
└────────────────────────┬────────────────────────────────────────┘
                         │
         ┌───────────────▼──────────────────┐
         │      RelaxTools.xll (packed)     │
         │  ┌──────────────────────────┐    │
         │  │ Addin (Excel-DNA Entry)  │    │
         │  └──────┬─────────┬─────────┘    │
         │  ┌──────▼──┐  ┌──▼──────┐        │
         │  │  Free   │  │   Pro   │        │
         │  │ Module  │  │ Module  │        │
         │  └──────┬──┘  └──┬──────┘        │
         │  ┌──────▼────────▼────────┐      │
         │  │      Core / UI         │      │
         │  └────┬───────────┬───────┘      │
         │  ┌────▼───┐  ┌────▼────┐         │
         │  │License │  │ Cloud   │         │
         │  │Service │  │ Client  │         │
         │  └────┬───┘  └────┬────┘         │
         └───────┼───────────┼──────────────┘
                 │           │
                 │  HTTPS    │  HTTPS
                 │           │
         ┌───────▼───────────▼──────────────┐  [Phase 3 以降]
         │   ASP.NET Core 8 Minimal API     │
         │   on Azure App Service (B1)      │
         │  ┌────────┐ ┌────────┐ ┌──────┐  │
         │  │License │ │TimeLeap│ │Audit │  │
         │  │  Auth  │ │  Sync  │ │ Log  │  │
         │  └────────┘ └────────┘ └──────┘  │
         └────┬─────────────────────────────┘
              │
         ┌────▼──────────────┐  ┌──────────────┐
         │ Azure SQL (Basic) │  │ Azure Blob   │
         │  - Licenses       │  │  - TimeLeap  │
         │  - Users          │  │    archives  │
         │  - Audit Logs     │  └──────────────┘
         └───────────────────┘

         [Phase 4 で追加] ─────────────────────┐
         ┌──────────────────────────────────┐  │
         │  Office.js Task Pane             │  │
         │  (React + TypeScript + Fluent)   │  │
         │  → AppSource SaaS Offer          │  │
         └──────────┬───────────────────────┘  │
                    │ 同じ API を呼出           │
                    └──────────────────────────┘
```

---

# ADR-009: 自動テスト戦略（3 層モデル）

## ステータス
**Accepted** — 2026-05-08

## コンテキスト

ADR-001（Excel-DNA 採用）と CLAUDE.md「機能スケルトン規約」により、本プロジェクトのテスト容易性は次の制約を受ける。

- **Excel COM オブジェクト（Application/Workbook/Range/Shapes）は実質モック不可能**
  Interop 型は巨大で動的なメンバが多く、`Moq` での疑似化はメンテ負荷が現実離れする。CLAUDE.md でも「ロジックは Core に切り出して Command は薄ラッパに」と明記済。
- **Excel-DNA は `.xll` を Excel.exe にロードする実行モデル**
  「リボンを押した時に正しく動くか」は Excel プロセスを起動しない限り検証できない。
- **Phase 0 は 80h 予算 + 撤退判定が最優先**
  テスト基盤に過剰投資すると本来検証したい「7 機能を MVP で動かす」に時間が足りなくなる。
- **要件定義 §7.6: コアロジックの xUnit カバレッジ 70% 以上、§7.1 起動 1 秒以内 / 機能呼出 500ms 以内、§7.5 Excel 2016〜365 / Win10/11 / x86/x64 互換** — テストで担保すべき非機能項目が明確に存在する。
- **Phase 3 から商用配布 + Phase 4 で AppSource 出展** — 商用品質を担保する自動回帰テストが Phase 1〜2 で必要。

候補となる E2E / 自動化テスト技術:

1. **xUnit + Pure C# Core**（Excel COM 非依存、現状の `A1SaveCoreTests` 路線）
2. **Microsoft.Office.Interop.Excel + xUnit**（Excel.exe を起動し COM 経由で Command を駆動）
3. **WinAppDriver + Appium.WebDriver**（Windows UI Automation 経由でリボン実クリック）
4. **FlaUI / UIAutomation 直叩き**（WinAppDriver と同等の UIA、ただし WebDriver プロトコルなし）
5. **Microsoft UI Automation (UIA) + Pywinauto**（Python 系、混在は避けたい）
6. **Playwright / Selenium**（Web 技術、Excel デスクトップ非対応）
7. **Office.js 自動化テスト**（Phase 4 範囲、Phase 0〜3 では適用外）
8. **完全手動チェックリストのみ**

## 決定

**3 層テストモデルを採用する。**

| 層 | 何をテストするか | ツール | 導入 Phase | 必須/任意 |
|---|---|---|---|---|
| **L1: ユニット (Core)** | Excel 非依存の純粋ロジック（文字種変換境界、段落番号生成、シート選別、ライセンス判定 等） | xUnit + .NET 8 | Phase 0 から | **必須** |
| **L2: 統合 (Command + 実 Excel)** | Excel.exe を起動し、Excel COM 経由で Command を呼び、Workbook 状態を assert | xUnit + `Microsoft.Office.Interop.Excel` + テスト用 `.xlsx` フィクスチャ | **Phase 1 から** | **必須** |
| **L3: UI E2E (リボン経由)** | リボンボタン実クリック → 機能発火 → 結果検証。Pro 差別化機能（Grep / 差分比較）と回帰防止 | WinAppDriver + Appium.WebDriver (.NET) | **Phase 2 から、Pro 主要 5 機能のみ** | 任意（重要回帰のみ） |

**Phase 0 での扱い**: L1 のみ自動化、L2/L3 は **手動スモークテスト チェックリスト**で代替する（80h 予算保護）。詳細は `docs/feature/relaxtools-テスト戦略.md` を参照。

**明示的に不採用とするもの**:
- L2 で Excel COM をモックするアプローチ（メンテ不可能）
- WinAppDriver の Phase 0 導入（後述）
- Playwright / Selenium（デスクトップ Excel 非対応）
- Pywinauto（言語混在で CI 設計が複雑化）

## 根拠

### なぜ 3 層に分けるか
- **Core (L1) は超高速で全機能カバー可能** — Excel 起動なし、CI 実行 5 秒以内、PR ごとに全件回す。
- **Interop (L2) は Excel の挙動の真実を捕まえる唯一の現実的手段** — `XlSheetVisibility.xlSheetVisible` の意味、`ProtectContents` の挙動、`Workbook.Save()` のダイアログ、ズーム保存の永続化など、ドキュメントだけでは保証できない仕様を実機検証する。
- **WinAppDriver (L3) はリボン XML / `onAction` 配線の回帰防止だけに使う** — テストの目的を「リボンクリックでハンドラが起動するか」に限定すれば、UIA Element の壊れやすさをテスト対象 5 ボタン程度に閉じ込められる。

### なぜ L2 は Phase 1 からか
Phase 0 の 80h は「7 機能を最低限動かす」のが目的で、ロードマップ末尾に「バグ修正 + 統合テスト + 撤退判定 8h」しか取れていない。L2 を Phase 0 に入れると 12h 以上消費し、撤退判定材料の収集が不十分になる。

ただし **Phase 1 で先送りすると配布版に Excel 実機の挙動差分（Excel 2016 / 2019 / 365、x86/x64）が紛れ込むリスクが急増**するため、Phase 1 スプリント 1 の最初のタスクに固定する。

### なぜ WinAppDriver を Phase 2 開始まで遅らせるか
- WinAppDriver は v1.2.1 (2018) 以降 Microsoft からの公式更新が事実上停止。コミュニティ Fork (`Project-A11y/WinAppDriver` 等) で延命中。
- Excel 2019/365 のリボンは UIA Tree が深く、`AutomationId` がローカライズの影響を受ける（日本語/英語環境で別 ID）。
- リボンクリックの UI テストは「壊れやすい・直すコストが高い」のが業界の共通認識。Pro 主要機能の回帰防止に範囲を絞れば費用対効果が出るが、Phase 0/1 の MVP/Free 機能で広範に書くと負債化する。
- 代替として Phase 1 では `MyRibbon.OnAction` を直接呼ぶ「**疑似 UI テスト**」を L2 に含める（リボン XML パースは別途検証）。

### なぜ手動チェックリスト併用か
- §7.5 Excel 互換性要件は CI ではカバーしきれない（CI Windows runner には Excel 365 が固定でしか入らない）。リリース前に開発者が複数 Excel バージョンで実機確認するゲートが必須。
- §7.3 ユーザビリティ要件（リボン表示見栄え、エラーメッセージの分かりやすさ）は自動化に向かない領域。

## 不採用の根拠

### Excel COM をモックするアプローチ 不採用
- `Excel.Application` は数千メンバ、`dynamic` 連鎖で `Moq` の Setup が爆発する。
- 「モックが通って実機で落ちる」がほぼ確実に発生する（テストの意義喪失）。
- CLAUDE.md の Command/Core 分離規約は「モックを書かない」前提の設計判断と整合する。

### WinAppDriver の Phase 0 導入 不採用
- 80h 予算で Pro 機能はそもそも実装されない（MVP は Free 7 機能のみ）。L3 でカバーする対象が存在しない。
- リボン UI 変更（ボタン追加 / グループ再編）が頻発する Phase 0〜1 で UIA テストを書くと壊しっぱなしになる。
- Phase 2 で Pro 機能群と Pro/Free 切替ロジックが固まってから書くのが投資効率最良。

### Playwright / Selenium 不採用
- 両者ともデスクトップ Excel をドライブできない（Office.js のタスクペインのみ可能）。
- Phase 4 の Office.js 出展時点で Playwright 採用を再評価する（その時点で別 ADR を切る）。

### 完全手動のみ 不採用
- Phase 3 商用配布以降、月次パッチで 7 → 30 → 50 機能と増えていく見込み。手動回帰は破綻する。
- 要件 §7.6「CI/CD で自動ビルド・テスト・パッケージング」と矛盾する。

### `Microsoft.Office.Interop.Excel` を使わず Open XML SDK で `.xlsx` 検証 不採用
- 「ファイルが保存されたか」は検証できるが、「ズーム 100%・標準ビュー・最初のシートアクティブ」は Excel が開いた状態でないと検証できない。
- A1 保存・十字カーソル・認め印・段落番号など MVP 7 機能の大半が「実 Excel の状態」を検証対象にしている。

## 結果（Consequences）

### Positive
- Phase 0 は L1 のみで 80h 予算を守れる（既存 `A1SaveCoreTests` 路線の継続）。
- Phase 1 で L2 を導入すれば、Excel バージョン依存バグを早期発見でき、Phase 3 の法人配布リスクが低減。
- L3 を Pro 主要機能に絞ることで、UIA テストの壊れやすさを実害の少ない範囲に閉じ込めできる。
- カバレッジ 70%（§7.6）は L1 のみで十分達成可能（Core は Pure C#）。

### Negative
- L2 導入時に CI Windows runner で Excel をライセンス込みで動かす必要があり、`microsoft/setup-msbuild` だけでは足りず **GitHub-hosted ランナー上で Excel を別途インストール / セルフホストランナー検討**が発生する。
- Phase 0 の手動スモークテストは開発者 1 名の主観に依存する（撤退判定の客観性低下）。これは「チェックリストの DoD 化」で部分緩和。
- Interop アセンブリ参照は Office バージョン依存があり、テストプロジェクト側で `EmbedInteropTypes=true` 設定が必要。

### Neutral / Mitigation
- L2 で使うテスト用 `.xlsx` フィクスチャは `tests/fixtures/` に置き、Git LFS は当面使わない（小サイズで十分）。
- Excel プロセス残留対策として、テスト基底クラス `ExcelInteropFixture` で `Application.Quit()` + `Marshal.FinalReleaseComObject` を確実に呼ぶ。
- WinAppDriver が将来動かなくなるリスクは、L3 の対象を 5 機能以内に閉じることで切替コスト（FlaUI への移行 1〜2 日）を許容範囲に抑える。
- L1 と L2 の責務分担は『**Core で書ける検証は L2 に書かない**』を原則とする（重複防止）。

---

## ADR メンテナンスポリシー

- 重要な技術選定変更が発生した場合、新しい ADR を追加し、関連する既存 ADR のステータスを `Superseded by ADR-XXX` に変更する。
- 既存 ADR の本文は原則修正しない（履歴として保持）。
- 四半期ごとに「Microsoft の Excel/Office 戦略変更」を確認し、必要に応じて ADR-001（VSTO 不採用）、ADR-003（Office.js 段階導入）を再評価する。
- AI 機能（Copilot、Agent 365）の進化動向は ADR の前提を覆す可能性があるため、特に注意。

## 参考資料

- Microsoft Learn: VSTO Runtime Lifecycle (2025-05 更新)
- Microsoft Learn: Office Add-ins documentation
- Microsoft Learn: Migrate VSTO Add-ins to Office Add-ins (Shared Code Library Tutorial)
- The Register (2021-06-07): Microsoft flips request to port VSTO to .NET Core from 'Sure' to 'No'
- McKenna Consultants: Microsoft 365 Extensibility in 2026
- Excel-DNA 公式ドキュメント (excel-dna.net)
- ExcelDna.AddIn NuGet 1.9.0
- 前回調査レポート「RelaxTools-Addin 後継ツール VSTO 化と副業収益化の市場調査」(2026-05-07)
