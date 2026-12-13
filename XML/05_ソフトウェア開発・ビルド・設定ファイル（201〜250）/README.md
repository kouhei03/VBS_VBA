# 05_ソフトウェア開発・ビルド・設定ファイル（201〜250） 設計・実行ガイド

## 概要

このディレクトリは「05_ソフトウェア開発・ビルド・設定ファイル（201〜250）」に分類されるXMLサンプルの設計領域です。各サブディレクトリは番号付きの個別サービスを表し、`item.xml` と一部の専用 `rss.xml` に構造化データを格納します。

- 対象項目数: 50
- XMLファイル数: 50
- 初番: `201_JavaビルドツールApache Mavenのプロジェクト設定ファイル（-pom.xml-）`
- 終番: `250_データベースマイグレーションツール（Liquibase）の変更セット定義（-changelog.xml-）`

## ディレクトリ設計

```text
05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/
├── read_xml.sh          カテゴリ全体または指定ファイルを実行
├── README.md            この設計・実行ガイド
└── [番号]_サービス名/
    ├── .gitkeep         ディレクトリ管理用
    ├── item.xml         サービスに対応した主XML
    └── rss.xml          RSS項目など専用XML（該当時のみ）
```

## 実行方法

リポジトリルートから実行します。

```bash
./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh
```

JSON形式で出力します。

```bash
./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh --format json
```

特定要素を抽出します。

```bash
./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh --tag title --tag endpoint
```

個別XMLを指定します。リポジトリルートからの相対パス、またはカテゴリ内の相対パスを指定できます。

```bash
./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh "XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/201_JavaビルドツールApache Mavenのプロジェクト設定ファイル（-pom.xml-）/item.xml" 2>/dev/null || true
./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh "201_JavaビルドツールApache Mavenのプロジェクト設定ファイル（-pom.xml-）/item.xml"
```

## 出力仕様

- 引数なし: このカテゴリ配下の全 `item.xml` と専用 `rss.xml` を読み込みます。
- `--format json`: 各XMLの全要素ツリーとエラー情報をJSONで出力します。
- `--format summary`: タイトル、分類、ステータス、エンドポイントの概要を出力します。既定形式です。
- `--tag 要素名`: 指定した要素名のテキストと属性を抽出します。複数指定できます。
- 個別パス指定: 指定したXMLだけを読み込みます。

## XML編集ルール

1. XML宣言は先頭に置きます。
2. 日本語を含む文字列はUTF-8で保存します。
3. ルート要素はカテゴリ内のサービスタイプに合わせます。
4. エンドポイント、ID、日時、属性値は実環境用に置換します。
5. XMLコメントには使用方法、概要、入力、出力、カスタマイズ内容を記載します。

## 構成一覧

- `201_JavaビルドツールApache Mavenのプロジェクト設定ファイル（-pom.xml-）`
- `202_Apache Antのビルドスクリプト（-build.xml-）`
- `203_.NET - C# - Visual Studioのプロジェクトファイル（-.csproj-, -.vbproj-, -.vcxproj-）`
- `204_MSBuildのビルド定義・ターゲットファイル（-.targets-, -.props-）`
- `205_Androidアプリのアプリ構成・権限・画面定義ファイル（-AndroidManifest.xml-）`
- `206_AndroidアプリのUIレイアウト・リソース定義XML（-activity_main.xml-, -strings.xml-, -colors.xml-）`
- `207_Androidのベクターアイコン定義（VectorDrawable XML）`
- `208_Javaサーブレット・Jakarta EEのデプロイメント記述子（-web.xml-）`
- `209_Spring Framework（レガシー／XMLベース構成）のBean定義ファイル（-applicationContext.xml-）`
- `210_MyBatis（Java SQLマッパー）のSQL文・結果マッピング定義XML`
- `211_Hibernate（Java ORM）のエンティティマッピング定義（-.hbm.xml-）`
- `212_Log4j 2 - Logback（Javaロギングライブラリ）のログ出力設定ファイル（-log4j2.xml-, -logback.xml-）`
- `213_.NET Framework - ASP.NETのアプリケーション構成ファイル（-Web.config-, -App.config-）`
- `214_NuGetパッケージのメタデータ定義ファイル（-.nuspec-）`
- `215_Eclipse IDEのプロジェクト設定（-.project-, -.classpath-）やコードフォーマッタ設定XML`
- `216_IntelliJ IDEA - JetBrains IDEのプロジェクト・実行構成・コードスタイルXML（-.idea--.xml-）`
- `217_Visual Studio Codeの拡張機能マニフェストの一部や言語文法定義（TextMate -.tmLanguage- Plist XML）`
- `218_Xcode - iOS・macOSアプリのインターフェース定義（Storyboard - XIB XML）`
- `219_macOS - iOSアプリの情報プロパティリスト（-Info.plist- XML形式）`
- `220_Windowsアプリ（WPF - UWP - WinUI - MAUI）のUIマークアップ言語XAML`
- `221_Adobe Flex - Apache RoyaleのUI定義言語MXML`
- `222_QtフレームワークのUIデザイナーファイル（-.ui- XML）とリソースファイル（-.qrc-）`
- `223_GTK（Linuxデスクトップアプリ）のUI定義ファイル（Glade - GtkBuilder XML）`
- `224_Electron - Windowsインストーラー（WiX Toolset）のセットアップ定義XML（-.wxs-）`
- `225_macOSインストーラーパッケージのディストリビューション定義XML`
- `226_Jenkinsのジョブ設定ファイル（-config.xml-）およびプラグイン設定XML`
- `227_JUnit - NUnit - xUnit等のテストフレームワークが出力するテスト結果レポートXML`
- `228_JaCoCo - Cobertura等のコードカバレッジ計測結果レポートXML`
- `229_SonarQube - Checkstyle - PMD - SpotBugs等の静的コード解析結果・ルール定義XML`
- `230_Doxygen - Sandcastle等のソースコードドキュメント生成用設定・出力XML`
- `231_C#のXMLドキュメントコメント（---- -summary--）から生成されるAPIリファレンスXML`
- `232_Gitのツール連携や一部のCIパイプライン（Azure DevOps - TeamCity等）のレガシー構成XML`
- `233_Apache HTTP Serverの一部モジュール設定やTomcatのサーバー設定（-server.xml-, -context.xml-）`
- `234_WildFly - JBoss - WebLogic - WebSphere等のJavaアプリケーションサーバー設定XML`
- `235_ActiveMQ - RabbitMQ - Kafka連携コネクタの一部設定XML`
- `236_Apache Camelのルーティング定義（Spring XML - Blueprint XML）`
- `237_MuleSoft（Mule ESB）のインテグレーションフロー定義XML`
- `238_Talend - Pentaho等のETLツールにおけるデータ変換ジョブ定義XML`
- `239_Informatica PowerCenterのワークフロー・マッピングエクスポートXML`
- `240_SSIS（SQL Server Integration Services）のETLパッケージファイル（-.dtsx- XML）`
- `241_SSRS（SQL Server Reporting Services）のレポート定義ファイル（-.rdl- XML）`
- `242_SalesforceのメタデータAPI（オブジェクト・項目・フロー・権限セット定義XML）`
- `243_ServiceNowのアップデートセット（構成変更パッケージ）エクスポートXML`
- `244_SAP ABAP - UI5（SAPUI5のXML View）の画面定義・データ連携IDoc XML`
- `245_Oracle BI - Siebel - PeopleSoft等のエンタープライズ製品構成メタデータXML`
- `246_Robot Framework（テスト自動化）の実行結果出力（-output.xml-）`
- `247_JMeter（負荷テストツール）のテスト計画ファイル（-.jmx- XML）および結果出力（-.jtl-）`
- `248_SoapUI - ReadyAPIのAPIテストプロジェクト・モックサービス定義XML`
- `249_Swagger - WADL（Web Application Description Language）によるAPI記述XML`
- `250_データベースマイグレーションツール（Liquibase）の変更セット定義（-changelog.xml-）`
