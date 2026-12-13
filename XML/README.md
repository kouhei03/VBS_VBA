# XMLサンプル読み込みツール

`/workspaces/VBS_VBA/XML` 配下の全カテゴリ・全サンプルXMLを、Go・Python・JavaScriptで読み込む例です。

## シェル（推奨）

```bash
./XML/read_xml.sh
./XML/read_xml.sh --format json
./XML/read_xml.sh --tag title --tag endpoint
./XML/read_xml.sh "XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション/item.xml"
```

引数を省略した場合は、全カテゴリのXMLを読み込みます。相対パスはリポジトリ基準で解決します。

## Python

```bash
python3 XML/read_xml.py
python3 XML/read_xml.py --format json
python3 XML/read_xml.py --tag title --tag endpoint
python3 XML/read_xml.py "XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション/item.xml"
```

## Node.js

```bash
node XML/read_xml.js
node XML/read_xml.js "XML/01_Web・API・フィード・メタデータ（1〜50）/001_ブログやニュースサイトの更新情報を配信するRSSフィード（RSS 2.0）/rss.xml"
```

## Go

```bash
cd XML
go run read_xml.go
go run read_xml.go "./02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション/item.xml"
```

引数を省略した場合は、`XML` 配下にある全ての `item.xml` と `rss.xml` を読み込みます。

## カテゴリ別実行

各カテゴリで `./read_xml.sh` を実行できます。引数なしはそのカテゴリの全XML、引数ありは指定XMLだけを読み込みます。

| カテゴリ | 実行コマンド |
|---|---|
| 01 Web・API・フィード | `./XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.sh` |
| 02 認証・セキュリティ | `./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh` |
| 03 文書・オフィス | `./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh` |
| 04 金融・決済 | `./XML/04_金融・会計・税務・決済（151〜200）/read_xml.sh` |
| 05 開発・ビルド | `./XML/05_ソフトウェア開発・ビルド・設定ファイル（201〜250）/read_xml.sh` |
| 06 医療・ライフサイエンス | `./XML/06_医療・ヘルスケア・ライフサイエンス（251〜300）/read_xml.sh` |
| 07 グラフィック・GIS | `./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh` |
| 08 流通・製造 | `./XML/08_流通・小売・物流・製造・EC（351〜400）/read_xml.sh` |
| 09 行政・公共・エンタメ | `./XML/09_行政・公共・交通・旅行・エンタメ・その他（401〜500）/read_xml.sh` |
