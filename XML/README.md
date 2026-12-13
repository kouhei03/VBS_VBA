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
