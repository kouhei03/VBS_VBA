# Web・API・フィード・メタデータ XMLサンプル

このディレクトリ配下の各サンプルXMLを、Go・Python・JavaScriptで読み込む例です。

## Python

```bash
python3 XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.py
python3 XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.py --format json
python3 XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.py --tag title --tag endpoint
python3 XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.py "XML/01_Web・API・フィード・メタデータ（1〜50）/005_Webサービス（SOAP）の仕様・エンドポイント・入出力型を定義するWSDLファイル/item.xml"
```

## Node.js

```bash
node XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.js
node XML/01_Web・API・フィード・メタデータ（1〜50）/read_xml.js "XML/01_Web・API・フィード・メタデータ（1〜50）/001_ブログやニュースサイトの更新情報を配信するRSSフィード（RSS 2.0）/rss.xml"
```

## Go

```bash
cd XML/01_Web・API・フィード・メタデータ（1〜50）
go run read_xml.go
go run read_xml.go "./005_Webサービス（SOAP）の仕様・エンドポイント・入出力型を定義するWSDLファイル/item.xml"
```

引数を省略した場合は、このカテゴリ配下にある全ての `item.xml` と `rss.xml` を読み込みます。
