# 07_グラフィック・3D・地図・GIS・CAD（301〜350） 設計・実行ガイド

## 概要

このディレクトリは「07_グラフィック・3D・地図・GIS・CAD（301〜350）」に分類されるXMLサンプルの設計領域です。各サブディレクトリは番号付きの個別サービスを表し、`item.xml` と一部の専用 `rss.xml` に構造化データを格納します。

- 対象項目数: 50
- XMLファイル数: 50
- 初番: `301_Webサイトやアイコンで使われるベクター画像フォーマットSVG（Scalable Vector Graphics）`
- 終番: `350_3Dアニメーション・映像制作（VFX）のシーン構成・カメラトラック交換XML`

## ディレクトリ設計

```text
07_グラフィック・3D・地図・GIS・CAD（301〜350）/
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
./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh
```

JSON形式で出力します。

```bash
./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh --format json
```

特定要素を抽出します。

```bash
./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh --tag title --tag endpoint
```

個別XMLを指定します。リポジトリルートからの相対パス、またはカテゴリ内の相対パスを指定できます。

```bash
./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh "XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/301_Webサイトやアイコンで使われるベクター画像フォーマットSVG（Scalable Vector Graphics）/item.xml" 2>/dev/null || true
./XML/07_グラフィック・3D・地図・GIS・CAD（301〜350）/read_xml.sh "301_Webサイトやアイコンで使われるベクター画像フォーマットSVG（Scalable Vector Graphics）/item.xml"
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

- `301_Webサイトやアイコンで使われるベクター画像フォーマットSVG（Scalable Vector Graphics）`
- `302_Google Earth - Google マップで地理データ・ルート・ピンを表示するKML（Keyhole Markup Language）`
- `303_GPS機器・ランニングアプリ（Garmin - Strava - YAMAP等）のトラックログ標準GPX`
- `304_サイクルコンピュータ・フィットネス機器のトレーニングデータ標準TCX（Training Center XML）`
- `305_地理空間情報の国際標準GML（Geography Markup Language）`
- `306_3D都市モデル（PLATEAU等）の国際標準CityGML`
- `307_OpenStreetMap（OSM）の地図データダンプ・編集APIの標準OSM XML`
- `308_3Dモデルのデジタルアセット交換標準COLLADA（-.dae-）`
- `309_Web・VR向け3Dグラフィックス標準X3D`
- `310_建築・BIM（Building Information Modeling）のデータ交換標準ifcXML（IFCのXML形式）`
- `311_国土交通省の電子納品（CALS-EC）における工事完成図書・測量データXML`
- `312_土木・建設分野の設計データ交換標準LandXML（地形・道路・区画データ）`
- `313_建築エネルギーシミュレーション（EnergyPlus - gbXML- Green Building XML）データ`
- `314_GISソフト（QGIS - ArcGIS）のプロジェクトファイル（-.qgs-）やスタイル定義（SLD- Styled Layer Descriptor）`
- `315_Web地図タイル配信（WMTS）や地図サービス（WMS - WFS）のGetCapabilities応答XML`
- `316_気象庁防災情報XML（地震速報・津波警報・気象警報・台風情報の配信電文）`
- `317_航空気象情報（IWXXM- ICAO Meteorological Information Exchange Model）XML`
- `318_海洋・航海電子海図（S-100 - S-102等のIHO標準）のメタデータ・カタログXML`
- `319_ハザードマップ・洪水浸水想定区域データの国土数値情報GML - XML`
- `320_自治体・国土地理院の基盤地図情報（JPGIS準拠GML）データ`
- `321_3Dプリンタ用造形データフォーマット3MF（3D Manufacturing Format）のモデルXML`
- `322_3Dプリンタ用ファイル形式AMF（Additive Manufacturing File Format）XML`
- `323_Adobe Illustrator - Inkscape等におけるSVGのレイヤー・パス編集データ`
- `324_図表作成ツール（draw.io - diagrams.net）のダイアグラム保存形式（-.drawio- XML）`
- `325_マインドマップツール（FreeMind - XMind等）のマップ構造XML`
- `326_電子回路設計（EDA - KiCad - Eagle）の回路図・基板レイアウト・部品ライブラリXML`
- `327_工業製品データ交換標準ISO 10303（STEP）のXML表現（STEP-XML）`
- `328_自動車・航空機設計におけるPLM（製品ライフサイクル管理）のPLMXML`
- `329_測量機器（トータルステーション・GNSS）の観測データ交換XML`
- `330_ドローン空撮・点群データのフライトプラン（KML - WPML）およびメタデータXML`
- `331_屋内地図・商業施設フロアマップの標準フォーマットIMDF（Indoor Mapping Data Format）関連XML`
- `332_交通信号制御・高度道路交通システム（ITS）の道路ネットワークXML`
- `333_鉄道のダイヤグラム・路線配線データ交換標準railML`
- `334_電力・ガス・水道インフラの設備台帳・管路図GISデータXML`
- `335_森林・林業GISにおける林班・樹種・境界データGML`
- `336_文化財・遺跡の3D計測アーカイブメタデータXML`
- `337_気象レーダー・アメダス観測データのXML配信フォーマット`
- `338_火山噴火警報・降灰予報の防災情報XML`
- `339_河川水位・ダム放流情報のリアルタイム監視XMLフィード`
- `340_道路交通情報（JARTIC等）の渋滞・規制情報XML`
- `341_都市計画・用途地域・建築確認申請図書の電子データXML`
- `342_不動産登記・地図（公図）データの法務省公開XML`
- `343_衛星画像・リモートセンシングデータの撮影メタデータ（ISO 19115 - 19139 XML）`
- `344_天文観測データ・星表データの交換標準VOTable（Virtual Observatory Table XML）`
- `345_地震計ネットワークの波形・観測点メタデータStationXML - QuakeML`
- `346_航空機の飛行計画・ノータム（NOTAM）情報のAIXM（Aeronautical Information Exchange Model）XML`
- `347_船舶の航行計画・ポートステートコントロール連携XML`
- `348_公園・街路樹管理システムのGIS台帳エクスポートXML`
- `349_太陽光発電・風力発電の適地選定シミュレーション用日射・地形XML`
- `350_3Dアニメーション・映像制作（VFX）のシーン構成・カメラトラック交換XML`
