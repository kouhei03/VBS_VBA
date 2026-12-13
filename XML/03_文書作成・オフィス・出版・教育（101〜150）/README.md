# 03_文書作成・オフィス・出版・教育（101〜150） 設計・実行ガイド

## 概要

このディレクトリは「03_文書作成・オフィス・出版・教育（101〜150）」に分類されるXMLサンプルの設計領域です。各サブディレクトリは番号付きの個別サービスを表し、`item.xml` と一部の専用 `rss.xml` に構造化データを格納します。

- 対象項目数: 50
- XMLファイル数: 50
- 初番: `101_Microsoft Word文書（-.docx-）の内部構造（Office Open XML - OOXML）`
- 終番: `150_デジタルサイネージの番組編成・再生スケジュール定義SMIL（Synchronized Multimedia Integration Language）`

## ディレクトリ設計

```text
03_文書作成・オフィス・出版・教育（101〜150）/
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
./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh
```

JSON形式で出力します。

```bash
./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh --format json
```

特定要素を抽出します。

```bash
./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh --tag title --tag endpoint
```

個別XMLを指定します。リポジトリルートからの相対パス、またはカテゴリ内の相対パスを指定できます。

```bash
./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh "XML/03_文書作成・オフィス・出版・教育（101〜150）/101_Microsoft Word文書（-.docx-）の内部構造（Office Open XML - OOXML）/item.xml" 2>/dev/null || true
./XML/03_文書作成・オフィス・出版・教育（101〜150）/read_xml.sh "101_Microsoft Word文書（-.docx-）の内部構造（Office Open XML - OOXML）/item.xml"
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

- `101_Microsoft Word文書（-.docx-）の内部構造（Office Open XML - OOXML）`
- `102_Microsoft Excelブック（-.xlsx-）のシート・セル・数式データ（OOXML）`
- `103_Microsoft PowerPointプレゼン資料（-.pptx-）のスライド・図形データ（OOXML）`
- `104_LibreOffice - OpenOfficeの標準文書形式ODF（-.odt-, -.ods-, -.odp-）`
- `105_電子書籍の国際標準フォーマットEPUB（-.epub-）内のXHTML・OPF・NCXファイル`
- `106_Amazon Kindle向け電子書籍ビルド用ソース（OPF - NCX - XHTML）`
- `107_視覚障害者向けデジタル録音図書・電子書籍の国際標準DAISY形式`
- `108_技術文書・マニュアル作成のモジュール化標準規格DITA（Darwin Information Typing Architecture）`
- `109_ソフトウェア・ハードウェア技術マニュアル執筆の標準規格DocBook`
- `110_Adobe InDesignの組版データ交換フォーマットIDML（-.idml-）`
- `111_Adobe FrameMakerの構造化文書オーサリングXML`
- `112_DTP・商業印刷における自動組版（XML組版）用入稿データ`
- `113_学術論文・ジャーナルの国際標準投稿・アーカイブ形式JATS（Journal Article Tag Suite）`
- `114_PubMed Central（PMC）に収録される医学・生命科学論文のフルテキストXML`
- `115_特許庁への電子出願書類（明細書・特許請求の範囲・要約書）のXMLフォーマット`
- `116_官報・法令データ提供システム（e-Gov法令検索等）の法令標準XML`
- `117_議会議事録・公文書アーカイブの構造化XMLデータ`
- `118_翻訳支援ツール（CATツール：Trados - MemoQ等）の翻訳メモリ標準TMX`
- `119_ソフトウェアやWebサイトの多言語翻訳データ交換標準XLIFF`
- `120_専門用語集・グロッサリー交換の国際標準TBX（TermBase eXchange）`
- `121_eラーニング教材パッケージの標準規格SCORM（-imsmanifest.xml-）`
- `122_次世代学習履歴・教材連携のIMS Common Cartridge（CC）マニフェストXML`
- `123_オンライン試験・問題バンクの標準規格IMS QTI（Question and Test Interoperability）`
- `124_大学・教育機関間の成績証明書・履修データ交換規格PESC XML`
- `125_教科書・デジタル教科書（学習者用デジタル教科書）の配信フォーマット`
- `126_辞書・百科事典データの構造化管理（TEI- Text Encoding Initiative）`
- `127_人文学・古典文学テキストのデジタルアーカイブ構築用TEI-XML`
- `128_新聞社・出版社の記事データベース・組版連携XML`
- `129_カタログ・パンフレットの価格・スペック自動差し込み用XMLデータ`
- `130_帳票作成ツール（SVF - Crystal Reports - JasperReports等）の帳票レイアウト定義XML（-.jrxml-等）`
- `131_Apache FOP（XSL-FO）を用いたXMLからの高品質PDF帳票自動生成`
- `132_企業内の稟議書・申請書ワークフローシステムにおけるフォームデータ保存XML`
- `133_契約書管理システム（CLM）における条項・メタデータ構造化XML`
- `134_自治体・省庁のオープンデータカタログ（自治体標準オープンデータセット）XML`
- `135_図書館システム（ILS）間の蔵書・貸出情報連携XML`
- `136_美術館・博物館の収蔵品データベース交換規格LIDO（Lightweight Information Describing Objects）`
- `137_企業の統合報告書・サステナビリティレポートのタクソノミ・構造化データ`
- `138_取扱説明書・パーツリストの多言語一括パブリッシング用XML`
- `139_資格試験のCBT（Computer Based Testing）問題定義・採点基準XML`
- `140_学習管理システム（Moodle - Canvas等）のコースバックアップ・インポートXML`
- `141_建築・不動産の重要事項説明書・契約書自動生成用XMLデータ`
- `142_ニュースレター・メールマガジンテンプレートの動的コンテンツ差し込みXML`
- `143_企業の社内規定・マニュアルの差分管理・版管理用XML`
- `144_音声合成（TTS）における発音・抑揚・ポーズ制御言語SSML（Speech Synthesis Markup Language）`
- `145_音声対話システム（IVR・電話自動応答）のフロー制御言語VoiceXML（VXML）`
- `146_対話型AI・チャットボットのシナリオ定義・ルール記述AIML（Artificial Intelligence Markup Language）`
- `147_字幕・クローズドキャプションの標準規格TTML（Timed Text Markup Language）`
- `148_動画配信（Netflix - YouTube等）の番組字幕・吹き替えテキスト入稿用IMSC1 - SMPTE-TT XML`
- `149_テレビ放送のデータ放送（BML- Broadcast Markup Language）コンテンツ`
- `150_デジタルサイネージの番組編成・再生スケジュール定義SMIL（Synchronized Multimedia Integration Language）`
