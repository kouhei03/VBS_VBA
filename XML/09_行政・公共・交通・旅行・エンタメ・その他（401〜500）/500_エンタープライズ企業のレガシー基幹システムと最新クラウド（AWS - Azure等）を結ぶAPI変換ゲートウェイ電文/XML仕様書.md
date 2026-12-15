# XML仕様書（データ構造・スキーマ設計書）

## 1. 基本情報

| 項目 | 内容 |
|---|---|
| ドキュメント名 | 500_エンタープライズ企業のレガシー基幹システムと最新クラウド（AWS - Azure等）を結ぶAPI変換ゲートウェイ電文 XML仕様書 |
| 対象 | 500_エンタープライズ企業のレガシー基幹システムと最新クラウド（AWS - Azure等）を結ぶAPI変換ゲートウェイ電文 |
| 分類 | 外部システムとの連携電文／データ保存・交換フォーマット |
| 所属カテゴリ | 09_行政・公共・交通・旅行・エンタメ・その他（401〜500） |
| 対象ファイル | `item.xml` |
| 文書バージョン | 1.0 |
| 作成日 | 2026-12-13 |

## 2. ファイル基本仕様

| 項目 | 指定 |
|---|---|
| 文字コード | UTF-8 |
| 改行コード | LF推奨 |
| XML宣言 | `<?xml version="1.0" encoding="UTF-8"?>` |
| ルート要素 | `AWS_Azure_API`(1) |
| 名前空間 | `urn:example:xml-service:500` |
| スキーマ定義 | 対象XMLに同梱されたXSD、DTD、Schematronは現時点で確認できない場合、利用時に別途定義する |

## 3. 検出した要素構造

ルート要素配下で検出された要素名は次の通りである。

`AWS_Azure_API`、`category`、`configuration`、`createdAt`、`encoding`、`endpoint`、`field`、`id`、`message`、`metadata`、`name`、`operation`、`operations`、`parameter`、`parameters`、`payloadFormat`、`request`、`requiredFields`、`response`、`result`、`retryCount`、`schema`、`section`、`serviceDefinition`、`serviceId`、`status`、`timeoutMs`、`timestamp`、`timezone`、`title`、`transport`

要素の親子関係、必須／任意、出現回数は実装・連携先の仕様確定時に構造表へ反映する。標準規格を使用する場合は、当該規格の公式スキーマを優先する。

## 4. 検出した属性

属性名:

`code`、`id`、`language`、`name`、`type`、`use`、`value`、`version`

属性が存在する場合は、付与先要素、必須／任意、列挙値、既定値を実装時に明記する。

## 5. データ型・値域

- 文字列項目は空文字と文字長上限を利用側で検証する。
- 数値項目は整数／小数、符号、桁数、範囲を実装側で定義する。
- 日時項目はISO 8601または対象規格で指定されたRFC形式へ統一する。
- URL項目は絶対URL、許可スキーマ、ホスト名の形式を検証する。
- 列挙項目は規格または業務仕様から列挙値を確定する。
- XML 1.0で禁止される制御文字を含めない。

## 6. XMLサンプル

対象ファイルの使用例は、同ディレクトリ内の ``item.xml`` を正規サンプルとして参照する。

## 7. 解析結果

- 対象XML数: 1
- XML構文解析エラー: なし
