# XML仕様書（データ構造・スキーマ設計書）

## 1. 基本情報

| 項目 | 内容 |
|---|---|
| ドキュメント名 | 079_AWS CloudFormation - Elastic Beanstalkの一部レガシー設定やIAM SAMLプロバイダXML XML仕様書 |
| 対象 | 079_AWS CloudFormation - Elastic Beanstalkの一部レガシー設定やIAM SAMLプロバイダXML |
| 所属カテゴリ | 02_認証・セキュリティ・ID管理・クラウド基盤（51〜100） |
| 対象ファイル | `item.xml` |
| 分類 | 外部システムとの連携電文／データ保存・交換フォーマット |
| バージョン | 1.0 |
| 作成日 | 2026-12-13 |

## 2. ファイル基本仕様

| 項目 | 指定 |
|---|---|
| 文字コード | UTF-8 |
| 改行コード | LF推奨 |
| XML宣言 | `<?xml version="1.0" encoding="UTF-8"?>` |
| ルート要素 | `Response` |
| 名前空間 | `http://www.w3.org/2000/09/xmldsig#`、`urn:oasis:names:tc:SAML:2.0:assertion`、`urn:oasis:names:tc:SAML:2.0:protocol` |
| スキーマ定義 | 対象規格の公式XSD、DTD、RELAX NG、またはSchematronを別途参照する |

## 3. 要素一覧

検出された要素名:

`Assertion`、`Audience`、`AudienceRestriction`、`AuthnContext`、`AuthnContextClassRef`、`AuthnStatement`、`Conditions`、`Issuer`、`NameID`、`Response`、`Status`、`StatusCode`、`Subject`、`SubjectConfirmation`、`SubjectConfirmationData`、`description`

要素ごとに、親子関係、必須／任意、最小・最大出現回数、文字列長、型、列挙値、正規表現を実装仕様へ反映する。

## 4. 属性一覧

検出された属性名:

`AuthnInstant`、`Destination`、`Format`、`ID`、`IssueInstant`、`Method`、`NotBefore`、`NotOnOrAfter`、`Recipient`、`SessionIndex`、`Value`、`Version`

属性ごとに、付与先要素、必須／任意、既定値、取り得る値を実装仕様へ反映する。

## 5. データ型・値域

- 文字列項目は空文字、文字長、エスケープ、文字コードを検証する。
- 数値項目は整数／小数、符号、桁数、最小値、最大値を検証する。
- 日時項目は対象規格で指定されたISO 8601またはRFC形式へ統一する。
- URL項目は絶対URL、許可スキーマ、ホスト形式を検証する。
- 列挙項目は規格または業務仕様から列挙値を確定する。
- XML 1.0で禁止される制御文字を使用しない。

## 6. 名前空間

検出された名前空間:

`http://www.w3.org/2000/09/xmldsig#`、`urn:oasis:names:tc:SAML:2.0:assertion`、`urn:oasis:names:tc:SAML:2.0:protocol`

名前空間を使用する場合は、完全修飾名またはプレフィックスとURIの対応を実装・連携先で統一する。

## 7. サンプルXML

正常系の正規サンプルは、同ディレクトリの対象XMLファイルを参照する。

対象ファイル: `item.xml`

## 8. 解析結果

- 対象XML数: 1
- XML構文解析エラー: なし

