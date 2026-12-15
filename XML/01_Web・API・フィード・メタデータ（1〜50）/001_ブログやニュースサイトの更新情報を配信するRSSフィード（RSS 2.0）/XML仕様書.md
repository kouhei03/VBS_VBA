# XML仕様書（データ構造・スキーマ設計書）

## 1. 基本情報

| 項目 | 内容 |
|---|---|
| 対象 | ブログやニュースサイトの更新情報を配信するRSSフィード（RSS 2.0） |
| 用途 | ブログ、ニュース、更新情報をRSSリーダーへ配信する |
| 対象ファイル | `rss.xml`、`item.xml` |
| 文書バージョン | 1.0 |

## 2. ファイル基本仕様

| 項目 | 指定 |
|---|---|
| 文字コード | UTF-8 |
| 改行コード | LF推奨 |
| XML宣言 | `<?xml version="1.0" encoding="UTF-8"?>` |
| ルート要素 | `rss` |
| 必須属性 | `version="2.0"` |
| 名前空間 | 標準RSS 2.0ではデフォルト名前空間を使用しない。拡張モジュール使用時のみ必要な名前空間を明示する |
| スキーマ | 現時点ではXSD、DTD、Schematronは対象リポジトリ内に定義しない |

## 3. 要素ツリー

```text
rss
└── channel（1）
    ├── title（1）
    ├── link（1）
    ├── description（1）
    ├── language（0..1）
    ├── lastBuildDate（0..1）
    └── item（0..n）
        ├── title（0..1）
        ├── link（0..1）
        ├── guid（0..1）
        ├── pubDate（0..1）
        └── description（0..1）
```

## 4. 要素仕様

| パス | 必須／任意 | 出現回数 | データ型・値域 | 説明 |
|---|---|---:|---|---|
| `rss/@version` | 必須 | 1 | 固定値`2.0` | RSS仕様バージョン |
| `channel/title` | 必須 | 1 | 非空文字列 | チャネル名 |
| `channel/link` | 必須 | 1 | 絶対HTTP/HTTPS URL推奨 | チャネルのWebページ |
| `channel/description` | 必須 | 1 | 非空文字列 | チャネルの説明 |
| `channel/language` | 任意 | 0..1 | `ja`等の言語コード | フィード本文の言語 |
| `channel/lastBuildDate` | 任意 | 0..1 | RFC 822形式の日時 | フィード最終更新日時 |
| `channel/item` | 任意 | 0..n | 要素集合 | 配信する更新記事 |
| `item/title` | 条件付き | 0..1 | 非空文字列 | 記事タイトル |
| `item/link` | 任意 | 0..1 | 絶対HTTP/HTTPS URL推奨 | 記事本文URL |
| `item/guid` | 任意 | 0..1 | 一意な文字列またはURL | 記事の永続識別子 |
| `item/guid/@isPermaLink` | 任意 | 0..1 | `true`または`false` | guidを永久リンクとして扱うか |
| `item/pubDate` | 任意 | 0..1 | RFC 822形式の日時 | 記事公開日時 |
| `item/description` | 条件付き | 0..1 | 非空文字列推奨 | 記事本文または概要 |

`item`は原則として`title`または`description`のいずれかを保持する。安定した重複排除と表示のため、実運用では`title`、`link`、`guid`、`pubDate`、`description`を揃える。

## 5. 属性仕様

| 属性 | 所属要素 | 必須／任意 | 値 | 説明 |
|---|---|---|---|---|
| `version` | `rss` | 必須 | `2.0` | 固定バージョン |
| `isPermaLink` | `guid` | 任意 | `true`または`false` | 省略時の解釈に依存しないため実運用では明示する |

## 6. データ型・フォーマット制約

- URLはスペースを含まず、スキーマを含む絶対URLを推奨する。
- 日時はRFC 822形式を使用する。
- 日時例: `Sun, 13 Dec 2026 05:07:00 GMT`
- `guid`は記事ごとに一意かつ不変とする。
- XML本文に`&`、`<`、`>`を含む場合は文字参照またはCDATAではなく標準のエスケープを使用する。
- XML 1.0で禁止される制御文字を含めない。

## 7. 現行サンプル構成

### 7.1 `rss.xml`

- チャネル名、リンク、説明、言語を保持する。
- 記事にはタイトル、リンク、guid、descriptionを保持する。
- `item/pubDate`は保持しない。
- 標準RSS 2.0にデフォルト名前空間は付与しない。

### 7.2 `item.xml`

- 標準RSSルートに`xmlns="http://www.rssboard.org/rss-specification"`を付与する。
- チャネルに`lastBuildDate`を保持する。
- 記事に`pubDate`を保持する。
- 標準互換性を優先する場合は、名前空間宣言を削除する。

## 8. 正常系サンプル

```xml
<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0">
  <channel>
    <title>サンプルブログ</title>
    <link>https://example.com/</link>
    <description>サンプルブログの更新情報</description>
    <language>ja</language>
    <lastBuildDate>Sun, 13 Dec 2026 05:07:00 GMT</lastBuildDate>
    <item>
      <title>更新情報</title>
      <link>https://example.com/news/update</link>
      <guid isPermaLink="true">https://example.com/news/update</guid>
      <pubDate>Sun, 13 Dec 2026 05:07:00 GMT</pubDate>
      <description>配信コンテンツのサンプルです。</description>
    </item>
  </channel>
</rss>
```
