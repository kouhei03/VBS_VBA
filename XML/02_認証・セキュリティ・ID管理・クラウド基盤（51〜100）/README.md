# 02_認証・セキュリティ・ID管理・クラウド基盤（51〜100） 設計・実行ガイド

## 概要

このディレクトリは「02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）」に分類されるXMLサンプルの設計領域です。各サブディレクトリは番号付きの個別サービスを表し、`item.xml` と一部の専用 `rss.xml` に構造化データを格納します。

- 対象項目数: 50
- XMLファイル数: 50
- 初番: `051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション`
- 終番: `100_ゼロトラスト認証基盤におけるデバイスポスチャ（端末状態）評価結果XML`

## ディレクトリ設計

```text
02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/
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
./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh
```

JSON形式で出力します。

```bash
./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh --format json
```

特定要素を抽出します。

```bash
./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh --tag title --tag endpoint
```

個別XMLを指定します。リポジトリルートからの相対パス、またはカテゴリ内の相対パスを指定できます。

```bash
./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh "XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション/item.xml" 2>/dev/null || true
./XML/02_認証・セキュリティ・ID管理・クラウド基盤（51〜100）/read_xml.sh "051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション/item.xml"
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

- `051_企業向けシングルサインオン（SSO）の標準規格SAML 2.0の認証アサーション`
- `052_SAMLにおけるIdP（認証基盤）とSP（サービス側）のメタデータ交換XML（-metadata.xml-）`
- `053_Active Directory Federation Services（AD FS）のフェデレーションメタデータXML`
- `054_WS-Federationプロトコルにおけるセキュリティトークン発行・検証XML`
- `055_WS-Trustによるセキュリティトークンサービス（STS）とのXML通信`
- `056_アクセス制御ポリシー記述言語XACML（eXtensible Access Control Markup Language）`
- `057_企業間IDプロビジョニング（ユーザー作成・削除連携）のSPML（Service Provisioning Markup Language）`
- `058_Microsoft Entra ID（旧Azure AD）のエンタープライズアプリ用SAML設定XMLインポート`
- `059_Okta - OneLogin - Auth0におけるSAML連携用メタデータXMLファイル`
- `060_学術認証フェデレーション（学認 - eduGAIN）のエンティティメタデータXML`
- `061_脆弱性情報データベース（NVD - JVN）のCVEデータ配信XMLフィード`
- `062_セキュリティ設定ベンチマーク・コンプライアンス監査のSCAP（XCCDF - OVAL）XML`
- `063_ネットワークスキャナ（Nmap等）のスキャン結果出力XML（--oX-）`
- `064_脆弱性診断ツール（OWASP ZAP - Burp Suite等）のレポート・セッション出力XML`
- `065_ウイルス対策ソフト・EDRの定義ファイル・ポリシー配布XML`
- `066_ファイアウォール・UTM機器の設定バックアップ・インポートXML（Palo Alto - FortiGate等）`
- `067_Windowsイベントログ（-.evtx-）のXMLビュー・監査ログエクスポート形式`
- `068_Sysmon（System Monitor）の監視ルール設定ファイル（-sysmonconfig.xml-）`
- `069_Windowsタスクスケジューラのタスク定義エクスポート／インポートXML`
- `070_Windowsグループポリシー（GPO）の設定レポート・バックアップXML`
- `071_Windows無人インストール応答ファイル（-unattend.xml- - -autounattend.xml-）`
- `072_Microsoft Intune - MDMにおけるカスタムOMA-URIプロファイル設定XML`
- `073_Apple MDM - Configuratorにおける構成プロファイル（-.mobileconfig- - Plist XML）`
- `074_VMware vSphere - ESXiの仮想マシン構成やOVF（Open Virtualization Format）記述子XML`
- `075_libvirt - KVM仮想化基盤における仮想マシン・仮想ネットワーク定義XML`
- `076_QEMU仮想マシンのデバイス構成・スナップショットメタデータXML`
- `077_Vagrant - Packer等の仮想マシンイメージメタデータ（OVF記述子）`
- `078_AWS S3 API（REST）のバケット一覧・オブジェクト一覧・エラー応答XML`
- `079_AWS CloudFormation - Elastic Beanstalkの一部レガシー設定やIAM SAMLプロバイダXML`
- `080_Azure Resource ManagerやStorage Service APIのXMLレスポンス`
- `081_Cisco IOS - NX-OSのNETCONF（Network Configuration Protocol）操作用XML電文`
- `082_Juniper Junos OSの機器設定管理・RPC通信XML`
- `083_YANGデータモデルに基づくネットワーク機器のXMLコンフィグ管理`
- `084_SNMPトラップや監視システム（Zabbix等）のホスト・テンプレートエクスポートXML`
- `085_Nagios - Icinga等の監視レポート・ステータス出力XML`
- `086_ロードバランサ（F5 BIG-IP等）の仮想サーバー・iRule構成バックアップXML`
- `087_公開鍵基盤（PKI）におけるXKMS（XML Key Management Specification）電文`
- `088_サイバー脅威インテリジェンス共有の旧標準STIX 1.x - TAXII 1.xのXML形式`
- `089_SIEM（Splunk - QRadar等）へのWindowsイベント・監査ログXML取り込み`
- `090_データベース監査ログ・アクセス制御ログのXML形式アーカイブ`
- `091_DNSSECやレジストラ間通信（EPP- Extensible Provisioning Protocol）のドメイン登録XML`
- `092_Whois - RDAP移行期のドメインレジストリバッチ処理XML`
- `093_SSL-TLS証明書申請・管理システム間の自動発行API電文XML`
- `094_クラウドストレージ間のバックアップマニフェスト・チェックサム管理XML`
- `095_災害復旧（DR）サイト切り替えオーケストレーションのRunbook定義XML`
- `096_サーバープロビジョニングツールにおけるハードウェア構成インベントリXML`
- `097_IPMI - iDRAC - iLO等のサーバー管理コントローラの構成プロファイルXML`
- `098_ストレージ装置（SAN - NAS）のLUN・ボリューム構成エクスポートXML`
- `099_スマートカード・ICカード認証システムの設定マニフェストXML`
- `100_ゼロトラスト認証基盤におけるデバイスポスチャ（端末状態）評価結果XML`
