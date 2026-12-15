# クラウド・リモート接続BAT

このフォルダーには、クラウドCLI、SSH/RDP、VPN、クラウドストレージ、リモート診断を行うBATサンプルを収録しています。

## 追加されたサンプル

| 番号 | 主な用途 |
|---|---|
| 21〜30 | AWS・Azure・GCPのログイン、ストレージ、シークレット、資格情報 |
| 31〜40 | RDP/VNC、SSH設定、WinRM、PowerShellリモート、鍵管理 |
| 41〜50 | Tailscale、ZeroTier、WireGuard、OpenVPN、専用線 |
| 51〜60 | SSM、Bastion、Arc、Function、CloudShell、ヘルスチェック |
| 61〜70 | WebSocket、gRPC、DNS、トレース、ポート、診断、接続案内 |

## 実行環境

- Windows 10/11
- AWS CLI、Azure CLI、Google Cloud CLIなど機能別の外部ツール
- OpenSSH、RDP、VNC、VPNクライアント
- 接続先の認証、ネットワーク許可、クラウド権限

秘密鍵、トークン、パスワードをBATファイルへ保存しないでください。既存の認証基盤、SSH agent、CLI資格情報ストアを使用してください。

## 実行例

```bat
call "21_Azureポータルへログインしてリソース一覧.bat"
call "51_AWSSystemsManagerセッション開始.bat"
call "68_リモート接続診断レポート.bat"
```
