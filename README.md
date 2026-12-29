# plumageSchUploader

PLUMAGE の録画予定を[しょぼいカレンダー](https://cal.syoboi.jp/)にアップロードするツールです。

## 使い方

[plumageSchUploader.js](https://github.com/gaeeyo/plumageSchUploader/raw/main/plumageSchUploader.js) を PLUMAGE.dat と PLUMAGE.conf があるディレクトリに置き、そのディレクトリで次のコマンドを実行します。

```
cscript plumageSchUploader.js <user_id> <password> [slot]
```

詳しくは[ヘルプ](https://docs.cal.syoboi.jp/help/jibun-no-rokuga-yotei-wo-hyouji/)を参照してください。

## 1.0.1 への更新のお願い

1.0.0 は、パスワードを暗号化せずに送信します。1.0.1 以降に差し替えてください。スクリプト内の設定（出力する期間やデバイス名）を変えている場合は、差し替えたあとに設定し直してください。

Windows XP では、1.0.1 以降は使えない見込みです（実機では未確認）。
