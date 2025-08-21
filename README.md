## IPアドレス切替ツール (Windows)

Python + PySide6 で、ネットワークアダプターごとに IPv4 の設定（DHCP/静的）を切り替えるツールです。×で閉じるとタスクトレイに格納され、トレイの右クリックから「表示」「終了」が選べます。

### 前提
- Windows 10/11
- 管理者権限が必要（起動時にUAC昇格を要求）
- Python 3.9+

### 使い方
- ビルド済み実行ファイル `dist\IPChanger\IPChanger.exe` を起動
  - 初回起動時にUACの管理者権限昇格ダイアログが表示されます（`IPChanger.spec` の `uac_admin=True` 設定）
- アダプターを選択
- 「DHCP」または「静的」を選択
  - 静的の場合は IPv4, サブネットマスク(もしくはプレフィックス長), ゲートウェイ, DNS を入力
- 「適用」を押す
- ×で閉じるとトレイに格納
  - トレイを右クリック → 「表示」で再表示、「終了」でプロセス終了

### スタートアップ（自動起動）
- 初回起動時の確認ダイアログで「はい」を選ぶと登録されます。
- 後から登録/削除する場合は、タスクトレイアイコンを右クリックし、次を選択します。
  - 「スタートアップに追加」
  - 「スタートアップから削除」
- 作成されるショートカット
  - `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\IPChanger.lnk`
  - エクスプローラーのアドレスバーに `shell:startup` と入力して開くと確認できます。
- 注意
  - 実行ファイル（`IPChanger.exe`）からの操作を推奨します。管理者権限で実行され、ネットワーク設定変更とショートカット作成が確実に行えます。
  - 既に登録済みの場合は上書きされず、そのまま利用されます。

### PyInstaller でのビルド
```powershell
# （任意）仮想環境
python -m venv .venv
. .venv\Scripts\Activate.ps1

# 依存関係と PyInstaller をインストール
pip install -r requirements.txt
pip install pyinstaller

# ビルド（specを使用）
pyinstaller -y IPChanger.spec

# 実行ファイルの場所
ls .\dist\IPChanger\IPChanger.exe | cat
```


### 技術メモ
- アダプター列挙/現在値: PowerShell `Get-NetAdapter`, `Get-NetIPConfiguration`
- 設定適用: `netsh interface ipv4`
- トレイ: `QSystemTrayIcon`

