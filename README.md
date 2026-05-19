# ZenMarket 出品API × Google Sheets 連携ツール

ZenMarket出品APIをGoogle スプレッドシートから操作するツールです。  
Google Apps Script (GAS) + clasp でローカル開発・Git管理が可能です。

---

## ファイル構成

```
Mall API/
├── Code.gs          # カスタムメニュー（onOpen）
├── api.gs           # 共通HTTPラッパー
├── items.gs         # 商品登録・更新・削除
├── orders.gs        # 注文一覧・出荷登録・キャンセル
├── jobs.gs          # ジョブステータス確認
├── log.gs           # 操作ログ
├── utils.gs         # 共通ユーティリティ
├── setup.gs         # シート初期化（初回のみ）
├── appsscript.json  # GASマニフェスト
├── .clasp.json      # claspプロジェクト設定（scriptIdを要設定）
├── .gitignore
└── README.md
```

---

## 初回セットアップ

### 1. clasp ログイン（初回のみ）

```bash
clasp login
```
ブラウザが開くのでGoogleアカウントで認証する。

### 2. scriptId を取得して .clasp.json に設定

GASエディタのURLから取得：

```
https://script.google.com/home/projects/【ここがscriptId】/edit
```

`.clasp.json` を編集：

```json
{
  "scriptId": "取得したscriptId",
  "rootDir": "./"
}
```

### 3. ローカルからGASへ push

```bash
clasp push
```

### 4. Gitリポジトリ初期化（初回のみ）

```bash
git init
git add .
git commit -m "initial commit"
```

---

## 日常の開発フロー

```
ローカルでコード編集
    ↓
git add .
git commit -m "変更内容のメモ"
    ↓
clasp push          ← GASに反映
```

### GAS側で直接編集してしまった場合（pull）

```bash
clasp pull          ← GASの内容をローカルに取得
git add .
git commit -m "GASから pull"
```

---

## よく使うコマンド

| コマンド | 説明 |
|---|---|
| `clasp push` | ローカル → GAS に反映 |
| `clasp pull` | GAS → ローカルに取得 |
| `clasp open` | ブラウザでGASエディタを開く |
| `clasp logs` | GASの実行ログを表示 |
| `git log --oneline` | コミット履歴を確認 |

---

## 注意事項

- `clasp push` すると **GASエディタ上の内容が上書き**されます。GAS側で直接編集した内容がある場合は先に `clasp pull` してください。
- APIキーはスプレッドシートの「設定」シートに保存します。`.gs` ファイルには絶対に書かないでください。
- `.clasp.json` の `scriptId` はGASプロジェクトを特定するIDです。チームで同じプロジェクトを使う場合はこのファイルをGitで共有してください。
