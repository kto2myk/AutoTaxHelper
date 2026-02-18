# AutoTaxHelper 🧾✨

**AutoTaxHelper** is a simple yet powerful automation tool that streamlines the Japanese tax filing process for freelancers and small business owners.

- VBA版: Excel上でマクロを実行して更新
- Python版: Mac環境でも動かしやすいよう、PythonでExcelを更新（`py/`）

---

## 📂 Folder Structure

```
AutoTaxHelper/
├── source/
│   ├── ExpenseTable.bas           # 経費データ読み込みマクロ
│   ├── SalesTable.bas             # 売上データ読み込みマクロ
│   ├── ProfitStatement.bas        # 損益計算シート更新マクロ
│   └── Main.bas                   # すべてを一括実行するマクロ
├── py/
│   ├── autotaxhelper.py           # Python版（Excel更新スクリプト）
│   ├── requirements.txt           # Python依存（venvにインストール）
│   ├── config.example.env         # 設定例（.envとしてコピー）
│   └── README.md                  # Python版の使い方
├── README.md
└── .gitignore
```

---

## 📄 ファイル命名ルール（※重要）

自動でデータを抽出するため、**PDFファイル名は以下の形式に従ってください：**

### 経費

```
[年]_[月]_[日]_[勘定科目]_[金額]_[備考]_[税率].pdf
```

例：

```
2025_02_06_雑費_1000_コピー機_10%.pdf
```

### 売上（請求書）

```
[年]_[月]_[日]_[金額]_[顧客名].pdf
```

例：

```
2025_02_06_110000_サンプル株式会社.pdf
```

---

## 🔧 使い方（VBA版）

### ① 必須：Excelファイルに以下の3つのシートを用意

| シート名       | 目的                     |
|----------------|--------------------------|
| 経費管理       | 経費一覧とテーブル挿入先 |
| 売上表         | 売上一覧とテーブル挿入先 |
| 損益計算書     | 自動計算された損益表示用 |

※ シート名はVBAマクロ内で固定的に参照されます。

### ② フォルダパスの指定

各マクロ冒頭の `folderPath` を環境に合わせて修正してください。

### ③ Excel へのマクロインポート手順

1. `.xlsm` ファイルを開く
2. `Alt + F11` → VBAエディタを開く
3. `ファイル → ファイルのインポート` で `.bas` ファイル群を取り込む

---

## 🐍 使い方（Python版 / Mac向け）

`py/README.md` を参照してください。

- 仮想環境（venv）にのみライブラリを入れます（ローカル環境を汚しません）
- Google Drive/OneDrive等をローカル同期している場合、そのフォルダを `AUTOTAX_BASE_DIR` に指定すればOKです

---

## 📌 利用可能なマクロ一覧（VBA版）

| マクロ名                     | 説明                         |
|------------------------------|------------------------------|
| `UpdateExpenseTable`         | 経費PDFを読み取り、経費シートを更新 |
| `UpdateSalesTable`           | 売上PDFを読み取り、売上シートを更新 |
| `UpdateProfitStatement`      | 経費と売上の差額から損益を自動計算 |
| `UpdateAllTablesAndProfit`   | 上記すべてを一括で実行（おすすめ） |

---

## 📢 注意点

- ファイル名が正しくないと自動読み込みできません
- Python版は `--mode rebuild`（作り直し）と `--mode append`（追記）を選べます

---

## 👨‍💻 作者

**K＆A Tech 神田智弥**
