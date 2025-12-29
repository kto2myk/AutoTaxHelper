# AutoTaxHelper（Python版）

Mac環境でも動作させやすいように、VBAではなくPythonで
- PDFファイル名の情報抽出
- 経費管理 / 売上表 / 損益計算書 の更新
を行います。

## 前提

- Python 3.11+ 推奨
- ライブラリは仮想環境（venv）へインストール

## セットアップ

```bash
cd py
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## 設定（環境変数）

`.env` を `py/` 配下に作成する想定です。

```bash
cp config.example.env .env
# .env を編集
```

### パス指定（VBA互換）

VBAの

- `folderPath = "G:\\マイドライブ\\領収書管理\\" & currentYear & "年\\経費\\"`
- `folderPath = "G:\\マイドライブ\\領収書管理\\" & currentYear & "年\\請求書\\"`

と同じ感覚で、フォルダをテンプレート指定できます。

- `AUTOTAX_EXPENSE_FOLDER_TEMPLATE=G:\\マイドライブ\\領収書管理\\{year}年\\経費`
- `AUTOTAX_SALES_FOLDER_TEMPLATE=G:\\マイドライブ\\領収書管理\\{year}年\\請求書`

ただし **MacにはWindowsの「Gドライブ」が存在しない** ため、実際は `.env` で
`AUTOTAX_PATH_MAP_FROM/TO` を設定して「G:\\...」をMacの実体パスへ置換します。

例（Google Drive for desktop の場合）:

- `AUTOTAX_PATH_MAP_FROM=G:\\マイドライブ\\領収書管理\\`
- `AUTOTAX_PATH_MAP_TO=/Users/you/Library/CloudStorage/GoogleDrive-xxxx/マイドライブ/領収書管理/`


### 追加の経費フォルダ（例: 開業費）

今年度の集計に、別フォルダ（例: `2024年/開業費`）のPDFも含めたい場合は `AUTOTAX_EXPENSE_EXTRA_FOLDERS` を使います（カンマ/改行区切り）。

- `AUTOTAX_EXPENSE_EXTRA_FOLDERS=/Users/you/.../領収書管理/2024年/開業費`

### フォルダ構成（例）

`領収書管理` 配下に、年フォルダ（例: `2025年`）があり、その配下に `経費` / `請求書` がある想定です。

```
領収書管理/
  2025年/
    経費/
      2025_02_06_雑費_1000_コピー機_10%.pdf
    請求書/
      2025_02_06_110000_サンプル株式会社.pdf
```

## e-Tax向け（Excel側で計算）

- `経費管理` テーブルに `eTax区分` 列を自動追加します（`勘定科目マスタ` の対応表から参照）。
- `勘定科目マスタ` シートで、勘定科目ごとに `eTax区分` を入力してください。
- `eTax_経費区分マスタ` は区分の一覧です（必要に応じて編集OK）。
- `eTax_経費区分別` / `eTax_損益サマリ` / `損益計算書` は **Excel関数（SUMIFS/SUMIF）** で自動計算します。

## 実行

```bash
cd py
source .venv/bin/activate
python autotaxhelper.py --dry-run
python autotaxhelper.py --mode rebuild
```

- `--mode rebuild`: シートを作り直して投入（推奨）
- `--mode append`: 既存データに追記（リンク列のファイル名で重複排除）
- `--year 2024`: 対象年を指定
- `--dry-run`: Excelを書き換えず件数だけ表示

## 再実行した場合

- `--mode rebuild` を再実行: いまクラウド同期フォルダに存在するPDFを元に、経費/売上テーブルを作り直します（同じ年の内容が最新状態になります）。
- `--mode append` を再実行: 既存のExcelに追記します。リンク列のファイル名（PDF名）をキーに、同名PDFは重複登録しません。

※ Excelでファイルを開いたまま実行すると保存に失敗することがあるので、その場合はExcelを閉じてから実行してください。

## 出力（テーブル）

`経費管理` と `売上表` はExcelの「テーブル（ListObject相当）」として作成します。
- 行のストライプ（色味）
- 合計行（税抜/税込/税額の合計）

※ 合計はExcel側で計算されます（ファイルをExcelで開くと反映されます）。

## 命名ルール

VBA版と同じルールです。

- 経費: `YYYY_MM_DD_勘定科目_金額_備考_税率.pdf`
- 売上: `YYYY_MM_DD_金額_顧客名.pdf`（顧客名は `_` を含んでもOK）

## 自動生成される集計シート

- `経費_科目別集計`: 勘定科目ごとの件数/合計
- `月別集計`: 月別の売上/経費/利益/消費税納付見込


## 貸借対照表（BS）

- `貸借対照表` と `BS_入力` を自動生成します。
- 領収書/請求書PDFだけでは期末残高（預金残高など）が取得できないため、`BS_入力` の金額は手入力してください。
- `当期純利益（税引後）` は `損益計算書` の数式結果を参照します。

