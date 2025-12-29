from __future__ import annotations

import argparse
import datetime as dt
import os
import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Iterable, Optional

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn


YEN_FORMAT = '"¥"#,##0'
DATE_FORMAT = 'yyyy/mm/dd'


def _normalize_slashes(path_str: str) -> str:
    if os.name == 'nt':
        return path_str
    return path_str.replace('\\', '/')


def apply_path_map(path_str: str) -> str:
    """Windows風のパス（例: G:\\マイドライブ\\...）をMac側の実パスへマップする。

    例:
      AUTOTAX_PATH_MAP_FROM=G:\\マイドライブ\\
      AUTOTAX_PATH_MAP_TO=/Users/.../My Drive/
    """
    raw = _normalize_slashes(path_str.strip())

    from_prefix = _normalize_slashes((os.getenv('AUTOTAX_PATH_MAP_FROM', '') or '').strip())
    to_prefix = _normalize_slashes((os.getenv('AUTOTAX_PATH_MAP_TO', '') or '').strip())
    if not from_prefix or not to_prefix:
        return raw

    if raw.startswith(from_prefix):
        return to_prefix + raw[len(from_prefix):]
    return raw


def resolve_dir_from_template(template: str, year: int, year_suffix: str) -> Path:
    rendered = template.format(year=year, year_suffix=year_suffix, year_dir=f"{year}{year_suffix}")
    return Path(apply_path_map(rendered)).expanduser()



def parse_extra_folders(value: str, year: int, year_suffix: str) -> list[Path]:
    raw = (value or '').strip()
    if not raw:
        return []

    parts: list[str] = []
    for chunk in raw.replace('\r', '\n').replace(';', ',').split('\n'):
        for item in chunk.split(','):
            item = item.strip()
            if item:
                parts.append(item)

    folders: list[Path] = []
    for item in parts:
        if '{' in item and '}' in item:
            folders.append(resolve_dir_from_template(item, year, year_suffix))
        else:
            folders.append(Path(apply_path_map(item)).expanduser())
    return folders




@dataclass(frozen=True)
class ExpenseRow:
    date: dt.date
    account: str
    amount_incl_tax: int
    description: str
    file_name: str
    file_uri: str
    tax_rate_display: str


@dataclass(frozen=True)
class SalesRow:
    date: dt.date
    client: str
    amount_incl_tax: int
    file_name: str
    file_uri: str



def parse_date_ymd(year: str, month: str, day: str) -> Optional[dt.date]:
    try:
        return dt.date(int(year), int(month), int(day))
    except ValueError:
        return None


_TAX_RATE_RE = re.compile(r'(?P<num>\d+(?:\.\d+)?)%$')


def normalize_tax_rate_display(text: str) -> str:
    raw = (text or '').strip()
    if not raw:
        return '0%'

    if not raw.endswith('%'):
        raw = f'{raw}%'

    match = _TAX_RATE_RE.match(raw)
    if not match:
        return '0%'

    try:
        num = Decimal(match.group('num'))
    except Exception:
        return '0%'

    if num == num.to_integral():
        return f'{int(num)}%'
    return f'{num.normalize()}%'



def parse_expense_filename(file_name: str) -> Optional[ExpenseRow]:
    if not file_name.lower().endswith('.pdf'):
        return None

    stem = file_name[:-4]
    parts = stem.split('_')
    if len(parts) < 7:
        return None

    year, month, day = parts[0], parts[1], parts[2]
    file_date = parse_date_ymd(year, month, day)
    if file_date is None:
        return None

    tax_rate_str = parts[-1]
    remarks = parts[-2].strip()
    amount_str = parts[-3]
    account = '_'.join(parts[3:-3]).strip()

    try:
        amount = int(Decimal(amount_str))
    except Exception:
        return None

    tax_rate_display = normalize_tax_rate_display(tax_rate_str)

    return ExpenseRow(
        date=file_date,
        account=account,
        amount_incl_tax=amount,
        description=remarks,
        file_name=file_name,
        file_uri='',
        tax_rate_display=tax_rate_display,
    )


def parse_sales_filename(file_name: str) -> Optional[tuple[dt.date, int, str]]:
    if not file_name.lower().endswith('.pdf'):
        return None

    # 既存VBA: YYYY_MM_DD_amount_client... .pdf（client は '_' を含んでもOK）
    stem = file_name[:-4]
    parts = stem.split('_')
    if len(parts) < 5:
        return None

    year, month, day = parts[0], parts[1], parts[2]
    file_date = parse_date_ymd(year, month, day)
    if file_date is None:
        return None

    try:
        amount = int(Decimal(parts[3]))
    except Exception:
        return None

    client = '_'.join(parts[4:])
    return file_date, amount, client


def iter_pdfs(folder: Path) -> Iterable[Path]:
    if not folder.exists() or not folder.is_dir():
        return
    for path in sorted(folder.iterdir()):
        if path.is_file() and path.suffix.lower() == '.pdf':
            yield path


def ensure_sheet(wb, name: str):
    if name in wb.sheetnames:
        return wb[name]
    return wb.create_sheet(title=name)


def clear_data_rows(ws, header_row: int = 1):
    if ws.max_row <= header_row:
        return
    ws.delete_rows(header_row + 1, ws.max_row - header_row)


def write_headers(ws, headers: list[str]):
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=header)
        ws.cell(row=1, column=col_idx).alignment = Alignment(horizontal='center')


def ensure_headers(ws, headers: list[str]) -> None:
    # Ensure row1 has all headers (do not clear existing formatting).
    for col_idx, header in enumerate(headers, start=1):
        if ws.cell(row=1, column=col_idx).value != header:
            ws.cell(row=1, column=col_idx, value=header)
            ws.cell(row=1, column=col_idx).alignment = Alignment(horizontal='center')



def read_existing_link_texts(ws, link_col: int, start_row: int = 2) -> set[str]:
    existing: set[str] = set()
    for row in range(start_row, ws.max_row + 1):
        value = ws.cell(row=row, column=link_col).value
        if isinstance(value, str) and value:
            existing.add(value)
    return existing


def set_border(ws, max_row: int, max_col: int):
    side = Side(style='thin', color='999999')
    border = Border(left=side, right=side, top=side, bottom=side)
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            ws.cell(row=row, column=col).border = border


def remove_table_if_exists(ws, name: str) -> None:
    # openpyxlでは ws.tables が dict-like になっているため、名前で削除する。
    tables = getattr(ws, 'tables', None)
    if tables is None:
        return

    try:
        if name in tables:
            del tables[name]
            return
    except Exception:
        pass

    # フォールバック（古い実装向け）
    internal = getattr(ws, '_tables', None)
    if internal:
        ws._tables = [t for t in internal if getattr(t, 'name', None) != name]


def apply_excel_table(
    ws,
    table_name: str,
    headers: list[str],
    *,
    style_name: str = 'TableStyleMedium9',
    show_totals: bool = False,
    totals_map: Optional[dict[int, str]] = None,
    totals_label: str = '合計',
    totals_label_column: int = 1,
) -> None:
    remove_table_if_exists(ws, table_name)

    last_row = max(1, ws.max_row)
    last_col = len(headers)
    ref = f"A1:{get_column_letter(last_col)}{last_row}"

    table = Table(displayName=table_name, ref=ref)
    table.tableColumns = [TableColumn(id=i + 1, name=h) for i, h in enumerate(headers)]
    table.tableStyleInfo = TableStyleInfo(
        name=style_name,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )

    if show_totals:
        table.totalsRowShown = True
        if 1 <= totals_label_column <= len(table.tableColumns):
            table.tableColumns[totals_label_column - 1].totalsRowLabel = totals_label
        if totals_map:
            for one_based_col, fn in totals_map.items():
                idx = one_based_col - 1
                if 0 <= idx < len(table.tableColumns):
                    table.tableColumns[idx].totalsRowFunction = fn

    ws.add_table(table)



def ensure_account_master(wb, accounts: list[str], *, prune: bool = False, rebuild: bool = False) -> None:
    # Maintain account -> eTax category master.
    # - rebuild=True: rewrite sheet (preserve existing mappings where possible)
    # - prune=True: drop accounts not used this year (rebuild向け)
    sheet_name = '勘定科目マスタ'
    table_name = 'AccountMaster'
    headers = ['勘定科目', 'eTax区分']

    ws = ensure_sheet(wb, sheet_name)

    # read existing mappings (strip key)
    existing_map: dict[str, str] = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(row=r, column=1).value
        cat = ws.cell(row=r, column=2).value
        if isinstance(name, str) and name.strip():
            existing_map[name.strip()] = (cat if isinstance(cat, str) else (cat or ''))

    keep = {a.strip() for a in accounts if a and a.strip()}
    if prune:
        accounts_sorted = sorted(keep)
    else:
        # keep existing + new
        accounts_sorted = sorted(set(existing_map.keys()) | keep)

    if rebuild:
        # rewrite entire sheet (still preserves categories)
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)
        write_headers(ws, headers)
        for name in accounts_sorted:
            ws.append([name, existing_map.get(name, '') or None])
        if ws.max_row < 2:
            ws.append([None, None])
        apply_excel_table(ws, table_name, headers=headers, show_totals=False)
        return

    # non-rebuild path: ensure headers, append new accounts only
    if ws.cell(row=1, column=1).value in (None, ''):
        write_headers(ws, headers)
    else:
        ensure_headers(ws, headers)

    existing_names = set(existing_map.keys())
    for name in accounts_sorted:
        if name in existing_names:
            continue
        ws.append([name, None])

    if ws.max_row < 2:
        ws.append([None, None])

    apply_excel_table(ws, table_name, headers=headers, show_totals=False)
def ensure_etax_category_master(wb) -> None:
    sheet_name = 'eTax_経費区分マスタ'
    table_name = 'ETaxCategories'
    headers = ['eTax区分']

    ws = ensure_sheet(wb, sheet_name)
    if ws.cell(row=1, column=1).value in (None, ''):
        write_headers(ws, headers)
        defaults = [
            '未分類',
            '租税公課',
            '荷造運賃',
            '旅費交通費',
            '通信費',
            '広告宣伝費',
            '接待交際費',
            '消耗品費',
            '外注工賃',
            '地代家賃',
            '水道光熱費',
            '減価償却費',
            '開業費',
            'その他',
        ]
        for d in defaults:
            ws.append([d])
        apply_excel_table(ws, table_name, headers=headers, show_totals=False)


def update_etax_sheets_with_formulas(wb) -> None:
    # Create e-Tax helper sheets using Excel formulas.

    ensure_etax_category_master(wb)

    # Read categories from master sheet
    cat_ws = wb['eTax_経費区分マスタ']
    categories: list[str] = []
    for r in range(2, cat_ws.max_row + 1):
        v = cat_ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip():
            categories.append(v.strip())

    # Expense by eTax category (table + formulas)
    ws = ensure_sheet(wb, 'eTax_経費区分別')
    ws.delete_rows(1, ws.max_row)
    headers = ['eTax区分', '税抜合計', '消費税額合計']
    write_headers(ws, headers)

    row = 2
    for cat in categories:
        ws.cell(row=row, column=1, value=cat)
        ws.cell(row=row, column=2, value=f"=SUMIFS(経費管理!G:G,経費管理!I:I,A{row},経費管理!A:A,\"<>合計\")").number_format = YEN_FORMAT
        ws.cell(row=row, column=3, value=f"=SUMIFS(経費管理!H:H,経費管理!I:I,A{row},経費管理!A:A,\"<>合計\")").number_format = YEN_FORMAT
        row += 1

    data_end_row = ws.max_row
    if data_end_row < 2:
        data_end_row = 1
    totals_row = data_end_row + 1
    ensure_totals_row_formulas(
        ws,
        label_column=1,
        sum_columns=[2, 3],
        data_start_row=2,
        data_end_row=data_end_row,
        totals_row=totals_row,
    )

    apply_excel_table(
        ws,
        'ETaxExpenseByCategory',
        headers=headers,
        show_totals=True,
        totals_map={2: 'sum', 3: 'sum'},
    )

    # Profit/Loss summary for e-Tax
    ws_pl = ensure_sheet(wb, 'eTax_損益サマリ')
    ws_pl.delete_rows(1, ws_pl.max_row)
    ws_pl.append(['項目', '金額'])

    rows = [
        ('売上高（税抜）', '=SUMIF(売上表!A:A,"<>合計",売上表!D:D)'),
        ('売上消費税', '=SUMIF(売上表!A:A,"<>合計",売上表!E:E)'),
        ('経費合計（税抜）', '=SUMIF(経費管理!A:A,"<>合計",経費管理!G:G)'),
        ('経費消費税', '=SUMIF(経費管理!A:A,"<>合計",経費管理!H:H)'),
        ('営業利益（税抜）', '=B2-B4'),
        ('消費税納付見込', '=MAX(0,B3-B5)'),
        ('純利益（税引後）', '=B6-B7'),
    ]

    for label, formula in rows:
        ws_pl.append([label, None])
        ws_pl.cell(row=ws_pl.max_row, column=2, value=formula).number_format = YEN_FORMAT

    set_border(ws_pl, ws_pl.max_row, 2)
    ws_pl.column_dimensions['A'].width = 22
    ws_pl.column_dimensions['B'].width = 16



def ensure_totals_row_formulas(
    ws,
    *,
    label_column: int,
    sum_columns: list[int],
    data_start_row: int,
    data_end_row: int,
    totals_row: int,
    currency_format: str = YEN_FORMAT,
    label: str = '合計',
) -> None:
    ws.cell(row=totals_row, column=label_column, value=label)

    for col in sum_columns:
        cell = ws.cell(row=totals_row, column=col)
        cell.number_format = currency_format
        col_letter = get_column_letter(col)
        if data_end_row >= data_start_row:
            cell.value = f"=SUM({col_letter}{data_start_row}:{col_letter}{data_end_row})"
        else:
            cell.value = 0


def iter_account_master_accounts(wb) -> list[str]:
    if '勘定科目マスタ' not in wb.sheetnames:
        return []
    ws = wb['勘定科目マスタ']
    accounts: list[str] = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip():
            accounts.append(v.strip())
    return accounts



def update_expense_sheet(
    wb,
    folders: list[Path],
    mode: str,
) -> list[ExpenseRow]:
    ws = ensure_sheet(wb, '経費管理')
    headers = ['日付', '勘定科目', '金額', '摘要', 'リンク', '消費税率', '税抜金額', '消費税額', 'eTax区分']

    if ws.cell(row=1, column=1).value in (None, ''):
        write_headers(ws, headers)
    else:
        ensure_headers(ws, headers)

    if mode == 'rebuild':
        clear_data_rows(ws)
        remove_table_if_exists(ws, 'ExpenseTable')
        existing = set()
    else:
        existing = read_existing_link_texts(ws, link_col=5)

    existing_table_end_row = None
    if mode == 'append' and 'ExpenseTable' in ws.tables:
        ref = ws.tables['ExpenseTable'].ref
        m = re.search(r':[A-Z]+(\d+)$', str(ref))
        if m:
            existing_table_end_row = int(m.group(1))

    rows: list[ExpenseRow] = []
    for folder in folders:
        for pdf in iter_pdfs(folder):
            parsed = parse_expense_filename(pdf.name)
            if parsed is None:
                continue
            if parsed.file_name in existing:
                continue
            rows.append(
                ExpenseRow(
                    **{**parsed.__dict__, 'file_uri': pdf.resolve().as_uri()},
                )
            )
    rows.sort(key=lambda r: r.date)

    # 追記の場合は、既存テーブルの合計行（最終行）の直前に行を挿入して追加する
    if mode == 'append' and existing_table_end_row is not None and existing_table_end_row >= 2:
        start_row = existing_table_end_row
        if rows:
            ws.insert_rows(start_row, amount=len(rows))
    else:
        start_row = ws.max_row + 1
    for idx, r in enumerate(rows, start=0):
        excel_row = start_row + idx

        ws.cell(row=excel_row, column=1, value=r.date).number_format = DATE_FORMAT
        ws.cell(row=excel_row, column=2, value=r.account)

        c3 = ws.cell(row=excel_row, column=3, value=r.amount_incl_tax)
        c3.number_format = YEN_FORMAT

        ws.cell(row=excel_row, column=4, value=r.description)

        c5 = ws.cell(row=excel_row, column=5, value=r.file_name)
        c5.hyperlink = r.file_uri
        c5.style = 'Hyperlink'

        ws.cell(row=excel_row, column=6, value=r.tax_rate_display)

        # 税抜/税額はExcelに計算を委譲する（消費税率は "10%" のような表記）
        c7 = ws.cell(
            row=excel_row,
            column=7,
            value=(
                f"=IFERROR(ROUND(C{excel_row}/"
                f"(1+VALUE(SUBSTITUTE(F{excel_row},\"%\",\"\"))/100),0),C{excel_row})"
            ),
        )
        c7.number_format = YEN_FORMAT

        c8 = ws.cell(row=excel_row, column=8, value=f"=C{excel_row}-G{excel_row}")
        c8.number_format = YEN_FORMAT

        # eTax区分（勘定科目マスタから参照。未設定は空）
        ws.cell(
            row=excel_row,
            column=9,
            value=f"=IFERROR(VLOOKUP($B{excel_row},'勘定科目マスタ'!$A:$B,2,FALSE),\"\")",
        )

    if ws.max_row >= 1:
        set_border(ws, ws.max_row, len(headers))


    # 合計行を必ず作る（表示が空でも数値が見えるようSUM式を入れる）
    data_end_row = ws.max_row
    if data_end_row < 2:
        data_end_row = 1
    totals_row = data_end_row + 1
    # 既に最終行が合計ならそこを使う（appendで更新するケース）
    if ws.cell(row=ws.max_row, column=1).value == '合計':
        totals_row = ws.max_row
        data_end_row = totals_row - 1
    ensure_totals_row_formulas(
        ws,
        label_column=1,
        sum_columns=[3, 7, 8],
        data_start_row=2,
        data_end_row=data_end_row,
        totals_row=totals_row,
    )
    apply_excel_table(
        ws,
        'ExpenseTable',
        headers=headers,
        show_totals=True,
        totals_map={3: 'sum', 7: 'sum', 8: 'sum'},
    )

    return rows


def update_sales_sheet(
    wb,
    folder: Path,
    mode: str,
) -> list[SalesRow]:
    ws = ensure_sheet(wb, '売上表')
    headers = ['日付', '顧客名', '金額（税込）', '税抜金額', '消費税額', 'リンク']

    if ws.cell(row=1, column=1).value in (None, ''):
        write_headers(ws, headers)
    else:
        ensure_headers(ws, headers)

    if mode == 'rebuild':
        clear_data_rows(ws)
        remove_table_if_exists(ws, 'SalesTable')
        existing = set()
    else:
        existing = read_existing_link_texts(ws, link_col=6)

    rows: list[SalesRow] = []
    for pdf in iter_pdfs(folder):
        parsed = parse_sales_filename(pdf.name)
        if parsed is None:
            continue
        file_date, amount, client = parsed
        if pdf.name in existing:
            continue

        rows.append(
            SalesRow(
                date=file_date,
                client=f"{client}様",
                amount_incl_tax=amount,
                file_name=pdf.name,
                file_uri=pdf.resolve().as_uri(),
            )
        )
    rows.sort(key=lambda r: r.date)

    existing_table_end_row = None
    if mode == 'append' and 'SalesTable' in ws.tables:
        ref = ws.tables['SalesTable'].ref
        m = re.search(r':[A-Z]+(\d+)$', str(ref))
        if m:
            existing_table_end_row = int(m.group(1))

    # 追記の場合は、既存テーブルの合計行（最終行）の直前に行を挿入して追加する
    if mode == 'append' and existing_table_end_row is not None and existing_table_end_row >= 2:
        start_row = existing_table_end_row
        if rows:
            ws.insert_rows(start_row, amount=len(rows))
    else:
        start_row = ws.max_row + 1
    for idx, r in enumerate(rows, start=0):
        excel_row = start_row + idx

        ws.cell(row=excel_row, column=1, value=r.date).number_format = DATE_FORMAT
        ws.cell(row=excel_row, column=2, value=r.client)

        c3 = ws.cell(row=excel_row, column=3, value=r.amount_incl_tax)
        c3.number_format = YEN_FORMAT

        # 税抜/税額はExcelに計算を委譲（売上は税率一律10%）
        c4 = ws.cell(row=excel_row, column=4, value=f"=ROUND(C{excel_row}/1.1,0)")
        c4.number_format = YEN_FORMAT

        c5 = ws.cell(row=excel_row, column=5, value=f"=C{excel_row}-D{excel_row}")
        c5.number_format = YEN_FORMAT

        c6 = ws.cell(row=excel_row, column=6, value=r.file_name)
        c6.hyperlink = r.file_uri
        c6.style = 'Hyperlink'

    if ws.max_row >= 1:
        set_border(ws, ws.max_row, len(headers))


    data_end_row = ws.max_row
    if data_end_row < 2:
        data_end_row = 1
    totals_row = data_end_row + 1
    if ws.cell(row=ws.max_row, column=1).value == '合計':
        totals_row = ws.max_row
        data_end_row = totals_row - 1
    ensure_totals_row_formulas(
        ws,
        label_column=1,
        sum_columns=[3, 4, 5],
        data_start_row=2,
        data_end_row=data_end_row,
        totals_row=totals_row,
    )
    apply_excel_table(
        ws,
        'SalesTable',
        headers=headers,
        show_totals=True,
        totals_map={3: 'sum', 4: 'sum', 5: 'sum'},
    )

    return rows


def update_profit_sheet_with_formulas(wb) -> None:
    # 損益計算書（Excel関数で計算）
    # ※合計行（"合計"）が存在しても二重計上しないよう、SUMIFで除外する。
    ws = ensure_sheet(wb, '損益計算書')

    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)

    rows = [
        ('売上高（税抜）', '=SUMIF(売上表!A:A,"<>合計",売上表!D:D)'),
        ('売上消費税', '=SUMIF(売上表!A:A,"<>合計",売上表!E:E)'),
        ('経費合計（税抜）', '=SUMIF(経費管理!A:A,"<>合計",経費管理!G:G)'),
        ('経費消費税', '=SUMIF(経費管理!A:A,"<>合計",経費管理!H:H)'),
        ('営業利益（税抜）', '=B2-B4'),
        ('納税予定額（消費税）', '=MAX(0,B2-B4)'),
        ('純利益（税引後）', '=B6-B7'),
    ]

    for label, formula in rows:
        ws.append([label, None])
        cell = ws.cell(row=ws.max_row, column=2, value=formula)
        cell.number_format = YEN_FORMAT

    set_border(ws, ws.max_row, 2)
    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 16



def update_blue_summary_sheets_with_formulas(wb, *, year: int) -> None:
    # 経費 科目別集計（一覧=勘定科目マスタ、集計=SUMIFS/COUNTIFS）
    ws_exp = ensure_sheet(wb, '経費_科目別集計')
    ws_exp.delete_rows(1, ws_exp.max_row)
    headers = ['勘定科目', '件数', '金額（税込）合計', '税抜金額合計', '消費税額合計']
    write_headers(ws_exp, headers)

    accounts = iter_account_master_accounts(wb)
    row = 2
    for account in accounts:
        ws_exp.cell(row=row, column=1, value=account)
        ws_exp.cell(row=row, column=2, value=f"=COUNTIFS(経費管理!B:B,$A{row},経費管理!A:A,\"<>合計\")")
        ws_exp.cell(row=row, column=3, value=f"=SUMIFS(経費管理!C:C,経費管理!B:B,$A{row},経費管理!A:A,\"<>合計\")").number_format = YEN_FORMAT
        ws_exp.cell(row=row, column=4, value=f"=SUMIFS(経費管理!G:G,経費管理!B:B,$A{row},経費管理!A:A,\"<>合計\")").number_format = YEN_FORMAT
        ws_exp.cell(row=row, column=5, value=f"=SUMIFS(経費管理!H:H,経費管理!B:B,$A{row},経費管理!A:A,\"<>合計\")").number_format = YEN_FORMAT
        row += 1

    data_end_row = ws_exp.max_row
    if data_end_row < 2:
        data_end_row = 1
    totals_row = data_end_row + 1
    ensure_totals_row_formulas(
        ws_exp,
        label_column=1,
        sum_columns=[3, 4, 5],
        data_start_row=2,
        data_end_row=data_end_row,
        totals_row=totals_row,
    )
    apply_excel_table(ws_exp, 'ExpenseByAccount', headers=headers, show_totals=True, totals_map={3: 'sum', 4: 'sum', 5: 'sum'})

    # 月別集計（集計=SUMIFS 日付条件）
    ws_m = ensure_sheet(wb, '月別集計')
    ws_m.delete_rows(1, ws_m.max_row)
    headers_m = ['月', '売上税抜', '売上消費税', '経費税抜', '経費消費税', '利益（税抜）', '消費税納付見込']
    write_headers(ws_m, headers_m)

    for m in range(1, 13):
        r = m + 1
        ws_m.cell(row=r, column=1, value=f"{m}月")

        next_year = year + 1 if m == 12 else year
        next_month = 1 if m == 12 else (m + 1)

        sales_ex = (
            f"=SUMIFS(売上表!D:D,売上表!A:A,\">=\"&DATE({year},{m},1),"
            f"売上表!A:A,\"<\"&DATE({next_year},{next_month},1))"
        )
        sales_tax = (
            f"=SUMIFS(売上表!E:E,売上表!A:A,\">=\"&DATE({year},{m},1),"
            f"売上表!A:A,\"<\"&DATE({next_year},{next_month},1))"
        )
        exp_ex = (
            f"=SUMIFS(経費管理!G:G,経費管理!A:A,\">=\"&DATE({year},{m},1),"
            f"経費管理!A:A,\"<\"&DATE({next_year},{next_month},1))"
        )
        exp_tax = (
            f"=SUMIFS(経費管理!H:H,経費管理!A:A,\">=\"&DATE({year},{m},1),"
            f"経費管理!A:A,\"<\"&DATE({next_year},{next_month},1))"
        )

        ws_m.cell(row=r, column=2, value=sales_ex).number_format = YEN_FORMAT
        ws_m.cell(row=r, column=3, value=sales_tax).number_format = YEN_FORMAT
        ws_m.cell(row=r, column=4, value=exp_ex).number_format = YEN_FORMAT
        ws_m.cell(row=r, column=5, value=exp_tax).number_format = YEN_FORMAT
        ws_m.cell(row=r, column=6, value=f"=B{r}-D{r}").number_format = YEN_FORMAT
        ws_m.cell(row=r, column=7, value=f"=MAX(0,C{r}-E{r})").number_format = YEN_FORMAT

    ensure_totals_row_formulas(ws_m, label_column=1, sum_columns=[2, 3, 4, 5, 6, 7], data_start_row=2, data_end_row=13, totals_row=14)
    apply_excel_table(ws_m, 'MonthlySummary', headers=headers_m, show_totals=True, totals_map={2: 'sum', 3: 'sum', 4: 'sum', 5: 'sum', 6: 'sum', 7: 'sum'})


def update_bs_sheets_with_formulas(wb) -> None:
    # 貸借対照表（BS）を“Excel関数で計算”できるように雛形を作る。
    # ※領収書/請求書PDFだけでは期末残高（預金残高等）が分からないため、`BS_入力` に残高を手入力する方式。

    # 入力（残高）
    ws_in = ensure_sheet(wb, 'BS_入力')

    # preserve existing amounts by (区分,科目)
    saved_amounts: dict[tuple[str, str], object] = {}
    for r in range(2, ws_in.max_row + 1):
        k1 = ws_in.cell(row=r, column=1).value
        k2 = ws_in.cell(row=r, column=2).value
        v = ws_in.cell(row=r, column=3).value
        if isinstance(k1, str) and isinstance(k2, str) and k1 and k2:
            saved_amounts[(k1, k2)] = v
    if ws_in.max_row > 0:
        ws_in.delete_rows(1, ws_in.max_row)

    headers = ['区分', '科目', '金額']
    write_headers(ws_in, headers)

    defaults = [
        ('資産', '現金', None),
        ('資産', '普通預金', None),
        ('資産', '売掛金', None),
        ('資産', '未収金', None),
        ('資産', '前払費用', None),
        ('資産', 'その他資産', None),
        ('負債', '未払金', None),
        ('負債', '未払費用', None),
        ('負債', '預り金', None),
        ('負債', '借入金', None),
        ('負債', 'その他負債', None),
        ('資本', '元入金', None),
        ('資本', '事業主借', None),
        ('資本', '事業主貸', None),
    ]

    for k1, k2, _ in defaults:
        ws_in.append([k1, k2, saved_amounts.get((k1, k2))])

    apply_excel_table(ws_in, 'BSInputs', headers=headers, show_totals=False)

    # BS本体
    ws = ensure_sheet(wb, '貸借対照表')
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)

    ws.append(['貸借対照表（期末）', None])
    ws.append(['資産の部', None])

    asset_lines = ['現金', '普通預金', '売掛金', '未収金', '前払費用', 'その他資産']
    row = ws.max_row + 1
    for name in asset_lines:
        ws.append([name, None])
        ws.cell(row=row, column=2, value=f"=SUMIFS(BS_入力!C:C,BS_入力!A:A,\"資産\",BS_入力!B:B,A{row})").number_format = YEN_FORMAT
        row += 1

    ws.append(['資産合計', None])
    asset_total_row = ws.max_row
    ws.cell(row=asset_total_row, column=2, value=f"=SUM(B3:B{asset_total_row-1})").number_format = YEN_FORMAT

    ws.append(['負債の部', None])
    liab_lines = ['未払金', '未払費用', '預り金', '借入金', 'その他負債']
    row = ws.max_row + 1
    liab_start_row = row
    for name in liab_lines:
        ws.append([name, None])
        ws.cell(row=row, column=2, value=f"=SUMIFS(BS_入力!C:C,BS_入力!A:A,\"負債\",BS_入力!B:B,A{row})").number_format = YEN_FORMAT
        row += 1

    ws.append(['負債合計', None])
    liab_total_row = ws.max_row
    ws.cell(row=liab_total_row, column=2, value=f"=SUM(B{liab_start_row}:B{liab_total_row-1})").number_format = YEN_FORMAT

    ws.append(['資本の部', None])
    equity_lines = ['元入金', '事業主借', '事業主貸']
    row = ws.max_row + 1
    equity_start_row = row
    for name in equity_lines:
        ws.append([name, None])
        ws.cell(row=row, column=2, value=f"=SUMIFS(BS_入力!C:C,BS_入力!A:A,\"資本\",BS_入力!B:B,A{row})").number_format = YEN_FORMAT
        row += 1

    ws.append(['当期純利益（税引後）', None])
    profit_row = ws.max_row
    ws.cell(
        row=profit_row,
        column=2,
        value="=IFERROR(VLOOKUP(\"純利益（税引後）\",'損益計算書'!A:B,2,FALSE),0)",
    ).number_format = YEN_FORMAT

    ws.append(['資本合計', None])
    equity_total_row = ws.max_row
    ws.cell(row=equity_total_row, column=2, value=f"=SUM(B{equity_start_row}:B{equity_total_row-1})").number_format = YEN_FORMAT

    ws.append(['負債・資本合計', None])
    total_le_row = ws.max_row
    ws.cell(row=total_le_row, column=2, value=f"=B{liab_total_row}+B{equity_total_row}").number_format = YEN_FORMAT

    ws.append(['差額チェック（資産-負債資本）', None])
    diff_row = ws.max_row
    ws.cell(row=diff_row, column=2, value=f"=B{asset_total_row}-B{total_le_row}").number_format = YEN_FORMAT

    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 18
    set_border(ws, ws.max_row, 2)
    ws.cell(row=1, column=1).font = Font(bold=True)
    ws.cell(row=2, column=1).font = Font(bold=True)
    ws.cell(row=asset_total_row, column=1).font = Font(bold=True)
    ws.cell(row=liab_total_row, column=1).font = Font(bold=True)
    ws.cell(row=equity_total_row, column=1).font = Font(bold=True)
    ws.cell(row=total_le_row, column=1).font = Font(bold=True)



def main() -> int:
    load_dotenv()

    parser = argparse.ArgumentParser(description='AutoTaxHelper: PDFファイル名からExcelを更新します')
    parser.add_argument('--workbook', default=os.getenv('AUTOTAX_WORKBOOK'), help='更新対象のExcel（.xlsx/.xlsm）')
    parser.add_argument('--base-dir', default=os.getenv('AUTOTAX_BASE_DIR'), help='領収書管理フォルダ（年フォルダの親）')
    parser.add_argument('--expense-folder', default=os.getenv('AUTOTAX_EXPENSE_FOLDER_TEMPLATE'), help='経費フォルダ（例: G:\\\\...\\{year}年\\経費）')
    parser.add_argument('--sales-folder', default=os.getenv('AUTOTAX_SALES_FOLDER_TEMPLATE'), help='請求書フォルダ（例: G:\\\\...\\{year}年\\請求書）')
    parser.add_argument('--expense-extra-folders', default=os.getenv('AUTOTAX_EXPENSE_EXTRA_FOLDERS', ''), help='追加で経費として取り込むフォルダ（カンマ/改行区切り）')

    parser.add_argument('--year', type=int, default=int(os.getenv('AUTOTAX_YEAR') or dt.date.today().year), help='対象年（未指定なら今年）')
    parser.add_argument('--year-suffix', default=os.getenv('AUTOTAX_YEAR_SUFFIX', '年'), help='年フォルダのサフィックス')
    parser.add_argument('--expense-subdir', default=os.getenv('AUTOTAX_EXPENSE_SUBDIR', '経費'))
    parser.add_argument('--sales-subdir', default=os.getenv('AUTOTAX_SALES_SUBDIR', '請求書'))
    parser.add_argument('--mode', choices=('rebuild', 'append'), default='rebuild', help='rebuild: 作り直し / append: 追記')
    parser.add_argument('--dry-run', action='store_true', help='Excelを書き換えず、件数だけ表示')
    parser.add_argument('--prune-masters', action='store_true', default=(os.getenv('AUTOTAX_PRUNE_MASTERS','')=='1'), help='勘定科目マスタから未使用科目を削除（rebuild向け）')

    args = parser.parse_args()

    if not args.workbook:
        raise SystemExit('--workbook または AUTOTAX_WORKBOOK が必要です')
    if not args.base_dir and (not args.expense_folder or not args.sales_folder):
        raise SystemExit('--base-dir（または AUTOTAX_BASE_DIR）か、--expense-folder と --sales-folder が必要です')

    workbook_path = Path(args.workbook).expanduser()

    base_dir = Path(apply_path_map(args.base_dir)).expanduser() if args.base_dir else None
    year_dir = (base_dir / f"{args.year}{args.year_suffix}") if base_dir else None

    expense_dir = (resolve_dir_from_template(args.expense_folder, args.year, args.year_suffix)
                  if args.expense_folder
                  else (year_dir / args.expense_subdir))
    sales_dir = (resolve_dir_from_template(args.sales_folder, args.year, args.year_suffix)
                if args.sales_folder
                else (year_dir / args.sales_subdir))

    extra_expense_dirs = parse_extra_folders(args.expense_extra_folders, args.year, args.year_suffix)
    expense_dirs = [expense_dir]
    for d in extra_expense_dirs:
        if d.exists():
            expense_dirs.append(d)
        else:
            print(f"[warn] 追加経費フォルダが見つかりません（無視します）: {d}")

    if os.name != 'nt':
        map_from = (os.getenv('AUTOTAX_PATH_MAP_FROM') or '').strip()
        map_to = (os.getenv('AUTOTAX_PATH_MAP_TO') or '').strip()
        for dir_path, label in ((expense_dir, '経費'), (sales_dir, '請求書')):
            if re.match(r'^[A-Za-z]:[\\/]', str(dir_path)) and (not map_from or not map_to):
                raise SystemExit(
                    f"{label}フォルダがWindowsのドライブパスになっています: {dir_path}\n"
                    "Macではそのまま参照できないため、.env に AUTOTAX_PATH_MAP_FROM/TO を設定してください。\n"
                    "例: AUTOTAX_PATH_MAP_FROM=G:\\\\マイドライブ\\\\領収書管理\\\\ / AUTOTAX_PATH_MAP_TO=/Users/.../領収書管理/"
                )

    if not expense_dir.exists():
        raise SystemExit(f"経費フォルダが見つかりません: {expense_dir}")
    if not sales_dir.exists():
        raise SystemExit(f"請求書フォルダが見つかりません: {sales_dir}")

    if workbook_path.exists():
        keep_vba = workbook_path.suffix.lower() == '.xlsm'
        wb = load_workbook(workbook_path, keep_vba=keep_vba)
    else:
        wb = Workbook()
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])

    expense_rows = update_expense_sheet(wb, expense_dirs, mode=args.mode)
    sales_rows = update_sales_sheet(wb, sales_dir, mode=args.mode)

    # appendでもマスタが正しく更新されるよう、経費管理シートから勘定科目を拾う（数値計算はしない）
    exp_ws = wb['経費管理']
    accounts: list[str] = []
    max_row = exp_ws.max_row
    if max_row >= 2 and exp_ws.cell(row=max_row, column=1).value == '合計':
        max_row -= 1
    for r in range(2, max_row + 1):
        v = exp_ws.cell(row=r, column=2).value
        if isinstance(v, str) and v.strip():
            accounts.append(v.strip())

    ensure_account_master(
        wb,
        accounts,
        prune=(args.prune_masters and args.mode == 'rebuild'),
        rebuild=(args.mode == 'rebuild'),
    )
    ensure_etax_category_master(wb)
    update_profit_sheet_with_formulas(wb)
    update_etax_sheets_with_formulas(wb)
    update_bs_sheets_with_formulas(wb)
    update_blue_summary_sheets_with_formulas(wb, year=args.year)

    print(f"経費: {len(expense_rows)}件 / 売上: {len(sales_rows)}件（mode={args.mode}）")

    if args.dry_run:
        print('dry-run のため保存しません')
        return 0

    # Excelで開いたときに数式を必ず再計算させる
    try:
        wb.calculation.calcMode = 'auto'
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    wb.save(workbook_path)
    print(f"保存しました: {workbook_path}")
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
