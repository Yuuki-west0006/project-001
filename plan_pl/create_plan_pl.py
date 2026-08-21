#!/usr/bin/env python3
"""計画PL（損益計算書）作成ツール

科目明細（CSV）を読み込み、月次・年間の計画損益計算書を
CSVおよびExcel(.xlsx)として出力する。標準ライブラリのみで動作する。

使い方:
    python3 create_plan_pl.py 入力CSV [-o 出力ファイル(拡張子なし)] [--months 4月,5月,...]

入力CSV形式（列）:
    category, item_name, <月1>, <月2>, ... <月12>

category は以下のいずれかを指定する:
    revenue                 売上高
    cogs                     売上原価
    sga                      販売費及び一般管理費
    non_operating_income     営業外収益
    non_operating_expense    営業外費用
    extraordinary_income     特別利益
    extraordinary_loss       特別損失
    tax                      法人税等
"""

import argparse
import csv
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

DEFAULT_MONTHS = ["4月", "5月", "6月", "7月", "8月", "9月",
                  "10月", "11月", "12月", "1月", "2月", "3月"]

CATEGORY_LABELS = {
    "revenue": "売上高",
    "cogs": "売上原価",
    "sga": "販売費及び一般管理費",
    "non_operating_income": "営業外収益",
    "non_operating_expense": "営業外費用",
    "extraordinary_income": "特別利益",
    "extraordinary_loss": "特別損失",
    "tax": "法人税等",
}

REQUIRED_COLUMNS = {"category", "item_name"}


def load_items(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None:
            raise ValueError("入力ファイルが空です")
        missing = REQUIRED_COLUMNS - set(reader.fieldnames)
        if missing:
            raise ValueError(f"入力ファイルに必須列がありません: {sorted(missing)}")
        rows = list(reader)

    unknown_categories = {r["category"] for r in rows} - set(CATEGORY_LABELS)
    if unknown_categories:
        raise ValueError(f"未知のcategoryが含まれています: {sorted(unknown_categories)}")

    return rows


def to_float(value) -> float:
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except ValueError:
        return 0.0


def sum_category(rows: list[dict], months: list[str], cat: str) -> dict[str, float]:
    totals = {m: 0.0 for m in months}
    for r in rows:
        if r["category"] == cat:
            for m in months:
                totals[m] += to_float(r.get(m))
    return totals


def combine(a: dict, b: dict, sign: int = 1) -> dict:
    return {k: a[k] + sign * b[k] for k in a}


def build_plan_pl(rows: list[dict], months: list[str]) -> list[dict]:
    missing_months = [m for m in months if not rows or m not in rows[0]]
    if missing_months:
        raise ValueError(f"入力ファイルに月次列がありません: {missing_months}")

    result_rows: list[dict] = []

    def add_section_header(cat: str):
        result_rows.append({"label": CATEGORY_LABELS[cat], "is_total": False,
                             **{m: None for m in months}})

    def add_item_rows(cat: str):
        for r in rows:
            if r["category"] == cat:
                result_rows.append({
                    "label": f"　{r['item_name']}",
                    "is_total": False,
                    **{m: to_float(r.get(m)) for m in months},
                })

    def add_total_row(label: str, values: dict):
        result_rows.append({"label": label, "is_total": True, **values})

    revenue = sum_category(rows, months, "revenue")
    cogs = sum_category(rows, months, "cogs")
    gross_profit = combine(revenue, cogs, -1)
    sga = sum_category(rows, months, "sga")
    operating_income = combine(gross_profit, sga, -1)
    non_op_income = sum_category(rows, months, "non_operating_income")
    non_op_expense = sum_category(rows, months, "non_operating_expense")
    ordinary_income = combine(combine(operating_income, non_op_income), non_op_expense, -1)
    extra_income = sum_category(rows, months, "extraordinary_income")
    extra_loss = sum_category(rows, months, "extraordinary_loss")
    income_before_tax = combine(combine(ordinary_income, extra_income), extra_loss, -1)
    tax = sum_category(rows, months, "tax")
    net_income = combine(income_before_tax, tax, -1)

    add_section_header("revenue")
    add_item_rows("revenue")
    add_total_row("売上高合計", revenue)

    add_section_header("cogs")
    add_item_rows("cogs")
    add_total_row("売上原価合計", cogs)

    add_total_row("売上総利益", gross_profit)

    add_section_header("sga")
    add_item_rows("sga")
    add_total_row("販管費合計", sga)

    add_total_row("営業利益", operating_income)

    add_section_header("non_operating_income")
    add_item_rows("non_operating_income")
    add_total_row("営業外収益合計", non_op_income)

    add_section_header("non_operating_expense")
    add_item_rows("non_operating_expense")
    add_total_row("営業外費用合計", non_op_expense)

    add_total_row("経常利益", ordinary_income)

    add_section_header("extraordinary_income")
    add_item_rows("extraordinary_income")
    add_total_row("特別利益合計", extra_income)

    add_section_header("extraordinary_loss")
    add_item_rows("extraordinary_loss")
    add_total_row("特別損失合計", extra_loss)

    add_total_row("税引前当期純利益", income_before_tax)

    add_section_header("tax")
    add_item_rows("tax")
    add_total_row("法人税等合計", tax)

    add_total_row("当期純利益", net_income)

    for r in result_rows:
        values = [r[m] for m in months if r[m] is not None]
        r["合計"] = sum(values) if values else None

    return result_rows


def write_csv(result_rows: list[dict], months: list[str], out_path: Path):
    fieldnames = ["label"] + months + ["合計"]
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(fieldnames)
        for r in result_rows:
            row = [r["label"]]
            for m in months:
                row.append("" if r[m] is None else r[m])
            row.append("" if r["合計"] is None else r["合計"])
            writer.writerow(row)


# --- 最小限のxlsx出力（標準ライブラリのみで実装） ---

def _sheet_xml(result_rows: list[dict], months: list[str]) -> str:
    headers = ["科目"] + months + ["合計"]
    rows_xml = []

    def cell_xml(col_idx: int, row_idx: int, value, is_str: bool):
        col_letter = _col_letter(col_idx)
        ref = f"{col_letter}{row_idx}"
        if value is None or value == "":
            return f'<c r="{ref}"/>'
        if is_str:
            return f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'
        return f'<c r="{ref}"><v>{value}</v></c>'

    header_cells = "".join(cell_xml(i + 1, 1, h, True) for i, h in enumerate(headers))
    rows_xml.append(f'<row r="1">{header_cells}</row>')

    for row_idx, r in enumerate(result_rows, start=2):
        cells = [cell_xml(1, row_idx, r["label"], True)]
        for i, m in enumerate(months, start=2):
            cells.append(cell_xml(i, row_idx, r[m], False))
        cells.append(cell_xml(len(months) + 2, row_idx, r["合計"], False))
        rows_xml.append(f'<row r="{row_idx}">{"".join(cells)}</row>')

    sheet_data = "".join(rows_xml)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{sheet_data}</sheetData>'
        '</worksheet>'
    )


def _col_letter(col_idx: int) -> str:
    letters = ""
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def write_excel(result_rows: list[dict], months: list[str], out_path: Path):
    sheet_xml = _sheet_xml(result_rows, months)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="計画PL" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook_xml)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def main():
    parser = argparse.ArgumentParser(description="計画PL（損益計算書）作成ツール")
    parser.add_argument("input", type=Path, help="科目明細ファイル (CSV)")
    parser.add_argument("-o", "--output", type=Path, default=Path("plan_pl_output"),
                         help="出力ファイル名（拡張子なし。既定: plan_pl_output）")
    parser.add_argument("--months", type=str, default=None,
                         help="月の並び順をカンマ区切りで指定（既定: 4月始まりの会計年度）")
    args = parser.parse_args()

    months = args.months.split(",") if args.months else DEFAULT_MONTHS

    try:
        rows = load_items(args.input)
        result_rows = build_plan_pl(rows, months)
    except (ValueError, FileNotFoundError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        sys.exit(1)

    csv_path = args.output.with_suffix(".csv")
    xlsx_path = args.output.with_suffix(".xlsx")

    write_csv(result_rows, months, csv_path)
    write_excel(result_rows, months, xlsx_path)

    print(f"計画PLを出力しました: {csv_path}")
    print(f"計画PLを出力しました: {xlsx_path}")


if __name__ == "__main__":
    main()
