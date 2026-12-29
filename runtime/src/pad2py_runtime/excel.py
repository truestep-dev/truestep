"""Excel の部品(openpyxl)。"""

import os
from typing import Any

import openpyxl


class _WorkbookUnconverted(BaseException):  # 生成した TryCatch(except Exception)に捕まらずに止める
    pass


def _workbook_for_write(path: str, sheet: str):
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
    elif "\\" in path and os.sep != "\\":
        raise _WorkbookUnconverted(
            f"Write Range/Write Cell: Windows path on this OS, not creating a workbook: {path!r}"
        )
    elif path.lower().endswith(".xlsx"):
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        wb = openpyxl.Workbook()
        wb.remove(wb.worksheets[0])  # 新しいブックの唯一のシート(active)
    elif path.lower().endswith((".xlsm", ".xltx", ".xltm")):
        raise _WorkbookUnconverted(
            f"Write Range/Write Cell: creating a workbook other than .xlsx is not supported: {path!r}"
        )
    else:
        raise ValueError(f"Extension of {path!r} is not supported")  # UiPath は ArgumentException
    if sheet in wb.sheetnames:
        return wb, wb[sheet]
    if sheet.lower() in (name.lower() for name in wb.sheetnames):
        raise _WorkbookUnconverted(f"Write Range/Write Cell: sheet name differs only in case (not measured): {sheet!r}")
    return wb, wb.create_sheet(sheet)


# 知見448(UiPath.Excel.Activities 2.11.4・2.24.3 の WorkbookApplication.SetSheet): スコープの中の活動はシート名を
# 大文字小文字を区別せずに探して Activate し、無ければ CreateNew(Write Cell・Write Range・Append Range)なら
# Sheets.Add(アクティブなシートの前に足す)で作って名前を付け、ほかは ExcelException。
def _scope_worksheet(wb: Any, sheet: str, create: bool) -> Any:
    if wb.chartsheets:
        # shortcut: チャートシートは openpyxl の index・選択の印がワークシートと別、実例が出たら位置を揃える
        raise _WorkbookUnconverted(f"Excel scope: workbook with chart sheets (not converted): {sheet!r}")
    if sheet in wb.sheetnames:
        ws = wb[sheet]
    elif sheet.lower() in (name.lower() for name in wb.sheetnames):
        # shortcut: Python の lower と .NET の ToLowerInvariant の差を確かめていない、実例が出たら比べる
        raise _WorkbookUnconverted(f"Excel scope: sheet name differs only in case (not converted): {sheet!r}")
    elif not create:
        raise KeyError(f"Worksheet {sheet} does not exist.")
    elif not sheet or len(sheet) > 31 or sheet[0] == "'" or sheet[-1] == "'" or sheet.lower() == "history" \
            or any(c in ":\\/?*[]" or ord(c) > 0xFFFF for c in sheet):  # BMP の外は UTF-16 の長さを確かめていない
        # Excel は名前を付ける所で失敗する(openpyxl は作ってしまう)
        raise _WorkbookUnconverted(f"Excel scope: sheet name Excel would reject: {sheet!r}")
    else:
        ws = wb.create_sheet(sheet, wb.index(wb.active))
    if ws.sheet_state != "visible":  # 隠しシートの Activate は確かめていない(openpyxl は active にできない)
        raise _WorkbookUnconverted(f"Excel scope: hidden sheet (not converted): {sheet!r}")
    wb.active = ws
    for other in wb.worksheets:  # Activate で選ばれるのは 1 枚だけ(グループの状態を残さない)
        other.sheet_view.tabSelected = other is ws
    return ws


def _write_rows(ws: Any, rows: "list[Any]", row: int, column: int, headers: bool) -> None:
    """Write Range: 辞書行を (row, column) のセルから書く。headers なら最初に列の名前の行を書く。"""
    if not rows:
        if headers:  # 知見478: UiPath は列の名前の行を書くが、辞書行の空の表は列が分からない
            raise _WorkbookUnconverted("Write Range: empty DataTable with AddHeaders (columns unknown)")
        return
    if headers:
        for j, name in enumerate(list(rows[0].keys())):
            ws.cell(row=row, column=column + j, value=name)
        row += 1
    for i, values in enumerate(rows):
        for j, value in enumerate(values.values()):
            ws.cell(row=row + i, column=column + j, value=value)


# 知見408(UiPath.Excel.Activities 2.24.3 の decompile): Modern の Write DataTable to Excel(WriteRangeX)の
# Append は、A1 から数えた使用範囲の次の行の A 列から書く(使用範囲が A1 だけで A1 が空白なら 1 行目)。
# ExcludeHeaders でなければ列の名前の行も書く。
def _append_rows_x(ws: Any, rows: "list[Any]", headers: bool) -> None:
    if not rows:  # shortcut: 辞書行の空の表は列が分からない。UiPath は列があればヘッダーだけ書き、無ければ例外
        raise _WorkbookUnconverted("WriteRangeX: empty DataTable (columns unknown)")
    if not isinstance(rows[0], dict):  # HasHeaders=False で読んだリストの行は列の名前が無い
        raise _WorkbookUnconverted("WriteRangeX: DataTable rows without column names")
    if ws.protection.sheet or ws.tables:  # Excel は保護で例外、テーブルの下は自動拡張しうる(未確認)
        raise _WorkbookUnconverted("WriteRangeX: protected sheet or sheet with tables not converted")
    row = ws.max_row + 1
    a1 = ws["A1"].value if ws.max_row == 1 and ws.max_column == 1 else 0
    # .NET の IsNullOrWhiteSpace(全角スペースも空白。Python だけが空白とみなす \x1c〜\x1f は除く)
    if a1 is None or (isinstance(a1, str) and a1.strip() == "" and not any("\x1c" <= c <= "\x1f" for c in a1)):
        row = 1
    _write_rows(ws, rows, row, 1, headers)


# 知見408: Modern の Clear Sheet/Range/Table(ClearRangeX)のシートは、使用範囲(HasHeaders なら先頭行を除く)を
# Range.Clear() する(値と書式)。使用範囲の行を消して、後の Append の行の位置も Excel と揃える。
def _clear_sheet_x(ws: Any, has_headers: bool) -> None:
    if ws.merged_cells.ranges or ws.conditional_formatting or ws.data_validations.dataValidation \
            or ws.tables or ws.auto_filter.ref or ws.protection.sheet:
        raise _WorkbookUnconverted("ClearRangeX: merged cells, formats, validations, tables, filters or protection")
    start = ws.min_row + (1 if has_headers else 0)
    if ws.max_row >= start:
        ws.delete_rows(start, ws.max_row - start + 1)


# 公開の名前(生成コードは `from pad2py_runtime import excel` で `excel.<名前>` と使う)
WorkbookUnconverted = _WorkbookUnconverted
workbook_for_write = _workbook_for_write
scope_worksheet = _scope_worksheet
write_rows = _write_rows
append_rows_x = _append_rows_x
clear_sheet_x = _clear_sheet_x
