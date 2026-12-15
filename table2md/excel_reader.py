"""Excel (.xlsx / .xlsm) の読み込み。

pandas.read_excel は全行をメモリに載せ、空欄を含む整数列を小数に変えるなど型も
動かしてしまうため、openpyxl の読み取り専用モードで 1 行ずつ読む。
"""

from __future__ import annotations

import datetime as dt
import logging
import re
import warnings
from collections.abc import Iterator
from pathlib import Path
from xml.etree.ElementTree import iterparse

import openpyxl
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter, range_boundaries

from .base import Cell, ConversionError, Reader, ReadOptions, Table, is_ole
from .merged import FilledTable, Range

log = logging.getLogger(__name__)

# 日本語版 Excel の組み込み日付書式。番号だけが保存されることがあり、openpyxl は
# これらを知らないため、補わないと日付が 45293 のような通し番号になる。
_JAPANESE_DATE_FORMATS = {
    **dict.fromkeys((27, 36, 50, 57), "[$-411]ge.m.d"),
    **dict.fromkeys((28, 29, 51, 54, 58), '[$-411]ggge"年"m"月"d"日"'),
    30: "m/d/yy",
    31: 'yyyy"年"m"月"d"日"',
    32: 'h"時"mm"分"',
    33: 'h"時"mm"分"ss"秒"',
    **dict.fromkeys((34, 52, 55), 'yyyy"年"m"月"'),
    **dict.fromkeys((35, 53, 56), 'm"月"d"日"'),
}
for _id, _format in _JAPANESE_DATE_FORMATS.items():
    BUILTIN_FORMATS.setdefault(_id, _format)

_ESCAPED_CONTROL = re.compile(r"_x(000[9ADad])_")
_FORMAT_LITERALS = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.')


class ExcelReader(Reader):
    suffixes = (".xlsx", ".xlsm")

    def tables(self, path: Path, options: ReadOptions) -> Iterator[Table]:
        if is_ole(path):
            raise ConversionError(
                "パスワードで保護されているか、旧形式 (.xls) のファイルです。"
                "Excel で保護を解除するか .xlsx で保存し直してください"
            )
        values = _load(path, data_only=True)
        try:
            formulas = _load(path, data_only=False)
            try:
                worksheets = values.worksheets
                for name in values.sheetnames:
                    if name not in {ws.title for ws in worksheets}:
                        log.warning("%s [%s]: グラフシートはセルがないため出力しません", path.name, name)
                for ws in worksheets:
                    table = ExcelTable(ws, formulas[ws.title])
                    if options.fill_merged and (ranges := _merged_ranges(ws)):
                        yield FilledTable(table, ranges)
                    else:
                        yield table
            finally:
                formulas.close()
        finally:
            values.close()


class ExcelTable(Table):
    def __init__(self, values, formulas) -> None:
        super().__init__(values.title)
        self._values = values
        self._formulas = formulas
        self._check_formulas = True

    def rows(self) -> Iterator[list[Cell]]:
        notes = []
        if self._values.sheet_state != "visible":
            notes.append("このシートは元ファイルで非表示に設定されています。")

        uncached = 0
        first_uncached = ""
        bad_dates: list[str] = []
        formula_rows = _iter_rows(self._formulas, []) if self._check_formulas else None
        for row_number, row in enumerate(_iter_rows(self._values, bad_dates), 1):
            cells = [_to_value(cell) for cell in row]
            if formula_rows is not None:
                for i, formula in enumerate(next(formula_rows)):
                    # 計算結果が空文字列の数式は data_type が "str" になる。それ以外で
                    # 値がない数式は、計算結果がファイルに保存されていない。
                    if formula.data_type == "f" and row[i].value is None and row[i].data_type != "str":
                        cells[i] = str(getattr(formula.value, "text", None) or formula.value)
                        uncached += 1
                        first_uncached = first_uncached or f"{get_column_letter(i + 1)}{row_number}"
            yield cells

        if uncached:
            notes.append(
                f"計算結果が保存されていない数式が {uncached} セルあり（最初は {first_uncached}）、"
                "値の代わりに数式を出力しました。Excel で開いて保存し直すと値になります。"
            )
        if bad_dates:
            notes.append(
                f"日付書式なのに日付として扱えない数値が {len(bad_dates)} セルあり"
                f"（最初は {bad_dates[0]}）、#VALUE! と出力しました。元ファイルを確認してください。"
            )
        self.warnings = notes
        self._check_formulas = uncached > 0  # 不要と分かれば 2 回目以降は省く


def _load(path: Path, *, data_only: bool):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # 書式など、セルの値に関係しない警告
        return openpyxl.load_workbook(path, read_only=True, data_only=data_only, keep_links=False)


def _merged_ranges(worksheet) -> list[Range]:
    # 読み取り専用モードの openpyxl は結合範囲を公開していないため、XML から直接読む。
    ranges = []
    with worksheet._get_source() as source:
        for _, element in iterparse(source):
            tag = element.tag.rpartition("}")[2]
            if tag == "mergeCell":
                ranges.append(range_boundaries(element.get("ref")))
            elif tag == "row":
                element.clear()  # 読み終えた行をメモリに残さない
    return ranges


def _iter_rows(worksheet, bad_dates: list[str]) -> Iterator[tuple]:
    # ファイルに記録されたシート範囲は誤っていることがあり、信じると行や列が欠ける。
    worksheet.reset_dimensions()
    rows = worksheet.iter_rows()
    while True:
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            row = next(rows, None)
        for w in caught:
            if match := re.match(r"Cell (\S+) is marked as a date", str(w.message)):
                bad_dates.append(match[1])
        if row is None:
            return
        yield row


def _to_value(cell) -> Cell:
    value = cell.value
    if isinstance(value, str):
        # Excel はセル内の CR などを _x000D_ という文字列で保存する。
        if "_x000" in value:
            return _ESCAPED_CONTROL.sub(lambda m: chr(int(m[1], 16)), value)
    elif isinstance(value, dt.datetime):
        # 日付だけの書式なら、存在しない 00:00:00 を付け足さない。
        if value.time() == dt.time() and not _shows_time(cell.number_format):
            return value.date()
    return value


def _shows_time(number_format: str) -> bool:
    return re.search("[hs]", _FORMAT_LITERALS.sub("", number_format), re.IGNORECASE) is not None
