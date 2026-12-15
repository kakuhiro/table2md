"""表を Markdown (GFM) として書き出す。入力形式には依存しない。"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from typing import TextIO

from openpyxl.utils import get_column_letter

from .base import Cell, ConversionError, Document, NumericText, Table, is_blank

_SPECIAL = re.compile(r"[\\|`*_~<&\[\r\n]")
_LOOSE_UNDERSCORE = r"(?<![^\W_])_|_(?![^\W_])"  # gene_name のような語中の _ は除く
_ESCAPABLE = re.compile(
    r"(?P<newline>\r\n|\r|\n)"
    r"|(?P<always>\||\\(?=[!-/:-@\[-`{-~\r\n]|\Z)|<(?=[A-Za-z/!?])|&(?=\#?\w+;))"
    rf"|(?P<paired>[*`~\[]|{_LOOSE_UNDERSCORE})"
)


def escape_text(text: str) -> str:
    """表示したときに元の文字列へ戻るようにエスケープする。

    そのままでも記法として解釈されない文字（p<0.05 の < や、1 つだけの * など）には
    触れず、Markdown を直接読んだり検索したりしやすい状態を保つ。
    """
    if not _SPECIAL.search(text):
        return text
    active = {
        "*": text.count("*") >= 2 and not re.fullmatch(r"[* \t]+", text),
        "`": text.count("`") >= 2,
        "~": text.count("~") >= 2,
        "[": "](" in text,
        "_": len(re.findall(_LOOSE_UNDERSCORE, text)) >= 2,
    }

    def replace(match: re.Match[str]) -> str:
        char = match[0]
        if match["newline"]:
            return "<br>"
        if match["always"] or active[char]:
            return "\\" + char
        return char

    return _ESCAPABLE.sub(replace, text)


def format_cell(value: Cell) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return escape_text(value)
    if isinstance(value, bool):  # bool は int の一種なので先に調べる
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return repr(value)  # 丸めず、読み戻すと同じ値になる最短の表記
    if isinstance(value, dt.datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, dt.timedelta):
        return _format_duration(value)
    raise TypeError(f"未対応の値の型です: {type(value).__name__}")


def _format_duration(value: dt.timedelta) -> str:
    sign = "-" if value < dt.timedelta() else ""
    value = abs(value)
    minutes, seconds = divmod(value.days * 86400 + value.seconds, 60)
    hours, minutes = divmod(minutes, 60)
    fraction = f".{value.microseconds:06d}" if value.microseconds else ""
    return f"{sign}{hours}:{minutes:02d}:{seconds:02d}{fraction}"


@dataclass(frozen=True)
class Shape:
    rows: int
    columns: int
    numeric_columns: frozenset[int]


def measure(table: Table, *, first_row_is_header: bool) -> Shape:
    """全行を 1 回読み、データがある範囲と、数値だけの列を調べる。"""
    rows = columns = 0
    numeric: set[int] = set()
    other: set[int] = set()
    for row_index, row in enumerate(table.rows()):
        is_header = first_row_is_header and row_index == 0
        for column, value in enumerate(row):
            if is_blank(value):
                continue
            rows = row_index + 1
            if column >= columns:
                columns = column + 1
            if not is_header:
                (numeric if type(value) in (int, float, NumericText) else other).add(column)
    return Shape(rows, columns, frozenset(numeric - other))


def write_text_document(out: TextIO, source_name: str, document: Document) -> None:
    out.write(heading(1, f"元ファイル: {source_name}") + "\n\n")
    for warning in document.warnings:
        out.write(f"> 注意: {escape_text(warning)}\n\n")
    out.write((document.text or "（文字なし）") + "\n")


def write_document(out: TextIO, source_name: str, table: Table, shape: Shape, *, first_row_is_header: bool) -> None:
    out.write(heading(1, f"元ファイル: {source_name}") + "\n\n")
    if table.name is not None:
        out.write(heading(2, f"シート: {table.name}") + "\n\n")
    for warning in table.warnings:
        out.write(f"> 注意: {escape_text(warning)}\n\n")
    for note in table.notes:
        out.write(f"> {escape_text(note)}\n\n")
    if shape.rows == 0:
        out.write("（データなし）\n")
        return

    separator = ["---:" if c in shape.numeric_columns else "---" for c in range(shape.columns)]
    if not first_row_is_header:
        out.write(_line([get_column_letter(c + 1) for c in range(shape.columns)]))
        out.write(_line(separator))

    written = 0
    for row in table.rows():
        if written == shape.rows:
            break
        if not all(map(is_blank, row[shape.columns :])):
            raise ConversionError("変換中に元ファイルの内容が変わりました。もう一度実行してください")
        cells = [format_cell(value) for value in row[: shape.columns]]
        cells += [""] * (shape.columns - len(cells))
        out.write(_line(cells))
        if first_row_is_header and written == 0:
            out.write(_line(separator))
        written += 1
    if written != shape.rows:
        raise ConversionError("変換中に元ファイルの内容が変わりました。もう一度実行してください")


def _escape_line(text: str) -> str:
    return escape_text(text).replace(r"\|", "|")  # | に意味があるのは表の中だけ


def heading(level: int, text: str) -> str:
    # 末尾の # は見出しの閉じ記号とみなされて消えるため、エスケープする。
    escaped = re.sub(r"#(?=#*\s*$)", r"\\#", _escape_line(" ".join(text.split("\n"))))
    return f"{'#' * min(level, 6)} {escaped}"


def format_paragraph(text: str) -> str:
    """本文の段落。段落内の改行は残し、行頭が見出しや区切り線と解釈されるのを防ぐ。"""
    lines = [_escape_line(line.strip()) for line in text.split("\n")]
    return "  \n".join(re.sub(r"^(?=#{1,6}(\s|$)|>|[-+*]\s|(-{3,}|={3,})$)", r"\\", line) for line in lines if line)


def bullet(depth: int, text: str, label: str = "") -> str:
    """箇条書き。label は Word が付けている番号（"1." や "a)" など）。"""
    content = "<br>".join(_escape_line(line.strip()) for line in text.split("\n") if line.strip())
    if re.fullmatch(r"\d+[.)]", label):
        return f"{'   ' * depth}{label} {content}"
    return f"{'   ' * depth}- {label} {content}" if label else f"{'   ' * depth}- {content}"


def join_blocks(blocks: Iterable[str]) -> str:
    """段落や表を空行で区切ってつなぐ。続いた箇条書きの間は空けない。"""
    text = ""
    was_item = False
    for block in filter(None, blocks):
        is_item = re.match(r" *(-|\d+[.)]) ", block) is not None
        text += ("\n" if was_item and is_item else "\n\n") + block if text else block
        was_item = is_item
    return text


def format_table(rows: Sequence[Sequence[Cell]]) -> str:
    """メモリ上の小さな表。1 行目を見出しにする。"""
    width = max((i + 1 for row in rows for i, v in enumerate(row) if not is_blank(v)), default=0)
    rows = [[*row, *[None] * (width - len(row))][:width] for row in rows if not all(map(is_blank, row))]
    if not rows:
        return ""
    numeric = [
        any(not is_blank(row[c]) for row in rows[1:])
        and all(is_blank(row[c]) or type(row[c]) in (int, float, NumericText) for row in rows[1:])
        for c in range(width)
    ]
    lines = [_line([format_cell(v) for v in row]) for row in rows]
    lines.insert(1, _line(["---:" if n else "---" for n in numeric]))
    return "".join(lines).rstrip("\n")


def _line(cells: Sequence[str]) -> str:
    return f"| {' | '.join(cells)} |\n"
