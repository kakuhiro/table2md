"""CSV の読み込み。

CSV には型の情報がないため、0012 や 1.50 や NA を含めてすべて元の文字のまま扱う。
"""

from __future__ import annotations

import codecs
import csv
import logging
import re
import sys
import warnings
from collections.abc import Iterator
from pathlib import Path

import pandas as pd

from .base import Cell, ConversionError, Reader, ReadOptions, Table

log = logging.getLogger(__name__)

CHUNK_ROWS = 5_000
CHUNK_BYTES = 1 << 20

_HALF_KANA = "｡-ﾟ"


class CsvReader(Reader):
    suffixes = (".csv",)

    def tables(self, path: Path, options: ReadOptions) -> Iterator[Table]:
        if options.encoding:
            encoding, note = normalize_encoding(options.encoding), None
        else:
            encoding, note = detect_encoding(path)
            log.info("%s: 文字コードは %s と判定しました", path.name, encoding)
        yield CsvTable(path, encoding, options.delimiter, note)


class CsvTable(Table):
    def __init__(self, path: Path, encoding: str, delimiter: str, note: str | None) -> None:
        super().__init__(None)
        self._path = path
        self._encoding = encoding
        self._delimiter = delimiter
        self._width: int | None = None
        if note:
            self.warnings.append(note)

    def rows(self) -> Iterator[tuple[Cell, ...]]:
        if self._width is None:
            self._width = self._measure_width()
        if self._width == 0:
            return
        # 列数を先に渡さないと、途中から列が増えるファイル（測定機器の出力に多い）を読めない。
        with pd.read_csv(
            self._path,
            sep=self._delimiter,
            encoding=self._encoding,
            header=None,
            names=range(self._width),
            index_col=False,
            dtype=str,
            keep_default_na=False,
            na_filter=False,
            skip_blank_lines=False,
            chunksize=CHUNK_ROWS,
        ) as reader:
            while True:
                with warnings.catch_warnings():
                    # 列があふれて切り捨てられるときの警告は、データ欠落なのでエラーにする。
                    warnings.simplefilter("error", pd.errors.ParserWarning)
                    chunk = next(reader, None)
                if chunk is None:
                    return
                yield from chunk.itertuples(index=False, name=None)

    def _measure_width(self) -> int:
        csv.field_size_limit(sys.maxsize)
        width = 0
        sample: list[str] = []
        with self._path.open(encoding=self._encoding, newline="") as f:
            for row in csv.reader(f, delimiter=self._delimiter):
                width = max(width, len(row))
                if len(sample) < 50 and any(row):
                    sample.append(" ".join(row))
        # 小数点がカンマの "1,5;2" は 2 列に割れるため、列数ではなく全行に現れるかで見る。
        for other in "\t;":
            if other != self._delimiter and sample and all(other in line for line in sample):
                self.warnings.append(
                    f"区切り文字が {other!r} の可能性があります（--delimiter で指定できます）。"
                )
        return width


def normalize_encoding(name: str) -> str:
    try:
        canonical = codecs.lookup(name).name
    except LookupError:
        raise ConversionError(f"未知の文字コードです: {name}") from None
    # shift_jis は ① や 髙 を読めないので、Windows の実体である cp932 を使う。
    # utf-8-sig は BOM があってもなくても読める。
    return {"shift_jis": "cp932", "utf-8": "utf-8-sig"}.get(canonical, canonical)


class _Candidate:
    """ファイル全体をその文字コードで読めるかを、少しずつ確かめる。"""

    def __init__(self, encoding: str) -> None:
        self._decoder = codecs.getincrementaldecoder(encoding)()
        self.valid = True

    def feed(self, data: bytes, final: bool) -> str:
        if not self.valid:
            return ""
        try:
            return self._decoder.decode(data, final)
        except UnicodeDecodeError:
            self.valid = False
            return ""


def detect_encoding(path: Path) -> tuple[str, str | None]:
    """(文字コード, 注意書き) を返す。確信が持てないときは推測せずエラーにする。"""
    utf8, sjis, euc, jis = map(_Candidate, ("utf-8", "cp932", "euc_jp", "iso2022_jp"))
    has_escape = has_nul = False
    sjis_private = sjis_wide = sjis_kana_run = euc_kana = False

    with path.open("rb") as f:
        head = f.read(4)
        for bom, encoding in (
            (codecs.BOM_UTF8, "utf-8-sig"),
            (codecs.BOM_UTF32_LE, "utf-32"),  # UTF-16 の BOM を含むので先に調べる
            (codecs.BOM_UTF32_BE, "utf-32"),
            (codecs.BOM_UTF16_LE, "utf-16"),
            (codecs.BOM_UTF16_BE, "utf-16"),
        ):
            if head.startswith(bom):
                return encoding, None

        f.seek(0)
        while True:
            data = f.read(CHUNK_BYTES)
            final = not data
            has_escape |= b"\x1b$" in data or b"\x1b(" in data
            has_nul |= b"\x00" in data
            utf8.feed(data, final)
            jis.feed(data, final)
            text = sjis.feed(data, final)
            sjis_private |= re.search("[-]", text) is not None
            sjis_wide |= re.search(f"[^\x00-\x7f{_HALF_KANA}]", text) is not None
            sjis_kana_run |= re.search(f"[{_HALF_KANA}]{{2}}", text) is not None
            euc_kana |= re.search("[ぁ-んァ-ヶ]", euc.feed(data, final)) is not None
            if final:
                break

    if has_nul:
        raise ConversionError(
            "文字コードを自動判別できません（BOM のない UTF-16 の可能性）。"
            "--encoding utf-16-le などで指定してください"
        )
    if has_escape and jis.valid:
        return "iso2022_jp", None
    if utf8.valid:
        return "utf-8-sig", None
    if euc.valid and (euc_kana or not sjis.valid):
        return "euc_jp", None
    if sjis.valid and not sjis_private:
        if not sjis_wide and not sjis_kana_run:
            # Shift-JIS とみなすと µ や ° や ± が ｵ や ｰ や ｱ に化ける、欧米製ソフトの CSV。
            return "cp1252", (
                "文字コードを cp1252（欧米の Windows）と推定しました。µ や ° などの記号が"
                "正しいか確認してください（違う場合は --encoding で指定できます）。"
            )
        return "cp932", None
    raise ConversionError(
        "文字コードを自動判別できません。--encoding で指定してください（例: cp932, cp1252）"
    )
