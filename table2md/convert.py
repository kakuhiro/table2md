"""フォルダ内のファイルを順に読み、表ごとに .md を 1 つ書き出す。"""

from __future__ import annotations

import importlib
import logging
import os
import pkgutil
import re
import unicodedata
from collections.abc import Sequence
from dataclasses import dataclass, field
from itertools import chain, count
from pathlib import Path

from . import extra
from .base import ConversionError, Document, Reader, ReadOptions, Table
from .csv_reader import CsvReader
from .documents import DocxReader, PdfReader, PptxReader
from .excel_reader import ExcelReader
from .markdown import measure, write_document, write_text_document

log = logging.getLogger(__name__)


def _extra_readers() -> list[Reader]:
    names = sorted(module.name for module in pkgutil.iter_modules(extra.__path__))
    modules = (importlib.import_module(f"{extra.__name__}.{name}") for name in names)
    return [reader for module in modules for reader in getattr(module, "READERS", [])]


# 対応形式を増やすときは、Reader を実装してここに加える。自分だけで使うものは extra/ に置く。
READERS: list[Reader] = [
    ExcelReader(),
    CsvReader(),
    *_extra_readers(),
    DocxReader(),
    PptxReader(),
    PdfReader(),
]

# 黙って無視すると「変換済み」と誤解されやすい、未対応の形式。
_UNSUPPORTED = {".xls", ".xlsb", ".xltx", ".xltm", ".ods", ".tsv", ".pzf", ".doc", ".ppt", ".rtf", ".odt", ".odp"}
# これらと同じ名前の PDF は、書き出したものとみなす。
_PDF_SOURCES = (".docx", ".docm", ".pptx", ".pptm")


@dataclass(frozen=True)
class Options:
    read: ReadOptions = ReadOptions()
    first_row_is_header: bool = True
    overwrite: bool = False


@dataclass
class Summary:
    written: list[Path] = field(default_factory=list)
    failures: list[str] = field(default_factory=list)  # 利用者に見せるメッセージ
    existing: list[Path] = field(default_factory=list)  # 失敗のうち、出力先が既にあったもの
    skipped: list[str] = field(default_factory=list)  # フォルダ内にあったが、変換しなかったもの


def supported_suffixes() -> str:
    return " / ".join(suffix for reader in READERS for suffix in reader.suffixes)


def find_reader(path: Path) -> Reader | None:
    suffix = path.suffix.lower()
    return next((r for r in READERS if suffix in r.suffixes), None)


def convert(sources: Sequence[Path], out_dir: Path | None = None, options: Options = Options()) -> Summary:
    """sources（フォルダまたはファイル）を変換する。失敗したものは飛ばして続ける。

    out_dir を省くと、それぞれの元ファイルと同じフォルダに出力する。
    """
    summary = Summary()
    claimed: dict[str, Path] = {}
    files, summary.skipped = select_files(sources)
    for name in summary.skipped:
        log.warning("変換しません: %s", name)
    for path in files:
        reader = find_reader(path)
        if reader is None:
            _report_failure(path.name, ConversionError("未対応の形式です"), summary)
            continue
        try:
            for table in reader.tables(path, options.read):
                label = path.name if table.name is None else f"{path.name} [{table.name}]"
                try:
                    _convert_table(path, table, label, out_dir or path.parent, options, claimed, summary)
                except Exception as error:  # 1 シートの失敗で残りのシートを止めない
                    _report_failure(label, error, summary)
        except Exception as error:
            _report_failure(path.name, error, summary)
    return summary


def select_files(sources: Sequence[Path]) -> tuple[list[Path], list[str]]:
    """(変換するファイル, フォルダ内にあったが変換しないもの) を返す。

    直接選ばれたファイルは、未対応の形式でも前者に含める（失敗として知らせるため）。
    """
    files: list[Path] = []
    skipped: list[str] = []
    for path in dict.fromkeys(p for source in sources for p in list_files(source)):
        if path in sources:
            files.append(path)
        elif original := _pdf_source(path):
            skipped.append(f"{path.name}（{original.name} を変換したため）")
        elif find_reader(path):
            files.append(path)
        elif path.suffix.lower() in _UNSUPPORTED:
            skipped.append(path.name)
    return files, skipped


def _pdf_source(path: Path) -> Path | None:
    """フォルダを変換するとき、Word や PowerPoint から書き出した PDF まで二重に変換しない。"""
    if path.suffix.lower() != ".pdf":
        return None
    return next((p for suffix in _PDF_SOURCES if (p := path.with_suffix(suffix)).exists()), None)


def list_files(source: Path) -> list[Path]:
    if source.is_file():
        return [source]
    return sorted(
        p
        for p in source.iterdir()
        # ~$ は Excel が開いている間の一時ファイル、. は macOS の管理ファイル
        if p.is_file() and not p.name.startswith(("~$", "."))
    )


def _report_failure(label: str, error: Exception, summary: Summary) -> None:
    detail = str(error) if isinstance(error, ConversionError) else f"{type(error).__name__}: {error}"
    summary.failures.append(f"{label}: {detail}")
    log.error("%s: 変換できませんでした: %s", label, detail)


def _convert_table(
    path: Path, table: Table | Document, label: str, out_dir: Path, options: Options, claimed: dict[str, Path], summary: Summary
) -> None:
    target = _claim_target(out_dir, path, table.name, claimed)
    if target.exists() and not options.overwrite:
        summary.existing.append(target)
        raise ConversionError(f"出力先が既にあります: {target.name}（上書きするには --overwrite）")

    shape = None
    if not isinstance(table, Document):
        shape = measure(table, first_row_is_header=options.first_row_is_header)
    out_dir.mkdir(parents=True, exist_ok=True)
    # 途中で失敗しても不完全な .md を残さないよう、書き終えてから正式な名前にする。
    partial = target.with_name(target.name + ".part")
    try:
        with partial.open("w", encoding="utf-8", newline="\n") as out:
            if isinstance(table, Document):
                write_text_document(out, path.name, table)
            else:
                write_document(out, path.name, table, shape, first_row_is_header=options.first_row_is_header)
        os.replace(partial, target)
    finally:
        partial.unlink(missing_ok=True)

    summary.written.append(target)
    size = f"（{shape.rows} 行 × {shape.columns} 列）" if shape else ""
    log.info("%s → %s%s", label, target.name, size)
    for warning in table.warnings:
        log.warning("%s: %s", label, warning)


def _claim_target(out_dir: Path, path: Path, table_name: str | None, claimed: dict[str, Path]) -> Path:
    """出力先を決める。同じ名前になる別の表があれば、上書きせず名前を変える。"""
    suffix = path.suffix[1:].lower()
    sheet = "" if table_name is None else "_" + re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", table_name)

    def key(name: str) -> str:
        # macOS と Windows は大文字と小文字、濁点の合成方法の違いを区別しない。
        return unicodedata.normalize("NFC", str(out_dir / name)).casefold()

    base = _shorten(path.stem + sheet)
    if claimed.get(key(base), path) != path:  # 別のファイルが使った名前には拡張子を加えて区別する
        base = _shorten(f"{path.stem}_{suffix}{sheet}")
    names = chain([base], (f"{base}_{n}" for n in count(2)))
    name = next(name for name in names if key(name) not in claimed)
    claimed[key(name)] = path
    return out_dir / f"{name}.md"


def _shorten(name: str, limit: int = 235) -> str:
    """ファイル名の上限 (255 バイト) に、番号と拡張子の分を残して収める。"""
    return name.encode("utf-8")[:limit].decode("utf-8", errors="ignore")


def estimate_tokens(path: Path) -> int:
    """LLM に渡すときの大きさの目安。実際の数はモデルによって違う。

    英字は 4 文字、数字と記号と日本語は 1 文字で、およそ 1 トークンとみる。
    """
    letters = others = 0
    with path.open(encoding="utf-8") as f:
        for line in f:
            count = len(re.findall("[A-Za-z]", line))
            letters += count
            others += len(re.sub(r"\s+", "", line)) - count
    return letters // 4 + others
