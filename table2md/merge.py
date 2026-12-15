"""複数のファイルを、必要なら変換しながら、1 つの .md にまとめる。"""

from __future__ import annotations

import os
import re
import tempfile
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import TextIO

from .convert import Options, convert, estimate_tokens, list_files, select_files
from .markdown import heading

_FILE_HEADING = re.compile(r"# 元ファイル: (.*)")
_MERGED_HEADING = "# まとめ: "
_NOTE = re.compile(r"\[\^(\d+)\]")


@dataclass
class _Part:
    """まとめる元の 1 ファイル。Excel のようにシートごとの .md に分かれることがある。"""

    name: str
    texts: list[Path]
    tokens: int


@dataclass
class MergeResult:
    parts: list[_Part] = field(default_factory=list)
    failures: list[str] = field(default_factory=list)
    skipped: list[str] = field(default_factory=list)


def default_target(sources: Sequence[Path]) -> Path:
    """出力先。フォルダを 1 つ選んだときはその中、それ以外は最初のファイルと同じフォルダ。"""
    first = sources[0]
    folder = first if len(sources) == 1 and first.is_dir() else first.parent
    return folder / f"{folder.name}_まとめ.md"


def unused_name(target: Path) -> Path:
    number = 2
    while (candidate := target.with_name(f"{target.stem}_{number}.md")).exists():
        number += 1
    return candidate


def merge(sources: Sequence[Path], target: Path, options: Options) -> MergeResult:
    """名前の順にまとめて target に書く。1 つも読めなければ何も書かない。"""
    result = MergeResult()
    files, result.skipped = _select(sources)
    repeated = {name for name, count in Counter(p.name for p in files).items() if count > 1}

    with tempfile.TemporaryDirectory(prefix="table2md-") as work:
        for number, path in enumerate(files):
            if path.suffix.lower() == ".md":
                texts = [path]
            else:
                summary = convert([path], Path(work) / str(number), options)
                result.failures += summary.failures
                texts = summary.written
            if texts:
                name = f"{path.parent.name}/{path.name}" if path.name in repeated else path.name
                result.parts.append(_Part(name, texts, sum(map(estimate_tokens, texts))))
        if not result.parts:
            return result

        partial = target.with_name(target.name + ".part")
        try:
            with partial.open("w", encoding="utf-8", newline="\n") as out:
                _write(out, result)
            os.replace(partial, target)
        finally:
            partial.unlink(missing_ok=True)
    return result


def _select(sources: Sequence[Path]) -> tuple[list[Path], list[str]]:
    is_markdown = lambda path: path.suffix.lower() == ".md"
    files, skipped = select_files([s for s in sources if not is_markdown(s)])
    originals = {(p.parent, p.name) for p in files}
    remade = merged = 0
    for path in dict.fromkeys(p for source in sources for p in list_files(source) if is_markdown(p)):
        with path.open(encoding="utf-8", errors="replace") as f:
            first_line = f.readline().rstrip("\n")
        original = _FILE_HEADING.fullmatch(first_line)
        if original and (path.parent, re.sub(r"\\(.)", r"\1", original[1])) in originals:
            remade += 1  # 元のファイルからも入れると、同じ内容が二重になる
        elif first_line.startswith(_MERGED_HEADING) and path not in sources:
            merged += 1
        else:
            files.append(path)
    if remade:
        skipped.append(f"変換済みの .md {remade} 件（元のファイルから入れたため）")
    if merged:
        skipped.append(f"以前まとめた .md {merged} 件")
    return sorted(files, key=lambda p: (_natural(str(p.parent)), _natural(p.name))), skipped


def _natural(name: str) -> list[tuple[int, int, str]]:
    """Finder と同じく、2 を 10 より前に並べる。"""
    return [(0, int(t), "") if t.isdecimal() else (1, 0, t.casefold()) for t in re.split(r"(\d+)", name) if t]


def _write(out: TextIO, result: MergeResult) -> None:
    out.write(f"{_MERGED_HEADING}{len(result.parts)} ファイル\n\n")
    for number, part in enumerate(result.parts, 1):
        detail = f"（{len(part.texts)} つの表）" if len(part.texts) > 1 else ""
        out.write(f"{number}. {heading(1, part.name)[2:]}{detail}\n")
    for failure in result.failures:
        out.write(f"\n> 注意: 読み取れず、含まれていません: {failure}\n")
    for number, part in enumerate(result.parts, 1):
        out.write(f"\n---\n\n{heading(1, f'元ファイル: {part.name}')}\n")
        for text in part.texts:
            _copy(out, text, number)


def _copy(out: TextIO, source: Path, number: int) -> None:
    with source.open(encoding="utf-8", errors="replace") as f:
        has_notes = any(re.match(r"\[\^\d+\]: ", line) for line in f)
    with source.open(encoding="utf-8", errors="replace") as f:
        last = "\n"
        for index, line in enumerate(f):
            if index == 0:
                if _FILE_HEADING.fullmatch(line.rstrip("\n")):
                    continue  # 同じ見出しを、シートごとに繰り返さない
                out.write("\n")
            # 脚注の番号はファイルごとに 1 から始まるので、[^1] を [^2-1] のように分ける
            last = _NOTE.sub(rf"[^{number}-\1]", line) if has_notes else line
            out.write(last)
        if not last.endswith("\n"):
            out.write("\n")
