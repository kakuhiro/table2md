"""Finder の右クリック「Markdownに変換」の入口。"""

from __future__ import annotations

import sys
from collections.abc import Iterable
from dataclasses import replace
from pathlib import Path

from .base import ReadOptions
from .convert import Options, Summary, convert, estimate_tokens, supported_suffixes
from .dialog import Ask, ask_with_title, bullets, describe_error

# 右クリックで変換するときの設定。結合セルを埋めない場合は fill_merged=False にする。
OPTIONS = Options(ReadOptions(fill_merged=True))


def run(sources: list[Path], ask: Ask = ask_with_title("Markdownに変換")) -> None:
    try:
        summary = convert(sources, None, OPTIONS)
        kept = 0
        if summary.existing:
            names = bullets([p.name for p in summary.existing])
            question = f"既に .md があります。新しい内容で上書きしますか？\n\n{names}"
            if ask(question, "そのまま残す", "上書き") == "上書き":
                summary = convert(sources, None, replace(OPTIONS, overwrite=True))
            else:
                kept = len(summary.existing)
        message = _report(summary, kept)
    except Exception as error:
        message = describe_error(error)
    ask(message, "OK")


def _report(summary: Summary, kept: int) -> str:
    parts = []
    if summary.written:
        parts.append(f"{len(summary.written)} 件の .md を、元のファイルと同じフォルダに保存しました。")
        parts.append(describe_sizes((path.name, estimate_tokens(path)) for path in summary.written))
    if kept:
        parts.append(f"既にある {kept} 件は、そのまま残しました。")
    if summary.failures:
        parts.append(f"変換できなかったもの:\n{bullets(summary.failures)}")
    if not parts:
        parts.append(f"変換できるファイル ({supported_suffixes()}) がありませんでした。")
    if summary.skipped:
        parts.append(f"変換していないもの:\n{bullets(summary.skipped)}")
    return "\n\n".join(parts)


def describe_sizes(sizes: Iterable[tuple[str, int]]) -> str:
    sizes = list(sizes)
    total = sum(size for _, size in sizes)
    lines = [f"{name}: 約 {_round(size):,}" for name, size in sizes]
    return f"LLM に渡すときの大きさの目安（トークン）: 合計 約 {_round(total):,}\n{bullets(lines)}"


def _round(number: int) -> int:
    """目安なので、上から 2 桁だけ見せる。"""
    digits = max(len(str(number)) - 2, 0)
    return round(number, -digits)


if __name__ == "__main__":
    run([Path(arg) for arg in sys.argv[1:]])
