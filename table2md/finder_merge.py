"""Finder の右クリック「1つのMDにまとめる」の入口。"""

from __future__ import annotations

import sys
from pathlib import Path

from .convert import supported_suffixes
from .dialog import Ask, ask_with_title, bullets, describe_error
from .finder import OPTIONS, describe_sizes
from .merge import MergeResult, default_target, merge, unused_name


def run(sources: list[Path], ask: Ask = ask_with_title("1つのMDにまとめる")) -> None:
    try:
        target = default_target(sources)
        if target.exists():
            answer = ask(f"{target.name} が既にあります。", "やめる", "上書き", "別の名前で保存")
            if answer == "別の名前で保存":
                target = unused_name(target)
            elif answer != "上書き":
                return
        message = _report(merge(sources, target, OPTIONS), target, sources)
    except Exception as error:
        message = describe_error(error)
    ask(message, "OK")


def _report(result: MergeResult, target: Path, sources: list[Path]) -> str:
    parts = []
    if result.parts:
        parts.append(f"{len(result.parts)} 件のファイルを、次の名前で 1 つにまとめました。\n{target.name}")
        parts.append(describe_sizes((part.name, part.tokens) for part in result.parts))
    elif not result.failures:
        parts.append(f"まとめられるファイル (.md / {supported_suffixes()}) がありませんでした。")
    if result.failures:
        parts.append(f"変換できず、含まれていないもの:\n{bullets(result.failures)}")
    if result.skipped:
        parts.append(f"含めていないもの:\n{bullets(result.skipped)}")
    if any(p.is_dir() and not p.name.startswith(".") for s in sources if s.is_dir() for p in s.iterdir()):
        parts.append("選んだフォルダの中のフォルダは、対象にしていません。")
    return "\n\n".join(parts)


if __name__ == "__main__":
    run([Path(arg) for arg in sys.argv[1:]])
