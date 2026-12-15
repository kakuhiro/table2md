"""Finder の右クリック「PDFに変換」の入口。"""

from __future__ import annotations

import sys
from pathlib import Path

from .dialog import Ask, ask_with_title, bullets, describe_error
from .slides_pdf import PdfSummary, convert_slides


def run(sources: list[Path], ask: Ask = ask_with_title("PDFに変換")) -> None:
    try:
        summary = convert_slides(sources)
        kept = 0
        if summary.existing:
            names = bullets([p.name for p in summary.existing])
            question = f"同じ名前の PDF が既にあります。新しい PDF で上書きしますか？\n\n{names}"
            if ask(question, "そのまま残す", "上書き") == "上書き":
                summary = convert_slides(sources, overwrite=True)
            else:
                kept = len(summary.existing)
        message = _report(summary, kept)
    except Exception as error:
        message = describe_error(error)
    ask(message, "OK")


def _report(summary: PdfSummary, kept: int) -> str:
    parts = []
    if summary.written:
        parts.append(f"{len(summary.written)} 件の PDF を、元のファイルと同じフォルダに保存しました。")
    if kept:
        parts.append(f"既にある {kept} 件は、そのまま残しました。")
    if summary.failures:
        parts.append(f"変換できなかったもの:\n{bullets(summary.failures)}")
    if summary.notices:
        parts.append(f"確認してください:\n{bullets(summary.notices)}")
    return "\n\n".join(parts) or "変換できる PowerPoint のファイル (.pptx / .pptm / .ppt) がありませんでした。"


if __name__ == "__main__":
    run([Path(arg) for arg in sys.argv[1:]])
