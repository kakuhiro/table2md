"""クイックアクションの結果を知らせるダイアログ。"""

from __future__ import annotations

import subprocess
from collections.abc import Callable

MAX_LINES = 10

_SCRIPT = """
on run argv
    set theButtons to rest of rest of argv
    activate
    return button returned of (display dialog (item 2 of argv) with title (item 1 of argv) ¬
        buttons theButtons default button (count theButtons))
end run
"""

Ask = Callable[..., str]


def ask_with_title(title: str) -> Ask:
    def ask(message: str, *buttons: str) -> str:
        """ダイアログを出し、押されたボタンの名前を返す。"""
        command = ["osascript", "-", title, message, *buttons]
        return subprocess.run(command, input=_SCRIPT, capture_output=True, text=True).stdout.strip()

    return ask


def bullets(lines: list[str]) -> str:
    shown = [f"・{line}" for line in lines[:MAX_LINES]]
    if len(lines) > MAX_LINES:
        shown.append(f"ほか {len(lines) - MAX_LINES} 件")
    return "\n".join(shown)


def describe_error(error: Exception) -> str:
    message = f"変換できませんでした。\n\n{type(error).__name__}: {error}"
    if isinstance(error, PermissionError):
        message += "\n\nシステム設定の「プライバシーとセキュリティ」→「ファイルとフォルダ」を確認してください。"
    return message
