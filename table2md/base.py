"""入力形式に依存しない共通の型。新しい形式は Reader と Table を実装して追加する。"""

from __future__ import annotations

import datetime as dt
from abc import ABC, abstractmethod
from collections.abc import Iterator, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Union

Cell = Union[None, bool, int, float, str, dt.datetime, dt.date, dt.time, dt.timedelta]


class NumericText(str):
    """元の表記（1.50 など）のまま出力する数値。"""


def is_blank(value: Cell) -> bool:
    return value is None or value == ""


class ConversionError(Exception):
    """利用者にそのまま見せられるメッセージを持つエラー。"""


def is_ole(path: Path) -> bool:
    """パスワード付きの Office ファイルは、ZIP ではなく旧形式と同じ入れ物になる。"""
    with path.open("rb") as f:
        return f.read(8) == bytes.fromhex("D0CF11E0A1B11AE1")


@dataclass(frozen=True)
class ReadOptions:
    encoding: str | None = None  # None なら自動判別
    delimiter: str = ","
    fill_merged: bool = False


class Table(ABC):
    """1 つの表（Excel なら 1 シート、CSV なら 1 ファイル）。"""

    def __init__(self, name: str | None) -> None:
        self.name = name
        # 出力先の Markdown と画面の両方に載せる注意書き。rows() を最後まで回すと確定する。
        self.warnings: list[str] = []
        self.notes: list[str] = []  # 元ファイルにある説明文。表の前にそのまま載せる。

    @abstractmethod
    def rows(self) -> Iterator[Sequence[Cell]]:
        """元の順序のまま行を返す。

        変換時に「大きさの調査」と「書き出し」で 2 回呼ばれるため、呼ぶたびに
        先頭から同じ内容を返すこと。行ごとに長さが違ってもよい。
        """


@dataclass
class Document:
    """表の集まりではない文書（Word、PowerPoint、PDF）。本文は Markdown にして渡す。"""

    text: str
    warnings: list[str] = field(default_factory=list)
    name: None = None


class Reader(ABC):
    suffixes: tuple[str, ...]  # 小文字、ドット付き

    @abstractmethod
    def tables(self, path: Path, options: ReadOptions) -> Iterator[Table | Document]:
        """ファイル内の表を元の順序で返す。各表は次の表を取り出すまで有効。"""
