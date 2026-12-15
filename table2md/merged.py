"""結合セルの値を、範囲内の空セルにも入れる（--fill-merged）。"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable, Iterator

from .base import Cell, Table, is_blank
from .markdown import Shape, measure

Range = tuple[int, int, int, int]  # 最小列, 最小行, 最大列, 最大行（1 始まり）


class FilledTable(Table):
    """別の表を包み、結合範囲を左上の値で埋めて返す。

    列全体の結合などで膨れ上がらないよう、元の表でデータがある範囲の外には広げない。
    """

    def __init__(self, inner: Table, ranges: Iterable[Range]) -> None:
        super().__init__(inner.name)
        self.notes = inner.notes
        self._inner = inner
        self._shape: Shape | None = None
        self._starting_at: dict[int, list[Range]] = defaultdict(list)
        for merged in ranges:
            self._starting_at[merged[1]].append(merged)

    def rows(self) -> Iterator[list[Cell]]:
        if self._shape is None:
            self._shape = measure(self._inner, first_row_is_header=False)
        width = self._shape.columns

        active: list[tuple[int, range, Cell]] = []  # 最終行, 列, 値
        filled = 0
        for number, row in enumerate(self._inner.rows(), 1):
            if number > self._shape.rows:
                break
            cells = list(row) + [None] * (width - len(row))
            active = [merged for merged in active if merged[0] >= number]
            for first_column, _, last_column, last_row in self._starting_at.get(number, ()):
                columns = range(first_column - 1, min(last_column, width))
                if columns and not is_blank(cells[columns[0]]):
                    active.append((last_row, columns, cells[columns[0]]))
            for _, columns, value in active:
                for column in columns:
                    if is_blank(cells[column]):
                        cells[column] = value
                        filled += 1
            yield cells

        self.warnings = list(self._inner.warnings)
        if filled:
            self.warnings.append(
                f"結合セルの値を、元は空の {filled} セルにも入れています (--fill-merged)。"
                "合計や件数を数えるときは重複に注意してください。"
            )
